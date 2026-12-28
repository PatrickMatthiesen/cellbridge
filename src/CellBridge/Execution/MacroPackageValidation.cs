using System.Collections.Immutable;
using System.Runtime.CompilerServices;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

internal static class MacroPackageValidation
{
    private const string RelationshipNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string ContentTypeNamespace = "http://schemas.openxmlformats.org/package/2006/content-types";

    internal static bool IsVba(string value) =>
        value.Contains("vbaProject", StringComparison.OrdinalIgnoreCase) ||
        value.Contains("vbaData", StringComparison.OrdinalIgnoreCase);

    private static bool RequiresReadOnly(string value) =>
        value.Contains("vbaProjectSignature", StringComparison.OrdinalIgnoreCase) ||
        value.Contains("digital-signature", StringComparison.OrdinalIgnoreCase) ||
        value.Contains("macrosheet", StringComparison.OrdinalIgnoreCase) ||
        value.Contains("activeX", StringComparison.OrdinalIgnoreCase);

    internal static ValidatedMacroPackage ComputeEnvelope(OfficeDocumentFormat format, string mainPart,
        VbaGraph graph, Func<string, string> partDigest)
    {
        var envelope = new
        {
            MainPart = mainPart,
            Parts = graph.Parts.OrderBy(part => part.Path, StringComparer.Ordinal).Select(part =>
                new { part.Path, part.Type, Sha256 = partDigest(part.Path) }),
            Links = graph.Links.OrderBy(link => link.RelationshipPart, StringComparer.Ordinal).ThenBy(link => link.Id, StringComparer.Ordinal),
        };
        using var sha256 = SHA256.Create();
        using var sink = new CryptoStream(Stream.Null, sha256, CryptoStreamMode.Write);
        JsonSerializer.Serialize(sink, envelope);
        sink.FlushFinalBlock();
        return new(format.Extension, Convert.ToHexStringLower(sha256.Hash!), graph.ReadOnly);
    }

    internal static VbaGraph ReadGraph(IEnumerable<string> partPaths, Func<string, XmlReader> openPart, CancellationToken ct) =>
        ReadGraphAsync(partPaths, openPart, ct).GetAwaiter().GetResult();

    internal static async ValueTask<VbaGraph> ReadGraphAsync(IEnumerable<string> partPaths, Func<string, XmlReader> openPart,
        CancellationToken ct, bool canonicalVbaLinks = false, ContentTypes? contentTypes = null,
        RelationshipMetadata? metadata = null)
    {
        var entries = partPaths.ToDictionary(path => path, StringComparer.OrdinalIgnoreCase);
        contentTypes ??= await ReadContentTypesAsync(openPart, ct);
        var readOnly = entries.Keys.Any(path => path.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase) ||
            RequiresReadOnly(path)) || contentTypes.ReadOnly;
        var protectedParts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var path in entries.Keys)
        {
            ct.ThrowIfCancellationRequested();
            if (IsVba(path) || contentTypes.GetPartType(path) is { } type && IsVba(type))
                protectedParts.Add(path);
        }

        // A project may own dependent parts under arbitrary names.
        var pending = new Queue<string>(protectedParts);
        while (pending.TryDequeue(out var part))
        {
            ct.ThrowIfCancellationRequested();
            var directory = part.LastIndexOf('/') + 1;
            var relationshipPath = part[..directory] + "_rels/" + part[directory..] + ".rels";
            if (!entries.TryGetValue(relationshipPath, out var name)) continue;
            protectedParts.Add(name);
            if (metadata?.Find(name) is { Owned: true } cached)
            {
                foreach (var link in cached.Links) AddTarget(link.Resolved);
            }
            else
            {
                await foreach (var link in ReadRelationshipsAsync(name, part, openPart, new(), ct))
                    AddTarget(link.Resolved);
            }
        }

        if (metadata is not null)
            metadata.Scope = ComputeRelationshipScope(protectedParts);

        // Keep only relationships in the VBA graph. Ordinary Office relationship
        // files may be large and are read without retaining their full contents.
        var links = new List<PackageLink>();
        foreach (var name in entries.Keys.Where(path => path.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
        {
            ct.ThrowIfCancellationRequested();
            if (RelationshipSource(name) is not { } source) continue;
            bool owned = protectedParts.Contains(source);
            var cached = metadata?.Find(name);
            if (cached is not null && (cached.Owned && owned || metadata!.Scope == metadata.PreviousScope))
            {
                CheckCanonical(cached.CanonicalVbaLinks, cached.CanonicalOwnedXml, owned, canonicalVbaLinks);
                readOnly |= cached.ReadOnly;
                foreach (var link in cached.Links)
                {
                    var value = new PackageLink(name, link.Id, link.Type, link.Target, link.Mode, link.Resolved);
                    CheckVbaTarget(value);
                    links.Add(value);
                }
                metadata!.Retain(name, cached);
                continue;
            }

            var checks = new RelationshipChecks();
            bool partReadOnly = false;
            int first = links.Count;
            await foreach (var link in ReadRelationshipsAsync(name, source, openPart, checks, ct))
            {
                partReadOnly |= RequiresReadOnly(link.Type);
                CheckVbaTarget(link);
                if (owned || link.Resolved is { } resolved && protectedParts.Contains(resolved))
                    links.Add(link);
            }
            CheckCanonical(checks.CanonicalVbaLinks, checks.CanonicalOwnedXml, owned, canonicalVbaLinks);
            readOnly |= partReadOnly;
            metadata?.Retain(name, partReadOnly, checks.CanonicalVbaLinks, checks.CanonicalOwnedXml, owned, links, first);
        }

        return new(protectedParts.Select(path => new VbaPart(path, contentTypes.GetPartType(path))).ToArray(), links, readOnly);

        void AddTarget(string? target)
        {
            ct.ThrowIfCancellationRequested();
            if (target is null || !entries.TryGetValue(target, out var entry))
                throw new InvalidDataException("A VBA part has an unsupported relationship target.");
            if (protectedParts.Add(entry)) pending.Enqueue(entry);
        }

        void CheckVbaTarget(PackageLink link)
        {
            if (IsVba(link.Type) && (link.Resolved is not { } vbaPart || !entries.ContainsKey(vbaPart) ||
                !MatchesVbaRelationship(link.Type, contentTypes.GetPartType(vbaPart))))
                throw new InvalidDataException("A VBA relationship has no matching internal VBA part.");
        }
    }

    internal static async ValueTask<ContentTypes> ReadContentTypesAsync(Func<string, XmlReader> openPart, CancellationToken ct)
    {
        var overrides = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var defaults = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        using var manifest = openPart(ExcelWorkbookPart.ContentTypes);
        bool asynchronous = manifest.Settings?.Async == true;
        while (asynchronous ? await manifest.ReadAsync() : manifest.Read())
        {
            ct.ThrowIfCancellationRequested();
            if (manifest.NodeType != XmlNodeType.Element || manifest.Depth != 1) continue;
            var contentType = manifest.GetAttribute("ContentType");
            bool added = manifest.NamespaceURI == ContentTypeNamespace && !string.IsNullOrWhiteSpace(contentType) &&
                (manifest.LocalName switch
                {
                    "Override" when manifest.GetAttribute("PartName") is { Length: > 1 } part && part[0] == '/' =>
                        overrides.TryAdd(part[1..], contentType),
                    "Default" when manifest.GetAttribute("Extension") is { Length: > 0 } extension =>
                        defaults.TryAdd(extension, contentType),
                    _ => false,
                });
            if (!added) throw new InvalidDataException("Invalid macro-enabled package content type declaration.");
        }
        return new(overrides, defaults);
    }

    internal sealed class ContentTypes(Dictionary<string, string> overrides, Dictionary<string, string> defaults)
    {
        internal ContentTypes(ImmutableArray<ValidatedMacroContentType> summary) : this(
            summary.Where(type => !type.IsDefault).ToDictionary(type => type.Name, type => type.Type, StringComparer.OrdinalIgnoreCase),
            summary.Where(type => type.IsDefault).ToDictionary(type => type.Name, type => type.Type, StringComparer.OrdinalIgnoreCase))
        {
        }

        internal bool ReadOnly => overrides.Values.Concat(defaults.Values).Any(RequiresReadOnly);
        internal string? GetPartType(string part) => overrides.GetValueOrDefault(part) ??
            defaults.GetValueOrDefault(Path.GetExtension(part).TrimStart('.'));

        internal ImmutableArray<ValidatedMacroContentType>? Summarize()
        {
            if (overrides.Sum(pair => 32L + pair.Key.Length + pair.Value.Length) +
                defaults.Sum(pair => 32L + pair.Key.Length + pair.Value.Length) > ValidatedZipIndex.MacroContentTypeBudget)
                return null;
            return [.. overrides.Select(pair => new ValidatedMacroContentType(false, pair.Key, pair.Value)),
                .. defaults.Select(pair => new ValidatedMacroContentType(true, pair.Key, pair.Value))];
        }
    }

    // The full set of protected paths determines which ordinary links must be
    // retained. An owned relationship summary already contains every link.
    private static string ComputeRelationshipScope(HashSet<string> protectedParts)
    {
        using var sha256 = SHA256.Create();
        using var sink = new CryptoStream(Stream.Null, sha256, CryptoStreamMode.Write);
        JsonSerializer.Serialize(sink, protectedParts.Order(StringComparer.Ordinal));
        sink.FlushFinalBlock();
        return Convert.ToHexStringLower(sha256.Hash!);
    }

    internal sealed class RelationshipMetadata(string? previousScope, Func<string, ValidatedMacroRelationships?> find,
        bool retain)
    {
        private long _remaining = ValidatedZipIndex.MacroRelationshipBudget;
        internal string? PreviousScope => previousScope;
        internal string? Scope { get; set; }
        internal Dictionary<string, ValidatedMacroRelationships> Parts { get; } = new(StringComparer.Ordinal);
        internal ValidatedMacroRelationships? Find(string name) => find(name);

        internal void Retain(string name, ValidatedMacroRelationships summary)
        {
            if (!retain || summary.RetainedSize > _remaining) return;
            _remaining -= summary.RetainedSize;
            Parts.Add(name, summary);
        }

        internal void Retain(string name, bool readOnly, bool canonicalVbaLinks, bool canonicalOwnedXml,
            bool owned, List<PackageLink> links, int first)
        {
            if (!retain) return;
            long budget = Math.Min(ValidatedZipIndex.MacroRelationshipPartBudget, _remaining) - 64;
            for (int i = first; i < links.Count && budget >= 0; i++)
            {
                var link = links[i];
                budget -= 64L + link.Id.Length + link.Type.Length + link.Target.Length + (link.Resolved?.Length ?? 0);
            }
            if (budget < 0) return;
            var summary = ImmutableArray.CreateBuilder<ValidatedMacroLink>(links.Count - first);
            for (int i = first; i < links.Count; i++)
            {
                var link = links[i];
                summary.Add(new(link.Id, link.Type, link.Target, link.Mode, link.Resolved));
            }
            Retain(name, new(readOnly, canonicalVbaLinks, canonicalOwnedXml, owned, summary.MoveToImmutable()));
        }
    }

    internal static void RequireUnchanged(ValidatedMacroPackage? before, ValidatedMacroPackage? after, bool packageChanged)
    {
        if (before is null && after is null) return;
        if (before is null || after is null ||
            before.Extension != after.Extension || before.VbaEnvelopeSha256 != after.VbaEnvelopeSha256)
            throw new InvalidDataException("A save must preserve the existing macro-enabled format, VBA parts and relationships.");
        if ((before.ReadOnly || after.ReadOnly) && packageChanged)
            throw new InvalidDataException("Signed macro-enabled packages and packages with XLM or ActiveX are read-only.");
    }

    private sealed class RelationshipChecks
    {
        internal bool CanonicalVbaLinks = true;
        internal bool CanonicalOwnedXml = true;
    }

    private static void CheckCanonical(bool canonicalVbaLinks, bool canonicalOwnedXml, bool owned, bool required)
    {
        if (required && (!canonicalVbaLinks || owned && !canonicalOwnedXml))
            throw new InvalidDataException("A VBA relationship contains unsupported XML attributes or content.");
    }

    private static async IAsyncEnumerable<PackageLink> ReadRelationshipsAsync(string name, string source,
        Func<string, XmlReader> openPart, RelationshipChecks checks, [EnumeratorCancellation] CancellationToken ct)
    {
        using var reader = openPart(name);
        bool asynchronous = reader.Settings?.Async == true;
        while ((asynchronous ? await reader.ReadAsync() : reader.Read()) &&
                   reader.NodeType is XmlNodeType.XmlDeclaration or XmlNodeType.Whitespace or
                   XmlNodeType.Comment or XmlNodeType.ProcessingInstruction)
        {
            ct.ThrowIfCancellationRequested();
            if (reader.NodeType == XmlNodeType.ProcessingInstruction) checks.CanonicalOwnedXml = false;
        }
        if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "Relationships" || reader.NamespaceURI != RelationshipNamespace)
            throw new InvalidDataException("Invalid macro-enabled package relationships.");
        bool canonicalRoot = HasOnlyAttributes(reader, 0);
        bool insideVbaLink = false;
        var ids = new HashSet<string>(StringComparer.Ordinal);
        while (asynchronous ? await reader.ReadAsync() : reader.Read())
        {
            ct.ThrowIfCancellationRequested();
            if (reader.NodeType is XmlNodeType.Text or XmlNodeType.CDATA or XmlNodeType.ProcessingInstruction)
            {
                checks.CanonicalOwnedXml = false;
                if (insideVbaLink) checks.CanonicalVbaLinks = false;
            }
            if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == 1) insideVbaLink = false;
            if (reader.NodeType != XmlNodeType.Element) continue;
            var mode = reader.GetAttribute("TargetMode");
            if (reader.Depth != 1 || reader.LocalName != "Relationship" || reader.NamespaceURI != RelationshipNamespace ||
                reader.GetAttribute("Id") is not { Length: > 0 } id || !ids.Add(XmlConvert.VerifyNCName(id)) ||
                reader.GetAttribute("Type") is not { Length: > 0 } type || !Uri.TryCreate(type, UriKind.Absolute, out _) ||
                reader.GetAttribute("Target") is not { Length: > 0 } target || mode is not (null or "Internal" or "External"))
                throw new InvalidDataException("Invalid macro-enabled package relationship.");

            if (IsVba(type))
            {
                if (!canonicalRoot || mode is not null || !HasOnlyAttributes(reader, 3))
                    checks.CanonicalVbaLinks = false;
                insideVbaLink = !reader.IsEmptyElement;
            }

            var fragment = target.IndexOf('#');
            var partTarget = fragment < 0 || IsVba(type) ? target : target[..fragment];
            var resolved = mode == "External" ? null : partTarget.Length == 0 ? source :
                ExcelWorkbookPart.ResolvePart(source, partTarget, mode, requirePackageTarget: true);
            yield return new(name, id, type, target, mode, resolved);
        }
    }

    private static bool HasOnlyAttributes(XmlReader reader, int expected)
    {
        int count = 0;
        while (reader.MoveToNextAttribute())
        {
            if (reader.NamespaceURI != "http://www.w3.org/2000/xmlns/") count++;
        }
        reader.MoveToElement();
        return count == expected;
    }

    private static bool MatchesVbaRelationship(string type, string? contentType)
    {
        var kind = type[(type.LastIndexOf('/') + 1)..];
        var expected = kind.Equals("wordVbaData", StringComparison.OrdinalIgnoreCase)
            ? "application/vnd.ms-word.vbaData+xml"
            : "application/vnd.ms-office." + kind;
        return IsVba(expected) && expected.Equals(contentType, StringComparison.OrdinalIgnoreCase);
    }

    private static string? RelationshipSource(string path)
    {
        if (path.Equals(ExcelWorkbookPart.RootRelationships, StringComparison.OrdinalIgnoreCase)) return "";
        var directory = path.LastIndexOf('/');
        if (directory < 5 || !path.AsSpan(directory - 5, 6).Equals("_rels/", StringComparison.OrdinalIgnoreCase) ||
            directory > 5 && path[directory - 6] != '/') return null;
        return path[..(directory - 5)] + path[(directory + 1)..^5];
    }

    internal static bool IsNumericRelationshipId(ReadOnlySpan<char> id) =>
        id.Length > 3 && id.StartsWith("rId", StringComparison.Ordinal) && id[3] is >= '1' and <= '9' &&
        id[4..].IndexOfAnyExceptInRange('0', '9') < 0;

    internal sealed record VbaGraph(IReadOnlyList<VbaPart> Parts, IReadOnlyList<PackageLink> Links, bool ReadOnly);
    internal sealed record VbaPart(string Path, string? Type);
    internal sealed record PackageLink(string RelationshipPart, string Id, string Type,
        string Target, string? Mode, string? Resolved);
}
