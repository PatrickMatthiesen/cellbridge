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

    internal static ValidatedMacroPackage Inspect(OfficeDocumentFormat format, string mainPart,
        IEnumerable<string> partPaths, Func<string, XmlReader> openPart, CancellationToken ct,
        Func<string, string>? partDigest = null)
    {
        var entries = partPaths.ToDictionary(path => path, StringComparer.OrdinalIgnoreCase);
        var overrides = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var defaults = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        using (var manifest = openPart(ExcelWorkbookPart.ContentTypes))
        {
            while (manifest.Read())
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
        }

        string? ContentType(string part) => overrides.GetValueOrDefault(part) ??
            defaults.GetValueOrDefault(Path.GetExtension(part).TrimStart('.'));

        var readOnly = entries.Keys.Any(path => path.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase) ||
            RequiresReadOnly(path)) || overrides.Values.Concat(defaults.Values).Any(RequiresReadOnly);
        var protectedParts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var path in entries.Keys)
        {
            if (IsVba(path) || ContentType(path) is { } type && IsVba(type))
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
            foreach (var link in ReadRelationships(name, part, openPart, ct))
            {
                if (link.Resolved is not { } target || !entries.TryGetValue(target, out var entry))
                    throw new InvalidDataException("A VBA part has an unsupported relationship target.");
                if (protectedParts.Add(entry)) pending.Enqueue(entry);
            }
        }

        // Keep only relationships in the VBA graph. Ordinary Office relationship
        // files may be large and are read without retaining their full contents.
        var links = new List<PackageLink>();
        foreach (var name in entries.Keys.Where(path => path.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
        {
            ct.ThrowIfCancellationRequested();
            if (RelationshipSource(name) is not { } source) continue;
            foreach (var link in ReadRelationships(name, source, openPart, ct))
            {
                readOnly |= RequiresReadOnly(link.Type);
                if (IsVba(link.Type) && (link.Resolved is not { } vbaPart || !entries.ContainsKey(vbaPart) ||
                    !MatchesVbaRelationship(link.Type, ContentType(vbaPart))))
                    throw new InvalidDataException("A VBA relationship has no matching internal VBA part.");
                if (protectedParts.Contains(source) || link.Resolved is { } resolved && protectedParts.Contains(resolved))
                    links.Add(link);
            }
        }

        var envelope = new
        {
            MainPart = mainPart,
            Parts = protectedParts.Order(StringComparer.Ordinal).Select(path =>
                new { Path = path, Type = ContentType(path), Sha256 = partDigest?.Invoke(path) }),
            Links = links.OrderBy(link => link.RelationshipPart, StringComparer.Ordinal).ThenBy(link => link.Id, StringComparer.Ordinal),
        };
        using var sha256 = SHA256.Create();
        using var sink = new CryptoStream(Stream.Null, sha256, CryptoStreamMode.Write);
        JsonSerializer.Serialize(sink, envelope);
        sink.FlushFinalBlock();
        return new(format.Extension, Convert.ToHexStringLower(sha256.Hash!), readOnly);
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

    private static IEnumerable<PackageLink> ReadRelationships(string name, string source, Func<string, XmlReader> openPart,
        CancellationToken ct)
    {
        using var reader = openPart(name);
        if (reader.MoveToContent() != XmlNodeType.Element || reader.LocalName != "Relationships" ||
            reader.NamespaceURI != RelationshipNamespace)
            throw new InvalidDataException("Invalid macro-enabled package relationships.");
        var ids = new HashSet<string>(StringComparer.Ordinal);
        while (reader.Read())
        {
            ct.ThrowIfCancellationRequested();
            if (reader.NodeType != XmlNodeType.Element) continue;
            var mode = reader.GetAttribute("TargetMode");
            if (reader.Depth != 1 || reader.LocalName != "Relationship" || reader.NamespaceURI != RelationshipNamespace ||
                reader.GetAttribute("Id") is not { Length: > 0 } id || !ids.Add(XmlConvert.VerifyNCName(id)) ||
                reader.GetAttribute("Type") is not { Length: > 0 } type || !Uri.TryCreate(type, UriKind.Absolute, out _) ||
                reader.GetAttribute("Target") is not { Length: > 0 } target || mode is not (null or "Internal" or "External"))
                throw new InvalidDataException("Invalid macro-enabled package relationship.");

            var fragment = target.IndexOf('#');
            var partTarget = fragment < 0 || IsVba(type) ? target : target[..fragment];
            var resolved = mode == "External" ? null : partTarget.Length == 0 ? source :
                ExcelWorkbookPart.ResolvePart(source, partTarget, mode, requirePackageTarget: true);
            yield return new(name, id, type, target, mode, resolved);
        }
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

    private sealed record PackageLink(string RelationshipPart, string Id, string Type,
        string Target, string? Mode, string? Resolved);
}
