using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace CellBridge.AspNetCore;

internal static class OcsPresentationNames
{
    internal const int PartUncompressedLimit = 1024 * 1024;
    internal const int MappingCompressedLimit = 16 * 1024 * 1024;
    internal const int MappingExpandedLimit = 64 * 1024 * 1024;

    private const string Presentation = "ppt/presentation.xml";
    private const string PresentationRelationships = "ppt/_rels/presentation.xml.rels";
    private const string ContentTypes = "[Content_Types].xml";
    private const string P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private const string P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
    private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace Types = "http://schemas.openxmlformats.org/package/2006/content-types";

    private sealed record PartKind(string Prefix, string Element, string Relationship);
    private static readonly PartKind Slide = new("ppt/slides/slide", "sld", R + "/slide");
    private static readonly PartKind Master = new("ppt/slideMasters/slideMaster", "sldMaster", R + "/slideMaster");
    private static readonly PartKind Layout = new("ppt/slideLayouts/slideLayout", "sldLayout", R + "/slideLayout");
    private const string ThemePrefix = "ppt/theme/theme";
    private const string ThemeRelationship = R + "/theme";

    internal static bool IsPresentationMetadata(string name) =>
        name == ContentTypes || name.EndsWith(".rels", StringComparison.Ordinal);

    internal static bool IsMappingPart(string name) =>
        IsStructuralMappingPart(name) || IsSlideOrLayoutPart(name);

    internal static bool IsSlideOrLayoutPart(string name) =>
        IsPart(name, Slide.Prefix) || IsPart(name, Layout.Prefix);

    internal static bool IsStructuralMappingPart(string name) =>
        name is Presentation or PresentationRelationships ||
        IsPart(name, Master.Prefix) ||
        TryGetSource(name, out string source) && IsPart(source, Master.Prefix);

    internal static bool IsNamingPart(string name) =>
        IsSlideOrLayoutPart(name) || IsPart(name, Master.Prefix) || IsTheme(name);

    internal static bool TryParseWireIds(string path, IReadOnlyDictionary<string, string> parentAliases,
        out uint refId, out uint creationId)
    {
        refId = creationId = 0;
        var kind = SlideOrLayoutKind(path);
        if (kind is null) return false;

        string wire = parentAliases.TryGetValue(path, out string? alias) ? alias : path;
        if (!IsPart(wire, kind.Prefix)) return false;
        var suffix = wire.AsSpan(kind.Prefix.Length);
        if (suffix[0] != '_') return false;
        var ids = suffix[1..^4];
        int separator = ids.IndexOf('_');
        return separator >= 0 &&
            uint.TryParse(ids[..separator], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out refId) &&
            uint.TryParse(ids[(separator + 1)..], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out creationId) &&
            suffix.SequenceEqual(WireSuffix(refId, creationId));
    }

    internal static Dictionary<string, string> Build(
        IReadOnlySet<string> names, Func<string, Stream> openXml, CancellationToken ct,
        Func<string, uint?>? tryGetVerifiedCreationId = null)
    {
        ct.ThrowIfCancellationRequested();
        var mapping = new AliasBuilder(names);

        var references = ReadPart(Presentation, "presentation", OpenPart, ct).References;
        var relationships = ReadRelationships(Presentation);
        foreach (var reference in references)
        {
            string path = ReferencedPart(Presentation, reference, relationships);
            if (reference.Kind != Master)
            {
                RecordName(path, reference);
                continue;
            }

            var part = ReadPart(path, Master.Element, OpenPart, ct);
            string suffix = WireSuffix(reference.Id, part.CreationId);
            mapping.AddPart(path, Master.Prefix, suffix);
            var masterRelationships = ReadRelationships(path);
            bool hasTheme = false;
            foreach (var relationship in masterRelationships.Values)
            {
                if ((string?)relationship.Attribute("Type") != ThemeRelationship) continue;
                if (hasTheme) throw new InvalidDataException($"'{path}' has multiple theme relationships.");
                hasTheme = true;
                mapping.AddPart(InternalTarget(path, relationship), ThemePrefix, suffix);
            }

            foreach (var layout in part.References)
            {
                string layoutPath = ReferencedPart(path, layout, masterRelationships);
                RecordName(layoutPath, layout);
            }
        }

        foreach (string name in mapping.Names)
        {
            ct.ThrowIfCancellationRequested();
            string part = TryGetSource(name, out string source) ? source : name;
            if (IsNamingPart(part) && !mapping.Mapped.Contains(part))
                throw new InvalidDataException($"No supported PowerPoint naming relationship for '{name}'.");
        }
        return mapping.Aliases;

        void RecordName(string path, Reference reference)
        {
            uint creationId = tryGetVerifiedCreationId?.Invoke(path) ??
                ReadPart(path, reference.Kind.Element, OpenPart, ct).CreationId;
            mapping.AddPart(path, reference.Kind.Prefix, WireSuffix(reference.Id, creationId));
        }

        Stream OpenPart(string path) => OpenMappingPart(path, mapping.Names, openXml, ct);

        Dictionary<string, XElement> ReadRelationships(string path)
        {
            string name = RelationshipsPath(path);
            using var stream = OpenPart(name);
            var root = LoadMetadata(stream, name, Rel + "Relationships", ct);
            var result = new Dictionary<string, XElement>(StringComparer.Ordinal);
            foreach (var relationship in root.Elements(Rel + "Relationship"))
            {
                ct.ThrowIfCancellationRequested();
                if (!result.TryAdd(Required(relationship, "Id"), relationship))
                    throw new InvalidDataException($"Duplicate relationship ID in '{name}'.");
            }
            return result;
        }
    }

    // The verified parent supplies naming IDs when the reference graph is unchanged.
    internal static Dictionary<string, string> UpdateForUnchangedStructure(IReadOnlySet<string> names,
        IReadOnlySet<string> parentNames, IReadOnlyDictionary<string, string> parentAliases,
        IReadOnlySet<string> changedSlideOrLayoutPaths, Func<string, Stream> openXml, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        var mapping = new AliasBuilder(names);
        foreach (var (path, wire) in parentAliases)
        {
            ct.ThrowIfCancellationRequested();
            if (changedSlideOrLayoutPaths.Contains(path) ||
                TryGetSource(path, out string source) && changedSlideOrLayoutPaths.Contains(source))
                continue;
            mapping.AddAlias(path, wire);
        }

        foreach (string path in changedSlideOrLayoutPaths)
        {
            ct.ThrowIfCancellationRequested();
            var kind = SlideOrLayoutKind(path);
            if (kind is null || !parentNames.Contains(path) ||
                !TryParseWireIds(path, parentAliases, out uint refId, out _))
                throw new InvalidDataException($"Missing, unsupported, or ambiguous PowerPoint part '{path}'.");
            uint creationId = ReadPart(path, kind.Element, OpenPart, ct).CreationId;
            mapping.AddPart(path, kind.Prefix, WireSuffix(refId, creationId));
        }
        return mapping.Aliases;

        Stream OpenPart(string path) => OpenMappingPart(path, mapping.Names, openXml, ct);
    }

    private static PartKind? SlideOrLayoutKind(string path) =>
        IsPart(path, Slide.Prefix) ? Slide : IsPart(path, Layout.Prefix) ? Layout : null;

    private static string WireSuffix(uint refId, uint creationId) =>
        FormattableString.Invariant($"_{refId:X}_{creationId:X}.xml");

    private static Stream OpenMappingPart(string path, IReadOnlySet<string> names, Func<string, Stream> openXml,
        CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (!names.Contains(path) || !IsMappingPart(path))
            throw new InvalidDataException($"Missing or unsupported PowerPoint metadata '{path}'.");
        return openXml(path);
    }

    private sealed class AliasBuilder
    {
        private readonly HashSet<string> occupied;
        internal HashSet<string> Names { get; }
        internal HashSet<string> Mapped { get; } = new(StringComparer.Ordinal);
        internal Dictionary<string, string> Aliases { get; } = new(StringComparer.Ordinal);

        internal AliasBuilder(IReadOnlySet<string> names)
        {
            Names = new(names, StringComparer.Ordinal);
            occupied = new(names, StringComparer.OrdinalIgnoreCase);
            if (occupied.Count != Names.Count)
                throw new InvalidDataException("Ambiguous casing in PowerPoint part names.");
        }

        internal void AddPart(string path, string prefix, string suffix)
        {
            if (!IsPart(path, prefix) || !Names.Contains(path) || !Mapped.Add(path))
                throw new InvalidDataException($"Missing, unsupported, or ambiguous PowerPoint part '{path}'.");

            string wire = prefix + suffix;
            if (path == wire) return;
            if (path.AsSpan(prefix.Length, path.Length - prefix.Length - 4).ContainsAnyExceptInRange('0', '9'))
                throw new InvalidDataException($"'{path}' disagrees with its PowerPoint naming IDs.");
            AddAlias(path, wire);
            // A client can create the first relationship after joining. Its
            // host name must follow the source part even if no .rels exists yet.
            AddAlias(RelationshipsPath(path), RelationshipsPath(wire));
        }

        internal void AddAlias(string path, string wire)
        {
            if (!occupied.Add(wire))
                throw new InvalidDataException($"PowerPoint naming collision at '{wire}'.");
            Aliases.Add(path, wire);
        }
    }

    internal static bool Rewrite(string name, Stream input, Stream output,
        IReadOnlyDictionary<string, string> aliases, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        bool contentTypes = name == ContentTypes;
        if (aliases.Count == 0 || !TryGetSource(name, out string source) && !contentTypes)
            return false;
        if (!contentTypes) ResolveTarget("", "/" + name);

        var root = LoadMetadata(input, name, contentTypes ? Types + "Types" : Rel + "Relationships", ct);
        bool changed = false;
        foreach (var element in root.Elements(contentTypes ? Types + "Override" : Rel + "Relationship"))
        {
            ct.ThrowIfCancellationRequested();
            if (!contentTypes && (string?)element.Attribute("TargetMode") == "External") continue;
            var attribute = element.Attribute(contentTypes ? "PartName" : "Target");
            string target = contentTypes ? Required(element, "PartName") : RequiredInternalTarget(element);
            int fragment = contentTypes ? -1 : target.IndexOf('#');
            string path = fragment < 0 ? target : target[..fragment];
            // A fragment-only reference stays relative to its own part after a rename.
            if (path.Length == 0 && fragment == 0 && source.Length != 0) continue;
            if (contentTypes && !path.StartsWith('/'))
                throw new InvalidDataException("A content type override requires an absolute package path.");
            string resolved = ResolveTarget(source, path);
            if (!aliases.TryGetValue(resolved, out string? replacement) || replacement == resolved) continue;

            string directory = DirectoryOf(resolved);
            if (!replacement.StartsWith(directory, StringComparison.Ordinal) ||
                !IsPathSegment(replacement.AsSpan(directory.Length)))
                throw new InvalidDataException($"Invalid PowerPoint alias for '{resolved}'.");

            string targetDirectory = DirectoryOf(path);
            attribute!.Value = targetDirectory + replacement[directory.Length..] +
                (fragment < 0 ? "" : target[fragment..]);
            changed = true;
        }

        if (!changed) return false;
        ct.ThrowIfCancellationRequested();
        var document = root.Document!;
        using var writer = XmlWriter.Create(output, new XmlWriterSettings
        {
            Encoding = new UTF8Encoding(false),
            OmitXmlDeclaration = document.Declaration is null,
            NewLineHandling = NewLineHandling.Entitize,
        });
        document.Save(writer);
        return true;
    }

    private sealed record Reference(PartKind Kind, uint Id, string RelationshipId);

    private static (uint CreationId, List<Reference> References) ReadPart(string path, string root,
        Func<string, Stream> openXml, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        using var stream = openXml(path);
        using var reader = XmlReader.Create(stream, ReaderSettings(64 * 1024 * 1024));
        try
        {
            if (reader.MoveToContent() != XmlNodeType.Element || !Is(reader, root, P))
                throw new InvalidDataException($"Unexpected PowerPoint root in '{path}'.");
            uint? creationId = null;
            bool commonSlide = false;
            var references = new List<Reference>();
            var lists = new HashSet<PartKind>();
            while (reader.Read())
            {
                ct.ThrowIfCancellationRequested();
                if (reader is not { NodeType: XmlNodeType.Element, Depth: 1, NamespaceURI: P }) continue;
                if (root != "presentation" && reader.LocalName == "cSld")
                {
                    if (commonSlide) throw new InvalidDataException($"Multiple common slides in '{path}'.");
                    commonSlide = true;
                    using var subtree = reader.ReadSubtree();
                    creationId = ReadCreationId(subtree, path, ct);
                }
                else
                {
                    var kind = reader.LocalName switch
                    {
                        "sldIdLst" when root == "presentation" => Slide,
                        "sldMasterIdLst" when root == "presentation" => Master,
                        "sldLayoutIdLst" when root == "sldMaster" => Layout,
                        _ => null,
                    };
                    if (kind is null) continue;
                    if (!lists.Add(kind)) throw new InvalidDataException($"Duplicate ID list in '{path}'.");
                    using var subtree = reader.ReadSubtree();
                    ReadReferences(subtree, kind, path, references, ct);
                }
            }
            if (root != "presentation" && creationId is null)
                throw new InvalidDataException($"Missing PowerPoint creation ID in '{path}'.");
            return (creationId.GetValueOrDefault(), references);
        }
        catch (XmlException ex)
        {
            throw new InvalidDataException($"Invalid PowerPoint XML in '{path}'.", ex);
        }
    }

    private static uint ReadCreationId(XmlReader reader, string path, CancellationToken ct)
    {
        uint? result = null;
        bool extensionList = false, extension = false;
        while (reader.Read())
        {
            ct.ThrowIfCancellationRequested();
            if (reader.NodeType != XmlNodeType.Element) continue;
            switch (reader.Depth)
            {
                case 1: extensionList = Is(reader, "extLst", P); break;
                case 2: extension = Is(reader, "ext", P); break;
                case 3 when extensionList && extension && Is(reader, "creationId", P14):
                    if (result is not null) throw new InvalidDataException($"Duplicate creation ID in '{path}'.");
                    result = ReadId(reader.GetAttribute("val"), path);
                    break;
            }
        }
        return result ?? throw new InvalidDataException($"Missing PowerPoint creation ID in '{path}'.");
    }

    private static void ReadReferences(XmlReader reader, PartKind kind, string path, List<Reference> references,
        CancellationToken ct)
    {
        var ids = new HashSet<uint>();
        var relationships = new HashSet<string>(StringComparer.Ordinal);
        string element = kind.Element + "Id";
        while (reader.Read())
        {
            ct.ThrowIfCancellationRequested();
            if (reader is not { NodeType: XmlNodeType.Element, Depth: 1 } || !Is(reader, element, P)) continue;
            uint id = ReadId(reader.GetAttribute("id"), path);
            string? relationship = reader.GetAttribute("id", R);
            bool validId = kind == Slide ? id is >= 256 and < 0x80000000 : id >= 0x80000000;
            if (!validId || !ids.Add(id) || string.IsNullOrEmpty(relationship) || !relationships.Add(relationship))
                throw new InvalidDataException($"Missing, invalid, or duplicate PowerPoint reference in '{path}'.");
            references.Add(new(kind, id, relationship));
        }
    }

    private static string ReferencedPart(string owner, Reference reference, Dictionary<string, XElement> relationships)
    {
        if (!relationships.TryGetValue(reference.RelationshipId, out var relationship) ||
            (string?)relationship.Attribute("Type") != reference.Kind.Relationship)
            throw new InvalidDataException($"Missing or unexpected relationship '{reference.RelationshipId}' in '{owner}'.");
        return InternalTarget(owner, relationship);
    }

    private static string InternalTarget(string owner, XElement relationship) =>
        ResolveTarget(owner, RequiredInternalTarget(relationship));

    private static string RequiredInternalTarget(XElement relationship)
    {
        if ((string?)relationship.Attribute("TargetMode") is not (null or "Internal") ||
            relationship.Attribute(XNamespace.Xml + "base") is not null)
            throw new InvalidDataException("Unsupported internal package relationship.");
        return Required(relationship, "Target");
    }

    private static string ResolveTarget(string owner, string target)
    {
        bool absolute = target.StartsWith('/');
        var segments = new List<string>();
        string directory = DirectoryOf(owner);
        if (!absolute && directory.Length > 0) segments.AddRange(directory[..^1].Split('/'));
        string[] targetSegments = (absolute ? target[1..] : target).Split('/');
        for (int i = 0; i < targetSegments.Length; i++)
        {
            string segment = targetSegments[i];
            if (!absolute && i < targetSegments.Length - 1)
            {
                if (segment == ".") continue;
                if (segment == ".." && segments.Count > 0)
                {
                    segments.RemoveAt(segments.Count - 1);
                    continue;
                }
            }
            if (!IsPathSegment(segment))
                throw new InvalidDataException($"Invalid package target '{target}' from '{owner}'.");
            segments.Add(segment);
        }
        return string.Join('/', segments);
    }

    private static bool IsPathSegment(ReadOnlySpan<char> segment)
    {
        if (segment.IsEmpty || segment[^1] == '.') return false;
        for (int i = 0; i < segment.Length; i++)
        {
            char c = segment[i];
            if (char.IsControl(c) || char.IsWhiteSpace(c) || c is '/' or '\\' or ':' or '?' or '#') return false;
            if (c != '%') continue;
            if (i + 2 >= segment.Length ||
                !byte.TryParse(segment.Slice(i + 1, 2), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture,
                    out byte escaped) ||
                char.IsAsciiLetterOrDigit((char)escaped) || escaped is (byte)'.' or (byte)'-' or (byte)'_' or (byte)'~'
                    or (byte)'/' or (byte)'\\' or < 32 or 127)
                return false;
            i += 2;
        }
        return true;
    }

    internal static bool TryGetSource(string name, out string source)
    {
        source = "";
        if (name == "_rels/.rels") return true;
        string directory = DirectoryOf(name);
        if ((directory != "_rels/" && !directory.EndsWith("/_rels/", StringComparison.Ordinal)) ||
            !name.EndsWith(".rels", StringComparison.Ordinal) || name.Length <= directory.Length + 5)
            return false;
        source = directory[..^6] + name[directory.Length..^5];
        return true;
    }

    private static bool Is(XmlReader reader, string localName, string ns) =>
        reader.LocalName == localName && reader.NamespaceURI == ns;

    private static bool IsPart(string name, string prefix) =>
        name.Length > prefix.Length + 4 && name.StartsWith(prefix, StringComparison.Ordinal) &&
        name.EndsWith(".xml", StringComparison.Ordinal) && !name.AsSpan(prefix.Length).Contains('/');

    // Theme overrides have their own part identity. A theme named here must have a slide-master owner.
    private static bool IsTheme(string name) => IsPart(name, ThemePrefix) &&
        !name.StartsWith(ThemePrefix + "Override", StringComparison.Ordinal);

    internal static string RelationshipsPath(string part) =>
        DirectoryOf(part) + "_rels/" + part[(part.LastIndexOf('/') + 1)..] + ".rels";

    private static string DirectoryOf(string part) => part[..(part.LastIndexOf('/') + 1)];

    private static string Required(XElement element, string name) =>
        (string?)element.Attribute(name) is { Length: > 0 } value ? value :
            throw new InvalidDataException($"Missing '{name}' on package metadata element '{element.Name.LocalName}'.");

    private static uint ReadId(string? value, string path) =>
        uint.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out uint id) ? id :
            throw new InvalidDataException($"Invalid PowerPoint ID in '{path}'.");

    private static XmlReaderSettings ReaderSettings(int maxCharacters) => new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        XmlResolver = null,
        MaxCharactersInDocument = maxCharacters,
    };

    private static XElement LoadMetadata(Stream stream, string name, XName expectedRoot, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        using var reader = XmlReader.Create(stream, ReaderSettings(4 * 1024 * 1024));
        try
        {
            var root = XDocument.Load(reader, LoadOptions.PreserveWhitespace).Root;
            ct.ThrowIfCancellationRequested();
            if (root?.Name != expectedRoot || root.Attribute(XNamespace.Xml + "base") is not null)
                throw new InvalidDataException($"Unexpected package metadata in '{name}'.");
            return root;
        }
        catch (XmlException ex)
        {
            throw new InvalidDataException($"Invalid package metadata in '{name}'.", ex);
        }
    }
}
