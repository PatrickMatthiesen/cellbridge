using System.Net.Http.Headers;
using System.Text.RegularExpressions;
using System.Xml;

namespace CellBridge.AspNetCore;

/// <summary>Projects a native PowerPoint content type delta onto the saved host package.</summary>
internal static class OcsPresentationContentTypes
{
    private const string Namespace = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string OfficeType = "application/vnd.openxmlformats-officedocument.";
    private const string PresentationType = OfficeType + "presentationml.";
    private const string MainType = PresentationType + "presentation.main+xml";
    private const string MainPart = "ppt/presentation.xml";
    private const string XmlType = "application/xml";
    private const string RelationshipsType = "application/vnd.openxmlformats-package.relationships+xml";

    private static readonly XmlReaderSettings ReaderSettings = new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        XmlResolver = null,
        MaxCharactersInDocument = 4 * 1024 * 1024,
        IgnoreComments = true,
        IgnoreWhitespace = true
    };

    // Office uses numbered package parts and, for collaboration, hex IDs followed by a hex discriminator.
    private static readonly Regex NativeIndex = new(@"\A_[0-9a-fA-F]{1,8}_[0-9a-fA-F]{1,8}\z",
        RegexOptions.NonBacktracking);

    internal static void WriteHost(Stream original, Stream? wire, Stream output, IReadOnlySet<string> finalNames,
        IReadOnlyDictionary<string, string> wireToHost, CancellationToken ct)
    {
        var host = ReadManifest(original, ct);
        var main = host.Overrides.GetValueOrDefault(MainPart) ?? host.Defaults.GetValueOrDefault("xml");
        if (!SameType(main, MainType) || !finalNames.Any(name => name == MainPart))
            throw new InvalidDataException("A PowerPoint content type projection requires the original .pptx main part.");

        var defaults = new Dictionary<string, string>(host.Defaults, StringComparer.OrdinalIgnoreCase);
        var wireOverrides = new Dictionary<string, string>(StringComparer.Ordinal);
        var renamedTypes = new Dictionary<string, string>(StringComparer.Ordinal);
        var renames = new Dictionary<string, string>(wireToHost, StringComparer.Ordinal);
        foreach (var (source, target) in renames)
        {
            ct.ThrowIfCancellationRequested();
            if (KnownType(source) is { } known)
                AddType(renamedTypes, target, known);
        }

        if (wire is not null)
        {
            var incoming = ReadManifest(wire, ct);
            foreach (var (extension, type) in incoming.Defaults)
            {
                ct.ThrowIfCancellationRequested();
                // A sparse upload's generic XML default supplies no new type information.
                if (extension.Equals("xml", StringComparison.OrdinalIgnoreCase) && IsGenericXml(type) &&
                    defaults.ContainsKey(extension))
                    continue;
                AddType(defaults, extension, type);
            }
            foreach (var (name, type) in incoming.Overrides)
            {
                ct.ThrowIfCancellationRequested();
                AddType(wireOverrides, renames.GetValueOrDefault(name, name), type);
            }
        }
        AddType(defaults, "rels", RelationshipsType);
        defaults["rels"] = RelationshipsType;

        var overrides = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var name in finalNames)
        {
            ct.ThrowIfCancellationRequested();
            if (name == ExcelWorkbookPart.ContentTypes || name.EndsWith('/'))
                continue;
            if (MacroPackageValidation.IsVba(name))
                throw new InvalidDataException($"VBA parts are unsupported in a PowerPoint collaboration save: '{name}'.");

            var extension = Path.GetExtension(name).TrimStart('.');
            var defaultType = defaults.GetValueOrDefault(extension);
            var previousDefault = host.Defaults.GetValueOrDefault(extension);
            var previous = host.Overrides.GetValueOrDefault(name);
            var uploaded = wireOverrides.GetValueOrDefault(name);
            var expected = Agree(name, KnownType(name), renamedTypes.GetValueOrDefault(name));
            var declared = Agree(name, previous, uploaded);

            // An override wins over the extension fallback. A generic XML fallback cannot
            // supply the required type of a known PowerPoint part.
            if (declared is null && defaultType is not null && (!IsGenericXml(defaultType) || IsCustomXml(name)))
                declared = defaultType;
            var type = Agree(name, expected, declared);
            if (type is null || SameType(type, MainType) && name != MainPart ||
                SameType(type, RelationshipsType) && !extension.Equals("rels", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException($"No supported PowerPoint content type for part '{name}'.");

            // The original manifest alone cannot tell whether a default-typed member is new.
            // Keep the original specific default when there is no prior per-part declaration.
            if (previous is null && expected is null && previousDefault is not null && !IsGenericXml(previousDefault))
                Agree(name, previousDefault, type);

            if (previous is not null || uploaded is not null || !SameType(type, defaultType))
                overrides.Add(name, type);
        }

        ct.ThrowIfCancellationRequested();
        using var writer = XmlWriter.Create(output, new XmlWriterSettings { CloseOutput = false });
        writer.WriteStartElement("Types", Namespace);
        WriteEntries(writer, "Default", "Extension", "", defaults, ct);
        WriteEntries(writer, "Override", "PartName", "/", overrides, ct);
        writer.WriteEndElement();
    }

    private static Manifest ReadManifest(Stream stream, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        var manifest = new Manifest();
        try
        {
            using var reader = XmlReader.Create(stream, ReaderSettings);
            if (reader.MoveToContent() != XmlNodeType.Element || reader.LocalName != "Types" ||
                reader.NamespaceURI != Namespace)
                throw new InvalidDataException("Invalid PowerPoint content type manifest.");
            while (reader.Read())
            {
                ct.ThrowIfCancellationRequested();
                if (reader.NodeType is XmlNodeType.EndElement or XmlNodeType.ProcessingInstruction)
                    continue;
                if (reader.NodeType != XmlNodeType.Element || reader.Depth != 1 || reader.NamespaceURI != Namespace ||
                    reader.GetAttribute("ContentType") is not { } type || !IsSupportedType(type))
                    throw new InvalidDataException("Invalid PowerPoint content type declaration.");

                bool added = reader.LocalName switch
                {
                    "Default" when reader.GetAttribute("Extension") is { Length: > 0 } extension &&
                        extension.All(c => char.IsAsciiLetterOrDigit(c) || c is '-' or '_') =>
                        manifest.Defaults.TryAdd(extension, type),
                    "Override" when reader.GetAttribute("PartName") is { Length: > 1 } part && part[0] == '/' &&
                        !MacroPackageValidation.IsVba(part) &&
                        ExcelWorkbookPart.ResolvePart("", part, null, requirePackageTarget: true) == part[1..] =>
                        manifest.Overrides.TryAdd(part[1..], type),
                    _ => false
                };
                if (!added)
                    throw new InvalidDataException("Invalid or duplicate PowerPoint content type declaration.");
            }
            return manifest;
        }
        catch (XmlException error)
        {
            ct.ThrowIfCancellationRequested();
            throw new InvalidDataException("Invalid PowerPoint content types XML.", error);
        }
    }

    private static bool IsSupportedType(string type) =>
        MediaTypeHeaderValue.TryParse(type, out var media) && media.MediaType == type &&
        !type.Contains('*') && !MacroPackageValidation.IsVba(type) &&
        !type.Contains("macroEnabled", StringComparison.OrdinalIgnoreCase) &&
        !type.Contains("macrosheet", StringComparison.OrdinalIgnoreCase) &&
        (!type.EndsWith(".main+xml", StringComparison.OrdinalIgnoreCase) || SameType(type, MainType));

    private static string? KnownType(string name)
    {
        if (name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
            return RelationshipsType;
        return name switch
        {
            MainPart => MainType,
            "ppt/presProps.xml" => PresentationType + "presProps+xml",
            "ppt/viewProps.xml" => PresentationType + "viewProps+xml",
            "ppt/tableStyles.xml" => PresentationType + "tableStyles+xml",
            "ppt/revisionInfo.xml" => "application/vnd.ms-powerpoint.revisioninfo+xml", // MS-PPTX 2.1.2
            "docProps/core.xml" => "application/vnd.openxmlformats-package.core-properties+xml",
            "docProps/app.xml" => OfficeType + "extended-properties+xml",
            "docProps/custom.xml" => OfficeType + "custom-properties+xml",
            _ => IndexedType(name)
        };
    }

    private static string? IndexedType(string name)
    {
        int slash = name.LastIndexOf('/');
        if (slash < 0 || !name.EndsWith(".xml", StringComparison.Ordinal))
            return null;
        var (prefix, type, native) = name.AsSpan(0, slash) switch
        {
            "ppt/slides" => ("slide", PresentationType + "slide+xml", true),
            "ppt/slideLayouts" => ("slideLayout", PresentationType + "slideLayout+xml", true),
            "ppt/slideMasters" => ("slideMaster", PresentationType + "slideMaster+xml", true),
            "ppt/theme" => ("theme", OfficeType + "theme+xml", true),
            "ppt/notesSlides" => ("notesSlide", PresentationType + "notesSlide+xml", false),
            "ppt/notesMasters" => ("notesMaster", PresentationType + "notesMaster+xml", false),
            "ppt/handoutMasters" => ("handoutMaster", PresentationType + "handoutMaster+xml", false),
            _ => ("", null, false)
        };
        var stem = name.AsSpan((slash + 1)..^4);
        if (type is null || !stem.StartsWith(prefix, StringComparison.Ordinal))
            return null;
        var index = stem[prefix.Length..];
        return !index.IsEmpty && (!index.ContainsAnyExceptInRange('0', '9') || native && NativeIndex.IsMatch(index))
            ? type : null;
    }

    private static bool IsCustomXml(string name)
    {
        const string prefix = "customXml/item";
        return name.Length > prefix.Length + 4 && name.StartsWith(prefix, StringComparison.Ordinal) &&
            name.EndsWith(".xml", StringComparison.Ordinal) &&
            !name.AsSpan(prefix.Length..^4).ContainsAnyExceptInRange('0', '9');
    }

    private static bool IsGenericXml(string type) => SameType(type, XmlType) || SameType(type, "text/xml");

    private static bool SameType(string? left, string? right) => string.Equals(left, right, StringComparison.OrdinalIgnoreCase);

    private static string? Agree(string name, string? first, string? second)
    {
        if (first is not null && second is not null && !SameType(first, second))
            throw new InvalidDataException($"Conflicting PowerPoint content type declarations for '{name}'.");
        return first ?? second;
    }

    private static void AddType(Dictionary<string, string> types, string key, string type)
    {
        if (!types.TryAdd(key, type))
            Agree(key, types[key], type);
    }

    private static void WriteEntries(XmlWriter writer, string element, string attribute, string prefix,
        Dictionary<string, string> entries, CancellationToken ct)
    {
        foreach (var (key, type) in entries.OrderBy(entry => entry.Key, StringComparer.Ordinal))
        {
            ct.ThrowIfCancellationRequested();
            writer.WriteStartElement(element, Namespace);
            writer.WriteAttributeString(attribute, prefix + key);
            writer.WriteAttributeString("ContentType", type);
            writer.WriteEndElement();
        }
    }

    private sealed class Manifest
    {
        internal Dictionary<string, string> Defaults { get; } = new(StringComparer.OrdinalIgnoreCase);
        internal Dictionary<string, string> Overrides { get; } = new(StringComparer.Ordinal);
    }
}
