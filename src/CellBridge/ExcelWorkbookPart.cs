using System.Xml;

namespace CellBridge;

internal static class ExcelWorkbookPart
{
    internal const string ContentTypes = "[Content_Types].xml";
    internal const string RootRelationships = "_rels/.rels";
    internal const string WorkbookNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string PackageRelationshipsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string ContentTypesNamespace = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string OfficeDocumentRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
    private const string StrictOfficeDocumentRelationship = "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument";

    internal static (string Path, OfficeDocumentFormat Format) Find(Func<string, XmlReader> openPart,
        CancellationToken cancellationToken = default)
    {
        try
        {
            string path;
            using (var relationships = openPart(RootRelationships))
                path = ReadOfficeDocumentTargetAsync(relationships, cancellationToken).GetAwaiter().GetResult();
            using var manifest = openPart(ContentTypes);
            var (contentType, _, hasVba) = ReadContentTypeAsync(manifest, path, cancellationToken).GetAwaiter().GetResult();
            var format = OfficeDocumentFormat.ForMainContentType(contentType);
            if (format?.Extension is not (".xlsx" or ".xlsm"))
                throw new InvalidDataException("The package is not an .xlsx or .xlsm workbook.");
            if (!format.MacroEnabled && hasVba)
                throw new InvalidDataException("A macro-free workbook contains VBA part declarations.");
            return (path, format);
        }
        catch (XmlException error)
        {
            throw new InvalidDataException("The workbook package metadata contains invalid XML.", error);
        }
    }

    internal static async ValueTask<string> ReadOfficeDocumentTargetAsync(XmlReader reader, CancellationToken cancellationToken)
    {
        await RequireRootAsync(reader, "Relationships", PackageRelationshipsNamespace);
        var ids = new HashSet<string>(StringComparer.Ordinal);
        string? path = null;
        while (await ReadMetadataElementAsync(reader, PackageRelationshipsNamespace, cancellationToken))
        {
            var id = reader.GetAttribute("Id");
            var type = reader.GetAttribute("Type");
            var target = reader.GetAttribute("Target");
            var mode = reader.GetAttribute("TargetMode");
            if (reader.LocalName != "Relationship" || string.IsNullOrEmpty(id) || !ids.Add(XmlConvert.VerifyNCName(id)) ||
                !Uri.TryCreate(type, UriKind.Absolute, out _) || string.IsNullOrWhiteSpace(target) ||
                mode is not (null or "Internal" or "External"))
                throw new InvalidDataException("The workbook has a malformed package relationship.");

            if (type is not (OfficeDocumentRelationship or StrictOfficeDocumentRelationship))
                continue;
            if (path is not null)
                throw new InvalidDataException("The workbook has multiple Office document relationships.");
            path = ResolvePart("", target, mode, requirePackageTarget: true);
        }
        return path ?? throw new InvalidDataException("The workbook has no Office document relationship.");
    }

    internal static async ValueTask<(string? ContentType, bool HasMacroMain, bool HasVba)> ReadContentTypeAsync(
        XmlReader reader, string path, CancellationToken cancellationToken)
    {
        await RequireRootAsync(reader, "Types", ContentTypesNamespace);
        var extension = Path.GetExtension(path).TrimStart('.');
        var partName = "/" + path;
        string? overrideType = null;
        string? defaultType = null;
        bool hasMacroMain = false;
        bool hasVba = false;
        while (await ReadMetadataElementAsync(reader, ContentTypesNamespace, cancellationToken))
        {
            if (reader.GetAttribute("ContentType") is { } contentType)
            {
                hasMacroMain |= OfficeDocumentFormat.ForMainContentType(contentType)?.MacroEnabled == true;
                hasVba |= AspNetCore.MacroPackageValidation.IsVba(contentType);
            }
            switch (reader.LocalName)
            {
                case "Override":
                    if (string.Equals(reader.GetAttribute("PartName"), partName, StringComparison.OrdinalIgnoreCase))
                        overrideType = ReadUniqueContentType(reader, overrideType);
                    break;
                case "Default":
                    if (extension.Length != 0 && string.Equals(reader.GetAttribute("Extension"), extension,
                        StringComparison.OrdinalIgnoreCase))
                        defaultType = ReadUniqueContentType(reader, defaultType);
                    break;
                default:
                    throw new InvalidDataException("The workbook has an invalid content type manifest.");
            }
        }
        return (overrideType ?? defaultType, hasMacroMain, hasVba);
    }

    private static string ReadUniqueContentType(XmlReader reader, string? previousType)
    {
        if (previousType is not null || reader.GetAttribute("ContentType") is not { Length: > 0 } contentType)
            throw new InvalidDataException("The workbook has a missing or ambiguous content type.");
        return contentType;
    }

    private static async ValueTask RequireRootAsync(XmlReader reader, string name, string xmlNamespace)
    {
        var node = reader.Settings?.Async == true ? await reader.MoveToContentAsync() : reader.MoveToContent();
        if (node != XmlNodeType.Element || reader.LocalName != name || reader.NamespaceURI != xmlNamespace)
            throw new InvalidDataException($"The workbook package is missing a valid '{name}' XML root.");
    }

    private static async ValueTask<bool> ReadMetadataElementAsync(XmlReader reader, string xmlNamespace,
        CancellationToken cancellationToken)
    {
        bool asynchronous = reader.Settings?.Async == true;
        while (asynchronous ? await reader.ReadAsync() : reader.Read())
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (reader.NodeType is XmlNodeType.Text or XmlNodeType.CDATA && !string.IsNullOrWhiteSpace(reader.Value))
                throw new InvalidDataException("The workbook has unexpected text in package metadata.");
            if (reader.NodeType != XmlNodeType.Element)
                continue;
            if (reader.Depth != 1 || reader.NamespaceURI != xmlNamespace)
                throw new InvalidDataException("The workbook has an unexpected element in package metadata.");
            return true;
        }
        return false;
    }

    internal static string ResolvePart(string source, string target, string? targetMode, bool requirePackageTarget)
    {
        if (requirePackageTarget)
        {
            if (target.Length == 0 || target.Length != target.AsSpan().Trim().Length ||
                target.IndexOfAny(['\\', ':', '?', '#']) >= 0 || !HasValidEscapes(target) ||
                Uri.UnescapeDataString(target).Any(char.IsControl) ||
                targetMode is not (null or "Internal"))
                throw new InvalidDataException("An Excel part relationship has an invalid package target.");

            var absolute = target.StartsWith('/');
            var depth = absolute ? 0 : source.Count(character => character == '/');
            foreach (var segment in (absolute ? target[1..] : target).Split('/'))
            {
                if (segment is "" or "." || segment == ".." && depth == 0)
                    throw new InvalidDataException("An Excel part relationship has an invalid package target.");
                depth += segment == ".." ? -1 : 1;
            }
            if (depth == 0)
                throw new InvalidDataException("An Excel part relationship has an invalid package target.");

            // Protect existing escapes so URI resolution preserves their ZIP entry spelling.
            source = source.Replace("%", "%25", StringComparison.Ordinal);
            target = target.Replace("%", "%25", StringComparison.Ordinal);
        }

        var origin = new Uri("https://package.invalid/" + source);
        if (targetMode == "External" || !Uri.TryCreate(origin, target, out var uri) || uri.Host != origin.Host ||
            uri.Scheme != origin.Scheme || uri.Query.Length > 0 || uri.Fragment.Length > 0 ||
            requirePackageTarget && uri.AbsolutePath.EndsWith('/'))
            throw new InvalidDataException("An Excel part relationship has an invalid package target.");
        var path = uri.AbsolutePath.TrimStart('/');
        return requirePackageTarget ? Uri.UnescapeDataString(path) : path;
    }

    private static bool HasValidEscapes(string target)
    {
        for (var index = target.IndexOf('%'); index >= 0; index = target.IndexOf('%', index))
        {
            if (!Uri.IsHexEncoding(target, index))
                return false;

            var character = Uri.HexUnescape(target, ref index);
            if (char.IsAsciiLetterOrDigit(character) || character is '/' or '\\' or '-' or '.' or '_' or '~')
                return false;
        }
        return true;
    }
}
