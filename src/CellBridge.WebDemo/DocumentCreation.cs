using CellBridge.Storage;

namespace CellBridge.WebDemo;

/// <summary>JSON body accepted by the demo's document creation endpoint.</summary>
public sealed record CreateDocumentRequest(string? Name, string? Type);

/// <summary>Outcome returned by <see cref="DocumentCreation.TryCreate"/>.</summary>
public sealed record DocumentCreationResult(
    bool Created,
    bool Conflict,
    string? Error,
    DocumentListing? Document)
{
    public static DocumentCreationResult Invalid(string error) => new(false, false, error, null);
    public static DocumentCreationResult AlreadyExists(string name) =>
        new(false, true, $"A document named '{name}' already exists.", null);
}

/// <summary>
/// Creates blank Office documents and UTF-8 notes in the demo library.
/// </summary>
public static class DocumentCreation
{
    private static readonly HashSet<string> SupportedTypes =
        new(StringComparer.OrdinalIgnoreCase) { "docx", "xlsx", "pptx", "md", "txt" };

    public static DocumentCreationResult TryCreate(DocumentStore store, string? name, string? type)
    {
        ArgumentNullException.ThrowIfNull(store);
        var template = Prepare(name, type, out var error);
        if (template is null) return DocumentCreationResult.Invalid(error!);
        if (!store.TryAdd(template.EscapedPath, template.Content, out var document))
            return DocumentCreationResult.AlreadyExists(template.Name);

        lock (document)
        {
            return new DocumentCreationResult(true, false, null,
                new DocumentListing(document.Url, template.Name, DocumentLibrary.ContentType(template.Name),
                    document.ContentLength, document.ContentVersion,
                    document.LastModifiedUtc, document.Sessions.Count));
        }
    }

    internal sealed record BlankDocument(string Name, byte[] Content)
    {
        public string EscapedPath { get; } = "/shared/" + Uri.EscapeDataString(Name);
    }

    internal static BlankDocument? Prepare(string? name, string? type, out string? error)
    {
        if (string.IsNullOrWhiteSpace(type) || !SupportedTypes.Contains(type.Trim().TrimStart('.')))
        {
            error = "Choose docx, xlsx, pptx, md or txt.";
            return null;
        }

        var extension = type.Trim().TrimStart('.').ToLowerInvariant();
        if (!TryNormalizeName(name, extension, out var fileName, out error))
            return null;

        var content = extension switch
        {
            "docx" => OfficeDocumentTemplates.CreateWordDocument(),
            "xlsx" => OfficeDocumentTemplates.CreateExcelWorkbook(),
            "pptx" => OfficeDocumentTemplates.CreatePowerPointPresentation(),
            "md" or "txt" => Array.Empty<byte>(),
            _ => throw new InvalidOperationException("Unsupported document type."),
        };

        return new BlankDocument(fileName, content);
    }

    private static bool TryNormalizeName(string? requested, string extension,
        out string fileName, out string? error)
    {
        fileName = string.Empty;
        error = null;
        if (string.IsNullOrWhiteSpace(requested))
        {
            error = "Name is required.";
            return false;
        }

        var value = requested.Trim();
        if (value.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 ||
            value.Contains('/') || value.Contains('\\') || value is "." or ".." ||
            value.Any(char.IsControl))
        {
            error = "Name must be a safe file name without path separators.";
            return false;
        }

        var existingExtension = Path.GetExtension(value);
        if (string.IsNullOrEmpty(existingExtension))
        {
            fileName = value + "." + extension;
        }
        else if (!string.Equals(existingExtension, "." + extension,
                     StringComparison.OrdinalIgnoreCase))
        {
            error = $"Name must use the .{extension} extension.";
            return false;
        }
        else
        {
            fileName = value;
        }

        if (fileName.Length > 180)
        {
            error = "Name is too long.";
            return false;
        }

        var stem = Path.GetFileNameWithoutExtension(fileName).TrimEnd('.', ' ');
        if (stem.Length == 0 || stem.EndsWith(' ') || fileName.EndsWith('.') || fileName.EndsWith(' '))
        {
            error = "Name must contain a file name and cannot end with a dot or space.";
            return false;
        }

        var reserved = stem.ToUpperInvariant();
        if (reserved is "CON" or "PRN" or "AUX" or "NUL" ||
            (reserved.Length == 4 && reserved[0] == 'C' && reserved[1] == 'O' && reserved[2] == 'M' && reserved[3] is >= '1' and <= '9') ||
            (reserved.Length == 4 && reserved[0] == 'L' && reserved[1] == 'P' && reserved[2] == 'T' && reserved[3] is >= '1' and <= '9'))
        {
            error = "That name is reserved by Windows.";
            return false;
        }

        return true;
    }
}
