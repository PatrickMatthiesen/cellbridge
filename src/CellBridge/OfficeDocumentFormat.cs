namespace CellBridge;

internal sealed record OfficeDocumentFormat(string Extension, string MediaType, string MainContentType,
    string MainPart, string RootName, string RootNamespace, bool MacroEnabled)
{
    private const string OpenXml = "application/vnd.openxmlformats-officedocument.";
    private const string OfficeXml = "http://schemas.openxmlformats.org/";

    private static readonly OfficeDocumentFormat[] Formats =
    [
        new(".docx", OpenXml + "wordprocessingml.document", OpenXml + "wordprocessingml.document.main+xml",
            "word/document.xml", "document", OfficeXml + "wordprocessingml/2006/main", false),
        new(".xlsx", OpenXml + "spreadsheetml.sheet", OpenXml + "spreadsheetml.sheet.main+xml",
            "xl/workbook.xml", "workbook", ExcelWorkbookPart.WorkbookNamespace, false),
        new(".pptx", OpenXml + "presentationml.presentation", OpenXml + "presentationml.presentation.main+xml",
            "ppt/presentation.xml", "presentation", OfficeXml + "presentationml/2006/main", false),
        new(".docm", "application/vnd.ms-word.document.macroEnabled.12", "application/vnd.ms-word.document.macroEnabled.main+xml",
            "word/document.xml", "document", OfficeXml + "wordprocessingml/2006/main", true),
        new(".xlsm", "application/vnd.ms-excel.sheet.macroEnabled.12", "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
            "xl/workbook.xml", "workbook", ExcelWorkbookPart.WorkbookNamespace, true),
        new(".pptm", "application/vnd.ms-powerpoint.presentation.macroEnabled.12",
            "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml",
            "ppt/presentation.xml", "presentation", OfficeXml + "presentationml/2006/main", true),
    ];

    internal static OfficeDocumentFormat? ForPath(string path) => ForExtension(Path.GetExtension(path));

    internal static OfficeDocumentFormat? ForExtension(string extension) => Array.Find(Formats,
        format => format.Extension.Equals(extension, StringComparison.OrdinalIgnoreCase));

    internal static OfficeDocumentFormat? ForMainContentType(string? contentType) => Array.Find(Formats,
        format => format.MainContentType.Equals(contentType, StringComparison.OrdinalIgnoreCase));

    internal bool IsMainRoot(string name, string xmlNamespace) => name == RootName &&
        (xmlNamespace == RootNamespace || xmlNamespace == "http://purl.oclc.org/ooxml/" +
            RootNamespace[OfficeXml.Length..].Replace("/2006", "", StringComparison.Ordinal));
}
