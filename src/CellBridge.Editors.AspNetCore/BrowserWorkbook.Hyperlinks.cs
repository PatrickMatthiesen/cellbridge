using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbook
{
    private const int MaxHyperlinkUrlLength = 4096;
    private static readonly XNamespace PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string HyperlinkRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
    private static readonly XName HyperlinkId = OfficeRelationships + "id";

    private static IReadOnlyDictionary<string, string>? ReadExternalLinks(ExcelPackage workbook, uint sheetId,
        ExcelWorksheet worksheet, BrowserFormula.WorkbookCalculator calculator)
    {
        var root = workbook.LoadedWorksheetRoot(sheetId)!;
        if (!TryReadHyperlinkRanges(root, out _, out var ranges) || ranges.Count == 0 ||
            ReadHyperlinkRelationships(workbook, workbook.WorksheetRelationshipDocument(sheetId)?.Root) is not { } relationships)
            return null;

        var links = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var (link, range) in ranges)
        {
            var address = range.Start;
            if (address != range.End || !Grid.Contains(address) ||
                ReadExternalTarget(link, address, relationships) is not { } target ||
                ranges.Any(other => other.Link != link && other.Range.Contains(address)) ||
                !CanHaveExternalLink(worksheet, calculator, sheetId, address, attached: true))
                continue;

            workbook.Charge(128);
            links.Add(address.ToString(), target);
        }
        return links.Count == 0 ? null : links;
    }

    private static MemoryStream EditExternalLink(ExcelPackage workbook, uint sheetId, ExcelWorksheet worksheet,
        BrowserWorkbookEdit edit)
    {
        var address = ParseAddress(edit.Range);
        var removing = edit.Kind == "removeHyperlink";
        if (!removing && !IsSafeExternalTarget(edit.Name))
            throw InputError($"Enter an absolute HTTP or HTTPS address up to {MaxHyperlinkUrlLength} characters.");

        worksheet.ValidatePlainEditing(MaxColumns, MaxRestrictedRanges);
        var root = workbook.LoadedWorksheetRoot(sheetId)!;
        if (worksheet.PlainEditingReadOnly || !TryReadHyperlinkRanges(root, out var container, out var ranges))
            throw InputError("Open this worksheet in Excel to change its hyperlinks.");

        var touching = ranges.Where(item => item.Range.Contains(address)).Take(2).ToArray();
        if (touching.Length > 1 || removing && touching.Length == 0)
            throw UnsupportedHyperlink(removing);
        var existing = touching.Length == 1 ? touching[0].Link : null;
        var relationshipDocument = workbook.WorksheetRelationshipDocument(sheetId) ??
            new XDocument(new XElement(PackageRelationships + "Relationships"));
        var relationshipRoot = relationshipDocument.Root!;
        var relationships = ReadHyperlinkRelationships(workbook, relationshipRoot);
        var calculator = new BrowserFormula.WorkbookCalculator(workbook, new());
        if (relationships is null || existing is not null && ReadExternalTarget(existing, address, relationships) is null ||
            !CanHaveExternalLink(worksheet, calculator, sheetId, address, attached: existing is not null))
            throw UnsupportedHyperlink(removing);

        var previousId = (string?)existing?.Attribute(HyperlinkId);
        if (removing)
        {
            existing!.Remove();
            if (!container!.HasElements)
                container.Remove();
        }
        else
        {
            if (previousId is not null && (string?)relationships[previousId].Attribute("Target") == edit.Name)
                return workbook.UnchangedForEditor();
            if (existing is null && !worksheet.CanAddPlainHyperlink)
                throw InputError("This worksheet has too many protected cell ranges to add a hyperlink.");

            var id = NewHyperlinkId(root, relationships.Keys);
            relationshipRoot.Add(new XElement(PackageRelationships + "Relationship", new XAttribute("Id", id),
                new XAttribute("Type", HyperlinkRelationshipType), new XAttribute("Target", edit.Name!),
                new XAttribute("TargetMode", "External")));
            if (existing is null)
            {
                container ??= AddHyperlinks(root);
                existing = new XElement(S + "hyperlink", new XAttribute("ref", address.ToString()));
                container.Add(existing);
            }
            existing.SetAttributeValue(HyperlinkId, id);
        }

        // A relationship can also serve another cell or other worksheet markup.
        if (previousId is not null && !root.DescendantsAndSelf().Attributes().Any(attribute =>
                !attribute.IsNamespaceDeclaration && attribute.Value.Trim() == previousId))
            relationships[previousId].Remove();

        return workbook.SaveWorksheetWithRelationshipsForEditor(sheetId, relationshipDocument);
    }

    private static bool CanHaveExternalLink(ExcelWorksheet worksheet, BrowserFormula.WorkbookCalculator calculator,
        uint sheetId, CellAddress address, bool attached)
    {
        if (worksheet.MergedRanges.Any(range => range.Contains(address)))
            return false;
        var cell = worksheet.Value(address);
        if (cell.Type == ExcelCellType.Blank || string.IsNullOrEmpty(cell.RawValue) ||
            cell.Type == ExcelCellType.Number && !ExcelPlainValidation.TryExcelNumber(cell.RawValue, out _, stored: true))
            return false;
        var allowOrdinaryFormula = cell.Type == ExcelCellType.Formula && worksheet.IsOrdinaryFormula(address) &&
            calculator.CanAuthor(sheetId, address, cell.RawValue);
        return worksheet.IsPlainCellEditable(address, allowOrdinaryFormula, ignoreHyperlink: attached);
    }

    private static bool TryReadHyperlinkRanges(XElement root, out XElement? container,
        out List<(XElement Link, CellRange Range)> ranges)
    {
        ranges = [];
        container = root.Element(S + "hyperlinks");
        if (container is null)
            return true;
        if (root.Elements(S + "hyperlinks").Skip(1).Any() ||
            !ExcelPlainTable.HasOnlyAttributes(container) || ExcelPlainTable.HasText(container))
            return false;

        foreach (var link in container.Elements())
        {
            if (link.Name != S + "hyperlink" || (string?)link.Attribute("ref") is not { Length: > 0 and <= 25 } reference ||
                ParseRange(reference) is not { } range)
                return false;
            ranges.Add((link, range));
        }
        return true;
    }

    private static Dictionary<string, XElement>? ReadHyperlinkRelationships(ExcelPackage workbook, XElement? root)
    {
        if (root?.Name != PackageRelationships + "Relationships")
            return null;
        var relationships = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var relation in root.Elements())
        {
            if (relation.Name != PackageRelationships + "Relationship" ||
                (string?)relation.Attribute("Id") is not { Length: > 0 } id || !relationships.TryAdd(id, relation))
                return null;
            workbook.Charge(64);
        }
        return relationships;
    }

    private static string? ReadExternalTarget(XElement link, CellAddress address, Dictionary<string, XElement> relationships)
    {
        if (!string.Equals((string?)link.Attribute("ref"), address.ToString(), StringComparison.OrdinalIgnoreCase) ||
            !ExcelPlainTable.HasOnlyAttributes(link, "ref", HyperlinkId) || link.HasElements || ExcelPlainTable.HasText(link) ||
            (string?)link.Attribute(HyperlinkId) is not { Length: > 0 } id ||
            !relationships.TryGetValue(id, out var relationship) ||
            (string?)relationship.Attribute("Type") != HyperlinkRelationshipType ||
            (string?)relationship.Attribute("TargetMode") != "External")
            return null;
        var target = (string?)relationship.Attribute("Target");
        return IsSafeExternalTarget(target) ? target : null;
    }

    private static bool IsSafeExternalTarget(string? url)
    {
        if (url is not { Length: > 0 and <= MaxHyperlinkUrlLength } ||
            !(url.StartsWith("https://", StringComparison.OrdinalIgnoreCase) || url.StartsWith("http://", StringComparison.OrdinalIgnoreCase)) ||
            url.Contains('\\') || url.Any(character => char.IsWhiteSpace(character) || char.IsControl(character)) ||
            !Uri.TryCreate(url, UriKind.Absolute, out var uri) || uri.Host.Length == 0 || uri.UserInfo.Length != 0 ||
            !uri.IsWellFormedOriginalString())
            return false;

        var authority = url.AsSpan(url.IndexOf(':') + 3);
        var end = authority.IndexOfAny('/', '?', '#');
        if (end >= 0)
            authority = authority[..end];
        if (authority.IsEmpty || authority.Contains('@'))
            return false;
        try
        {
            XmlConvert.VerifyXmlChars(url);
            return true;
        }
        catch (XmlException)
        {
            return false;
        }
    }

    private static string NewHyperlinkId(XElement worksheet, IEnumerable<string> relationshipIds)
    {
        const string prefix = "rIdBrowserHyperlink";
        var reserved = relationshipIds.ToHashSet(StringComparer.Ordinal);
        // Preserve unresolved references when assigning a new relationship ID.
        foreach (var attribute in worksheet.DescendantsAndSelf().Attributes())
            if (!attribute.IsNamespaceDeclaration && attribute.Value.AsSpan().Trim().StartsWith(prefix, StringComparison.Ordinal))
                reserved.Add(attribute.Value.Trim());

        for (var index = 1; ; index++)
        {
            var id = prefix + index.ToString(CultureInfo.InvariantCulture);
            if (!reserved.Contains(id))
                return id;
        }
    }

    private static XElement AddHyperlinks(XElement worksheet)
    {
        var container = new XElement(S + "hyperlinks");
        var previous = worksheet.Elements().Last(element => element.Name.LocalName is
            "sheetPr" or "dimension" or "sheetViews" or "sheetFormatPr" or "cols" or "sheetData" or "sheetCalcPr" or
            "sheetProtection" or "protectedRanges" or "scenarios" or "autoFilter" or "sortState" or "dataConsolidate" or
            "customSheetViews" or "mergeCells" or "phoneticPr" or "conditionalFormatting" or "dataValidations");
        previous.AddAfterSelf(container);
        return container;
    }

    private static InvalidDataException UnsupportedHyperlink(bool removing) => InputError(removing
        ? "Choose one editable cell with a supported web hyperlink to remove."
        : "Choose one nonempty, editable cell to add or change a web hyperlink.");
}
