using System.Xml.Linq;
using CellBridge.Client.Excel;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserLinkTarget(string Sheet, string Address);

internal static partial class BrowserWorkbook
{
    internal static BrowserInternalLink[]? ReadInternalLinks(ExcelPackage workbook, uint sheetId,
        ExcelWorksheet worksheet, CellRange grid, IReadOnlyDictionary<int, double> rows,
        IReadOnlyDictionary<int, double> columns, bool readOnly)
    {
        var root = workbook.LoadedWorksheetRoot(sheetId)!;
        var ranges = !readOnly && TryReadHyperlinkRanges(root, out _, out var parsed) ? parsed : null;
        var links = worksheet.InternalLinks(grid)
            .Where(link => rows.GetValueOrDefault(link.Source.Row, 1) != 0 &&
                columns.GetValueOrDefault(link.Source.Column, 1) != 0 &&
                !worksheet.MergedRanges.Any(range => range.Contains(link.Source) && range.Start != link.Source))
            .Select(link => new BrowserInternalLink(link.Source.ToString(), link.TargetSheet, link.Target.ToString(),
                ranges is not null &&
                rows.GetValueOrDefault(link.Source.Row, InternalLinkDefaultRowHeight(worksheet, root)) != 0 &&
                columns.GetValueOrDefault(link.Source.Column, worksheet.DefaultColumnWidth ?? 1) != 0 &&
                TryGetInternalLinkSource(worksheet, grid, link.Source, ranges, out var existing) && existing is not null))
            .ToArray();
        return links.Length == 0 ? null : links;
    }

    private static MemoryStream EditInternalLink(ExcelPackage workbook, uint sheetId, ExcelWorksheet worksheet,
        BrowserWorkbookEdit edit)
    {
        var address = ParseAddress(edit.Range);
        var removing = edit.Kind == "removeInternalLink";
        worksheet.ValidatePlainEditing(MaxColumns, MaxRestrictedRanges);
        var root = workbook.LoadedWorksheetRoot(sheetId)!;
        if (!IsVisibleInternalLinkCell(worksheet, root, address) ||
            !TryReadHyperlinkRanges(root, out var container, out var ranges) ||
            !TryGetInternalLinkSource(worksheet, Grid, address, ranges, out var existing))
            throw UnsupportedInternalLink(removing);

        // Use the same native location parser and visible-sheet resolution as navigation.
        (CellAddress Source, string? TargetSheet, CellAddress Target) previous = existing is null
            ? default
            : worksheet.InternalLinks(Grid).FirstOrDefault(link => link.Source == address);
        if (existing is not null && previous.TargetSheet is null)
            throw UnsupportedInternalLink(removing);

        if (removing)
        {
            if (existing is null || edit.Link is not null)
                throw UnsupportedInternalLink(removing);
            existing.Remove();
            if (!container!.HasElements)
                container.Remove();
        }
        else
        {
            var (targetSheet, targetAddress) = ReadInternalLinkTarget(workbook, edit.Link);
            if (previous.TargetSheet == targetSheet && previous.Target == targetAddress)
                return workbook.UnchangedForEditor();

            var location = $"'{targetSheet.Replace("'", "''", StringComparison.Ordinal)}'!{targetAddress}";
            if (existing is null)
            {
                if (!worksheet.CanAddPlainHyperlink)
                    throw InputError("This worksheet has too many protected cell ranges to add a hyperlink.");
                container ??= AddHyperlinks(root);
                container.Add(new XElement(S + "hyperlink", new XAttribute("ref", address.ToString()),
                    new XAttribute("location", location)));
            }
            else
                existing.SetAttributeValue("location", location);
        }

        // The edit uses a worksheet location and only replaces the worksheet XML part.
        var parts = new Dictionary<string, XDocument> { [workbook.SheetPath(sheetId)] = root.Document! };
        return workbook.SaveWorksheetPartsForEditor(sheetId, relationships: null!, parts, [], updateMetadata: false);
    }

    private static (string Sheet, CellAddress Address) ReadInternalLinkTarget(ExcelPackage workbook, BrowserLinkTarget? target)
    {
        if (target is not { Sheet: { Length: > 0 and <= 31 } name } ||
            name.IndexOfAny(['[', ']', ':', '\\', '/', '?', '*']) >= 0 || name.Any(char.IsControl) ||
            workbook.VisibleWorksheets(MaxSheets).FirstOrDefault(sheet =>
                string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase)) is not { } sheet)
            throw InputError("Choose a visible destination worksheet for this link.");

        var address = ParseAddress(target.Address);
        var destination = workbook.Sheet(sheet.SheetId);
        if (destination.IsProtected ||
            !IsVisibleInternalLinkCell(destination, workbook.LoadedWorksheetRoot(sheet.SheetId)!, address) ||
            InternalLinkCellRange(destination, Grid, address) is null)
            throw InputError("Choose a visible, unprotected destination cell or merged cell anchor for this link.");
        return (sheet.Name, address);
    }

    private static bool TryGetInternalLinkSource(ExcelWorksheet worksheet, CellRange grid, CellAddress address,
        List<(XElement Link, CellRange Range)> ranges, out XElement? existing)
    {
        existing = null;
        if (InternalLinkCellRange(worksheet, grid, address) is not { } source ||
            !worksheet.IsPlainCellEditable(address, ignoreHyperlink: true) ||
            worksheet.Value(address) is not { Type: not ExcelCellType.Blank, RawValue.Length: > 0 })
            return false;

        // A link anywhere inside a merge can affect the same visible anchor.
        foreach (var (link, range) in ranges)
        {
            if (!ExcelPlainTable.Intersects(range, source))
                continue;
            if (existing is not null ||
                !string.Equals((string?)link.Attribute("ref"), address.ToString(), StringComparison.OrdinalIgnoreCase) ||
                !ExcelPlainTable.HasOnlyAttributes(link, "ref", "location", "display", "tooltip") ||
                link.HasElements || ExcelPlainTable.HasText(link))
                return false;
            existing = link;
        }
        return true;
    }

    private static CellRange? InternalLinkCellRange(ExcelWorksheet worksheet, CellRange grid, CellAddress address)
    {
        if (!grid.Contains(address))
            return null;
        CellRange? source = null;
        foreach (var merge in worksheet.MergedRanges)
        {
            if (!merge.Contains(address))
                continue;
            if (source is not null || merge.Start != address || !grid.Contains(merge.End))
                return null;
            source = merge;
        }
        if (source is { } merged && worksheet.MergedRanges.Any(other => other != merged && ExcelPlainTable.Intersects(other, merged)))
            return null;
        return source ?? new CellRange(address, address);
    }

    private static bool IsVisibleInternalLinkCell(ExcelWorksheet worksheet, XElement root, CellAddress address)
    {
        var row = worksheet.RowDimensions(address.Row).LastOrDefault(row => row.Index == address.Row);
        var column = worksheet.ColumnDimensions().LastOrDefault(column => address.Column >= column.Min && address.Column <= column.Max);
        return !row.Hidden && (row.Height ?? InternalLinkDefaultRowHeight(worksheet, root)) != 0 &&
            !column.Hidden && (column.Width ?? worksheet.DefaultColumnWidth ?? 1) != 0;
    }

    private static double InternalLinkDefaultRowHeight(ExcelWorksheet worksheet, XElement root) =>
        IsTrue(root.Element(S + "sheetFormatPr")?.Attribute("zeroHeight")) ? 0 : worksheet.DefaultRowHeight ?? 1;

    private static InvalidDataException UnsupportedInternalLink(bool removing) => InputError(removing
        ? "Choose one editable cell with a supported worksheet link to remove."
        : "Choose one nonempty, editable cell or merged cell anchor for this worksheet link.");
}
