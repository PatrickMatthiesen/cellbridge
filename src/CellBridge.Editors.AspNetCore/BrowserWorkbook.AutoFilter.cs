using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbook
{
    private const string FilterDatabaseName = "_xlnm._FilterDatabase";
    private const string UnsupportedAutoFilter = "Open this worksheet in Excel to change its AutoFilter.";
    private static readonly Regex AutoFilterReference = new(
        @"\A\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}(?::\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6})?\z",
        RegexOptions.NonBacktracking);

    internal static (BrowserReadOnlyRange? Range, bool CanEdit) ReadAutoFilter(ExcelPackage workbook, uint sheetId,
        ExcelWorksheet worksheet, CellRange grid, bool readOnly)
    {
        var root = workbook.LoadedWorksheetRoot(sheetId);
        if (root is null)
            return default;

        var filters = root.Elements(S + "autoFilter").Take(2).ToArray();
        if (filters.Length == 0)
            return (null, !readOnly && ExcelPlainTable.IsOff(root.Element(S + "sheetFormatPr")?.Attribute("zeroHeight")) &&
                TryReadAutoFilterScope(workbook, sheetId, out _));
        if (filters is not [var filter] || !TryAutoFilterRange((string?)filter.Attribute("ref"), out var range) ||
            !grid.Contains(range.Start) || !grid.Contains(range.End))
            return default;

        var canEdit = !readOnly && AutoFilterRangeProblem(worksheet, root, range) is null &&
            TryReadAutoFilterScope(workbook, sheetId, out _);
        return (new BrowserReadOnlyRange(range.Start.Row, range.Start.Column, range.End.Row, range.End.Column), canEdit);
    }

    private static void EditAutoFilter(ExcelPackage workbook, uint sheetId, WorkbookPart book, WorksheetPart sheet,
        BrowserWorkbookEdit edit)
    {
        if (!TryAutoFilterRange(edit.Range, out var range) || !Grid.Contains(range.End) ||
            range.Start.Row == range.End.Row)
            throw InputError($"Choose one rectangular range with a header and at least one data row in {Grid}.");

        var worksheet = PlainWorksheet(workbook, sheetId);
        if (worksheet.PlainEditingReadOnly || workbook.LoadedWorksheetRoot(sheetId) is not { } root ||
            book.Workbook is not { } nativeBook || sheet.Worksheet is not { } nativeSheet ||
            !TryReadAutoFilterScope(workbook, sheetId, out var scope))
            throw InputError(UnsupportedAutoFilter);

        var filter = nativeSheet.GetFirstChild<AutoFilter>();
        CellRange? current = null;
        if (root.Element(S + "autoFilter") is { } original)
        {
            if (filter is null || !TryAutoFilterRange((string?)original.Attribute("ref"), out var existing) ||
                !Grid.Contains(existing.End))
                throw InputError(UnsupportedAutoFilter);
            if (AutoFilterRangeProblem(worksheet, root, existing) is { } existingProblem)
                throw InputError(existingProblem);
            current = existing;
        }
        else if (filter is not null)
            throw InputError(UnsupportedAutoFilter);

        var names = nativeBook.DefinedNames;
        var database = names?.Elements<DefinedName>().SingleOrDefault(name =>
            NamesMatch(name.Name?.Value, FilterDatabaseName) && name.LocalSheetId?.Value == (uint)scope.Index);
        if (edit.Kind == "removeAutoFilter")
        {
            if (current != range)
                throw InputError("Select the exact range of the worksheet AutoFilter to remove.");
            filter!.Remove();
            if (database is not null)
            {
                database.Remove();
                if (!names!.HasChildren)
                    names.Remove();
            }
            return;
        }

        if (AutoFilterRangeProblem(worksheet, root, range) is { } problem)
            throw InputError(problem);
        if (HasTableName(book, FilterDatabaseName))
            throw InputError("A table uses the worksheet AutoFilter's reserved name.");

        if (filter is null)
            nativeSheet.AddChild(new AutoFilter { Reference = range.ToString() });
        else
            filter.Reference = range.ToString();

        if (names is null)
        {
            names = new DefinedNames();
            nativeBook.AddChild(names);
        }
        if (database is null)
        {
            database = new DefinedName { LocalSheetId = (uint)scope.Index };
            names.Append(database);
        }
        database.Name = FilterDatabaseName;
        database.Hidden = true;
        database.Text = $"{scope.QuotedSheet}!{AbsoluteRangeAddress(range.Start)}:{AbsoluteRangeAddress(range.End)}";
    }

    private static string? AutoFilterRangeProblem(ExcelWorksheet worksheet, XElement root, CellRange range)
    {
        if (range.Start.Row == range.End.Row)
            return UnsupportedAutoFilter;
        if (worksheet.MergedRanges.Any(merge => ExcelPlainTable.Intersects(range, merge)) ||
            worksheet.PlainTables.Any(table => ExcelPlainTable.Intersects(range, table)))
            return "Choose an AutoFilter range outside existing tables and merged cells.";
        if (!ExcelPlainTable.IsOff(root.Element(S + "sheetFormatPr")?.Attribute("zeroHeight")) ||
            worksheet.RowDimensions(range.End.Row).Any(row => row.Index >= range.Start.Row && (row.Hidden || row.Height == 0)) ||
            worksheet.ColumnDimensions().Any(column => column.Min <= range.End.Column && column.Max >= range.Start.Column &&
                (column.Hidden || column.Width == 0)))
            return "Choose an AutoFilter range without hidden rows or columns.";
        return null;
    }

    private static bool TryAutoFilterRange(string? text, out CellRange range)
    {
        range = default;
        return text is { Length: >= 2 and <= 27 } && AutoFilterReference.IsMatch(text) &&
            ExcelPlainTable.TryRange(text, out range);
    }

    private static bool TryReadAutoFilterScope(ExcelPackage workbook, uint sheetId, out (int Index, string QuotedSheet) scope)
    {
        scope = default;
        var root = workbook.WorkbookRoot;
        if (workbook.WorkbookPartLength > BrowserFormula.WorkbookCalculator.MaxMetadataCharacters ||
            root.Elements(S + "sheets").Take(2).ToArray() is not [var sheetList] ||
            root.Elements(S + "definedNames").Skip(1).Any())
            return false;

        var sheets = sheetList.Elements().ToArray();
        if (sheets.Any(sheet => sheet.Name != S + "sheet"))
            return false;
        var index = Array.FindIndex(sheets, sheet => (uint?)sheet.Attribute("sheetId") == sheetId);
        if (index < 0 || (string?)sheets[index].Attribute("name") is not { } sheetName)
            return false;
        var quotedSheet = $"'{sheetName.Replace("'", "''", StringComparison.Ordinal)}'";

        if (root.Element(S + "definedNames") is { } names)
        {
            if (!ExcelPlainTable.HasOnlyAttributes(names) || ExcelPlainTable.HasText(names))
                return false;
            var found = false;
            foreach (var name in names.Elements())
            {
                if (name.Name != S + "definedName")
                    return false;
                if (!NamesMatch((string?)name.Attribute("name"), FilterDatabaseName))
                    continue;
                if (!int.TryParse((string?)name.Attribute("localSheetId"), NumberStyles.None, CultureInfo.InvariantCulture,
                        out var local) || local >= sheets.Length)
                    return false;
                if (local != index)
                    continue;
                if (found || name.HasElements || !ExcelPlainTable.HasOnlyAttributes(name, "name", "localSheetId", "hidden") ||
                    !IsTrue(name.Attribute("hidden")) || !IsLocalFilterDatabaseReference(name.Value, sheetName, quotedSheet))
                    return false;
                found = true;
            }
        }
        scope = (index, quotedSheet);
        return true;
    }

    private static bool IsLocalFilterDatabaseReference(string reference, string sheetName, string quotedSheet)
    {
        var separator = reference.LastIndexOf('!');
        if (separator <= 0 ||
            !reference.AsSpan(0, separator).Equals(quotedSheet, StringComparison.OrdinalIgnoreCase) &&
            !(sheetName.All(character => char.IsLetterOrDigit(character) || character is '_' or '.') &&
                reference.AsSpan(0, separator).Equals(sheetName, StringComparison.OrdinalIgnoreCase)))
            return false;
        var address = reference[(separator + 1)..];
        if (!TryAutoFilterRange(address, out var range))
            return false;
        var start = AbsoluteRangeAddress(range.Start);
        return string.Equals(address, $"{start}:{AbsoluteRangeAddress(range.End)}", StringComparison.OrdinalIgnoreCase) ||
            range.Start == range.End && string.Equals(address, start, StringComparison.OrdinalIgnoreCase);
    }
}
