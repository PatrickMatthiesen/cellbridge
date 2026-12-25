using System.Globalization;
using System.Xml;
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
    private const string UnsupportedAutoFilterVisibility = "Choose an AutoFilter range without hidden or grouped rows or hidden columns.";

    internal static (BrowserReadOnlyRange? Range, bool CanEdit, BrowserAutoFilterCriterion[]? Criteria, bool CanEditCriteria)
        ReadAutoFilter(ExcelPackage workbook, uint sheetId, ExcelWorksheet worksheet, CellRange grid, bool readOnly)
    {
        var root = workbook.LoadedWorksheetRoot(sheetId);
        if (root is null)
            return default;

        var filters = root.Elements(S + "autoFilter").Take(2).ToArray();
        if (filters.Length == 0)
        {
            var canAdd = !readOnly && ExcelPlainTable.IsOff(root.Element(S + "sheetFormatPr")?.Attribute("zeroHeight")) &&
                TryReadAutoFilterScope(workbook, sheetId, out _);
            return (null, canAdd, null, canAdd && worksheet.SupportsAutoFilterRowVisibility);
        }
        if (filters is not [var filter] || !ExcelPlainAutoFilter.TryRange((string?)filter.Attribute("ref"), out var range) ||
            !grid.Contains(range.Start) || !grid.Contains(range.End))
            return default;

        var canEdit = !readOnly && TryReadAutoFilterScope(workbook, sheetId, out _);
        var projected = new BrowserReadOnlyRange(range.Start.Row, range.Start.Column, range.End.Row, range.End.Column);
        if (worksheet.PlainAutoFilter is { } active)
        {
            workbook.Charge(active.Criteria.Sum(criterion => 64L + criterion.Values.Sum(value => 32L + value.Length * 2L)));
            return (projected, false, active.Criteria.Select(criterion =>
                new BrowserAutoFilterCriterion(criterion.Column, criterion.Values, criterion.IncludeBlanks)).ToArray(), canEdit);
        }
        var canEditArrows = canEdit && AutoFilterRangeProblem(worksheet, root, range) is null;
        return (projected, canEditArrows, null, canEditArrows && !worksheet.IntersectsCalculatedRange(range) &&
            worksheet.CanFilterRowVisibility(range));
    }

    private static void EditAutoFilter(ExcelPackage workbook, uint sheetId, WorkbookPart book, WorksheetPart sheet,
        BrowserWorkbookEdit edit)
    {
        if (!ExcelPlainAutoFilter.TryRange(edit.Range, out var range) || !Grid.Contains(range.End) ||
            range.Start.Row == range.End.Row)
            throw InputError($"Choose one rectangular range with a header and at least one data row in {Grid}.");

        var worksheet = PlainWorksheet(workbook, sheetId);
        if (worksheet.PlainEditingReadOnly || workbook.LoadedWorksheetRoot(sheetId) is not { } root ||
            book.Workbook is not { } nativeBook || sheet.Worksheet is not { } nativeSheet ||
            !TryReadAutoFilterScope(workbook, sheetId, out var scope))
            throw InputError(UnsupportedAutoFilter);

        var filter = nativeSheet.GetFirstChild<AutoFilter>();
        var criteriaEdit = edit.Kind is "setAutoFilterCriteria" or "clearAutoFilterCriteria";
        var active = worksheet.PlainAutoFilter;
        if (!criteriaEdit && active is not null)
            throw InputError("Clear the saved filters before changing the AutoFilter range.");
        CellRange? current = null;
        if (root.Element(S + "autoFilter") is { } original)
        {
            if (filter is null || !ExcelPlainAutoFilter.TryRange((string?)original.Attribute("ref"), out var existing) ||
                !Grid.Contains(existing.End))
                throw InputError(UnsupportedAutoFilter);
            if (active is null && AutoFilterRangeProblem(worksheet, root, existing) is { } existingProblem)
                throw InputError(existingProblem);
            current = existing;
        }
        else if (filter is not null)
            throw InputError(UnsupportedAutoFilter);

        if (criteriaEdit)
        {
            if ((current is not null || edit.Kind == "clearAutoFilterCriteria") && current != range)
                throw InputError("Select the exact range of the worksheet AutoFilter to edit its criteria.");
            if (active is null && worksheet.IntersectsCalculatedRange(range))
                throw InputError("Choose an AutoFilter range outside array formulas and data tables.");
            if (active is null && !worksheet.CanFilterRowVisibility(range))
                throw InputError(UnsupportedAutoFilterVisibility);
            if (edit.Kind == "clearAutoFilterCriteria")
            {
                EditAutoFilterCriteria(worksheet, nativeSheet, filter!, range, edit);
                return;
            }
        }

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

        if (active is null && AutoFilterRangeProblem(worksheet, root, range) is { } problem)
            throw InputError(problem);
        if (HasTableName(book, FilterDatabaseName))
            throw InputError("A table uses the worksheet AutoFilter's reserved name.");

        if (filter is null)
        {
            filter = new AutoFilter { Reference = range.ToString() };
            nativeSheet.AddChild(filter);
        }
        else if (!criteriaEdit)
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
        if (criteriaEdit)
            EditAutoFilterCriteria(worksheet, nativeSheet, filter, range, edit);
    }

    private static void EditAutoFilterCriteria(ExcelWorksheet worksheet, Worksheet sheet, AutoFilter filter, CellRange range,
        BrowserWorkbookEdit edit)
    {
        var setting = edit.Kind == "setAutoFilterCriteria";
        var criterion = edit.Filter;
        if (criterion is null && setting ||
            criterion is not null && (criterion.Column < range.Start.Column || criterion.Column > range.End.Column))
            throw InputError("Choose a column inside the worksheet AutoFilter.");
        if (criterion is not null && (criterion.Values is null ||
            (setting ? criterion.Values.Length > ExcelPlainAutoFilter.MaxValuesPerColumn ||
                criterion.Values.Length == 0 && !criterion.IncludeBlanks :
                criterion.Values.Length != 0 || criterion.IncludeBlanks)))
            throw InputError(setting ? "Choose one or more filter values or include blanks." : "Choose the filter to clear.");

        var next = new List<ExcelAutoFilterCriterion>();
        if (criterion is null)
            filter.RemoveAllChildren<FilterColumn>();
        else
        {
            var offset = (uint)(criterion.Column - range.Start.Column);
            var previous = filter.Elements<FilterColumn>().SingleOrDefault(column => column.ColumnId?.Value == offset);
            next.AddRange((worksheet.PlainAutoFilter?.Criteria ?? []).Where(existing => existing.Column != criterion.Column));
            if (setting)
            {
                foreach (var value in criterion.Values)
                {
                    if (value is not { Length: > 0 and <= ExcelPlainAutoFilter.MaxValueCharacters })
                        throw InputError("Use nonempty filter values and the separate blanks option.");
                    try
                    {
                        XmlConvert.VerifyXmlChars(value);
                    }
                    catch (XmlException)
                    {
                        throw InputError("Remove unsupported control characters from the filter values.");
                    }
                }
                var values = criterion.Values.Distinct(StringComparer.Ordinal).ToArray();
                next.Add(new(criterion.Column, values, criterion.IncludeBlanks));
                if (next.Sum(column => column.Values.Sum(value => (long)value.Length)) > ExcelPlainAutoFilter.MaxCriteriaCharacters)
                    throw InputError("Choose fewer values for the worksheet AutoFilter.");
                var filters = new Filters(values.Select(value => new Filter { Val = EncodeString(value) }));
                if (criterion.IncludeBlanks)
                    filters.Blank = true;
                var column = new FilterColumn(filters) { ColumnId = offset };
                var following = previous ?? filter.Elements<FilterColumn>().FirstOrDefault(existing => existing.ColumnId?.Value > offset);
                if (following is null)
                    filter.Append(column);
                else
                    filter.InsertBefore(column, following);
            }
            previous?.Remove();
        }

        var properties = sheet.GetFirstChild<SheetProperties>();
        if (next.Count > 0 && properties is null)
        {
            properties = new SheetProperties();
            sheet.AddChild(properties);
        }
        if (properties is not null)
            properties.FilterMode = next.Count > 0 ? true : null;
        BrowserWorkbookStructure.ApplyAutoFilterRowMask(sheet, range, worksheet.AutoFilterRowMask(new(range, next.ToArray())));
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
        if (!ExcelPlainAutoFilter.TryRange(address, out var range))
            return false;
        var start = AbsoluteRangeAddress(range.Start);
        return string.Equals(address, $"{start}:{AbsoluteRangeAddress(range.End)}", StringComparison.OrdinalIgnoreCase) ||
            range.Start == range.End && string.Equals(address, start, StringComparison.OrdinalIgnoreCase);
    }
}
