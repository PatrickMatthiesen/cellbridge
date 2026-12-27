using System.Xml.Linq;
using CellBridge.Client.Excel;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserWorkbookDimension(string Sheet, bool Row, int Index, double? Size);

internal static partial class BrowserWorkbook
{
    internal static MemoryStream Apply(Stream input, BrowserChange[]? changes, BrowserWorkbookDimension[] dimensions,
        BrowserFormula.CalculationCache? cache = null) =>
        WithWorkbook(input, (workbook, packageKey, reuse) =>
        {
            if (workbook.MacroEnabled)
                throw InputError("Macro-enabled workbooks support cell edits only.");
            if (workbook.BlocksPlainEdits())
                throw InputError("Open this protected, signed, or legacy shared workbook in Excel to edit it.");

            var changed = false;
            var calculator = new BrowserFormula.WorkbookCalculator(workbook, new());
            List<BrowserFormula.FormulaCell> edits = [];
            if (changes is { Length: > 0 })
            {
                changed = ApplyChanges(workbook, calculator, changes, persist: true, out var valuesChanged, edits);
                StartCalculation(cache, calculator, packageKey, edits, reuse,
                    previewMatches: changes.All(static change => change.Format is null));
                if (valuesChanged)
                    BrowserWorkbookCharts.RefreshCaches(workbook, calculator);
            }
            else
                StartCalculation(cache, calculator, packageKey, edits: null, reuse);

            var sheets = workbook.VisibleWorksheets(MaxSheets).ToDictionary(sheet => sheet.Name, StringComparer.Ordinal);
            foreach (var group in dimensions.GroupBy(dimension => dimension.Sheet, StringComparer.Ordinal))
            {
                if (!sheets.TryGetValue(group.Key, out var sheet))
                    throw InputError("Choose a visible worksheet before changing row heights or column widths.");
                if (workbook.Sheet(sheet.SheetId).IsProtected)
                    throw InputError("Open this protected worksheet in Excel to edit it.");

                var target = workbook.LoadedWorksheetRoot(sheet.SheetId)!;
                var rows = group.Where(edit => edit.Row).OrderBy(edit => edit.Index);
                var columns = group.Where(edit => !edit.Row).OrderBy(edit => edit.Index);
                if (!BrowserWorkbookStructure.ApplyDimensions(target, rows, columns))
                    continue;
                workbook.MarkSheetChanged(sheet.SheetId);
                changed = true;
            }
            return changed ? SaveCalculation(cache, workbook, calculator, out _) : workbook.UnchangedForEditor();
        }, trackCalculation: cache is not null);
}

internal static partial class BrowserWorkbookStructure
{
    internal static bool ApplyDimensions(XElement sheet, IEnumerable<BrowserWorkbookDimension> rows,
        IEnumerable<BrowserWorkbookDimension> columns)
    {
        var changed = ApplyRowHeights(sheet, rows);
        return ApplyColumnWidths(sheet, columns) || changed;
    }

    private static bool ApplyRowHeights(XElement sheet, IEnumerable<BrowserWorkbookDimension> edits)
    {
        var data = sheet.Element(S + "sheetData")!;
        var defaults = sheet.Element(S + "sheetFormatPr");
        var defaultHeight = (double?)defaults?.Attribute("defaultRowHeight");
        var defaultHidden = IsTrue(defaults?.Attribute("zeroHeight"));
        using var rows = data.Elements(S + "row").GetEnumerator();
        var hasRow = rows.MoveNext();
        var index = hasRow ? (int?)rows.Current.Attribute("r") ?? 1 : 0;
        var changed = false;
        foreach (var edit in edits)
        {
            while (hasRow && index < edit.Index)
            {
                hasRow = rows.MoveNext();
                if (hasRow)
                    index = (int?)rows.Current.Attribute("r") ?? index + 1;
            }

            var row = hasRow && index == edit.Index ? rows.Current : null;
            var height = (double?)row?.Attribute("ht");
            if (IsTrue(row?.Attribute("hidden")) || height == 0 ||
                (height is null || edit.Size is null) &&
                (defaultHeight == 0 || defaultHidden && row?.Attribute("hidden") is null))
                throw BrowserWorkbook.InputError("Unhide the row before changing its height.");

            if (row is null)
            {
                if (edit.Size is null)
                    continue;
                row = new XElement(S + "row", new XAttribute("r", edit.Index));
                if (hasRow)
                    rows.Current.AddBeforeSelf(row);
                else
                    data.Add(row);
            }
            changed |= SetSize(row, "ht", "customHeight", edit.Size);
        }
        return changed;
    }

    private static bool ApplyColumnWidths(XElement sheet, IEnumerable<BrowserWorkbookDimension> edits)
    {
        using var widths = edits.GetEnumerator();
        var hasEdit = widths.MoveNext();
        if (!hasEdit)
            return false;

        var containers = sheet.Elements(S + "cols").Take(2).ToArray();
        if (containers.Length > 1)
            throw Unsupported("multiple column formatting sections");
        var container = containers.SingleOrDefault();
        var defaultHidden = (double?)sheet.Element(S + "sheetFormatPr")?.Attribute("defaultColWidth") == 0;
        var changed = false;
        var previous = 0;
        foreach (var column in container?.Elements(S + "col").ToArray() ?? [])
        {
            var min = (int?)column.Attribute("min") ?? 0;
            var max = (int?)column.Attribute("max") ?? 0;
            if (min <= previous || max < min || max > CellAddress.LastColumn)
                throw Unsupported("overlapping or invalid column formats");
            previous = max;
            ApplyUnspecifiedColumns(min, column);
            if (!hasEdit || widths.Current.Index > max)
                continue;

            List<XElement> segments = [];
            var start = min;
            while (hasEdit && widths.Current.Index <= max)
            {
                var edit = widths.Current;
                hasEdit = widths.MoveNext();
                var width = (double?)column.Attribute("width");
                if (IsTrue(column.Attribute("hidden")) || width == 0 || defaultHidden && (width is null || edit.Size is null))
                    throw BrowserWorkbook.InputError("Unhide the column before changing its width.");

                var sized = ColumnSegment(column, edit.Index, edit.Index);
                var sizeChanged = SetSize(sized, "width", "customWidth", edit.Size);
                if (!sizeChanged && sized.Attribute("bestFit") is null)
                    continue;
                sized.Attribute("bestFit")?.Remove();
                if (start < edit.Index)
                    segments.Add(ColumnSegment(column, start, edit.Index - 1));
                if (sized.Nodes().Any() || sized.Attributes().Any(attribute => attribute.Name != "min" && attribute.Name != "max"))
                    segments.Add(sized);
                start = edit.Index + 1;
            }
            if (start == min)
                continue;
            if (start <= max)
                segments.Add(ColumnSegment(column, start, max));
            column.ReplaceWith(segments);
            changed = true;
        }
        ApplyUnspecifiedColumns(int.MaxValue, null);
        if (changed && container is not null && !container.HasAttributes && !container.Nodes().Any())
            container.Remove();
        return changed;

        void ApplyUnspecifiedColumns(int beforeIndex, XElement? before)
        {
            while (hasEdit && widths.Current.Index < beforeIndex)
            {
                var edit = widths.Current;
                hasEdit = widths.MoveNext();
                if (defaultHidden)
                    throw BrowserWorkbook.InputError("Unhide the column before changing its width.");
                if (edit.Size is null)
                    continue;
                if (container is null)
                {
                    container = new XElement(S + "cols");
                    sheet.Element(S + "sheetData")!.AddBeforeSelf(container);
                }
                var column = new XElement(S + "col", new XAttribute("min", edit.Index), new XAttribute("max", edit.Index));
                SetSize(column, "width", "customWidth", edit.Size);
                if (before is null)
                    container.Add(column);
                else
                    before.AddBeforeSelf(column);
                changed = true;
            }
        }
    }

    private static XElement ColumnSegment(XElement source, int min, int max)
    {
        var segment = new XElement(source);
        segment.SetAttributeValue("min", min);
        segment.SetAttributeValue("max", max);
        return segment;
    }

    private static bool SetSize(XElement element, string sizeName, string customName, double? size)
    {
        var custom = element.Attribute(customName);
        if ((double?)element.Attribute(sizeName) == size && (size is null ? custom is null : IsTrue(custom)))
            return false;
        element.SetAttributeValue(sizeName, size);
        element.SetAttributeValue(customName, size is null ? null : "1");
        return true;
    }
}
