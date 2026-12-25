using System.Globalization;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Editors.AspNetCore;

internal static class BrowserWorkbookViews
{
    internal static (int Rows, int Columns) ReadFrozenPanes(XElement? sheet, CellRange grid)
    {
        if (sheet?.Elements(S + "sheetViews").Take(2).ToArray() is not [var views] ||
            views.Elements(S + "sheetView").Take(2).ToArray() is not [var view] ||
            !SupportsFrozenPanes((string?)view.Attribute("view"), (string?)view.Attribute("rightToLeft")) ||
            view.Elements().Any(child => child.Name != S + "pane" && child.Name != S + "selection") ||
            view.Elements(S + "pane").Take(2).ToArray() is not [var pane] ||
            FrozenCounts((string?)pane.Attribute("state"), (string?)pane.Attribute("xSplit"),
                (string?)pane.Attribute("ySplit"), (string?)pane.Attribute("topLeftCell")) is not { } counts ||
            counts.Rows >= grid.End.Row || counts.Columns >= grid.End.Column)
            return default;

        return counts;
    }

    internal static void Apply(WorkbookPart book, WorksheetPart sheet, BrowserWorkbookEdit edit)
    {
        var freeze = edit.Kind == "freezePanes";
        if (!TryCell(edit.Range, out var cell) || !BrowserWorkbook.Grid.Contains(cell) ||
            !freeze && cell != BrowserWorkbook.Grid.Start)
            throw new InvalidDataException(freeze ? "Choose one cell inside the browser grid to freeze panes."
                : "Use A1 to change worksheet gridlines.");

        var workbook = book.Workbook ?? throw new InvalidDataException("The selected workbook is missing.");
        var worksheet = sheet.Worksheet ?? throw new InvalidDataException("The selected worksheet is missing.");
        var windows = workbook.Elements<BookViews>().Take(2).ToArray();
        var sheetViews = worksheet.Elements<SheetViews>().Take(2).ToArray();
        if (windows.Length > 1 || windows is [var window] && window.ChildElements is not [WorkbookView] ||
            sheetViews.Length > 1 || workbook.GetFirstChild<CustomWorkbookViews>() is not null ||
            worksheet.GetFirstChild<CustomSheetViews>() is not null)
            throw UnsupportedViews();

        SheetView? view = null;
        if (sheetViews is [var views])
        {
            if (views.Elements<SheetView>().Take(2).ToArray() is not [var existing] ||
                views.ChildElements.Any(child => child is not (SheetView or ExtensionList)) ||
                !uint.TryParse(existing.WorkbookViewId?.InnerText, NumberStyles.Integer, CultureInfo.InvariantCulture, out var id) ||
                id != 0)
                throw UnsupportedViews();
            if (!IsOff(existing.WindowProtection?.InnerText))
                throw new InvalidDataException("Open this protected worksheet view in Excel to edit it.");
            view = existing;
        }

        view ??= new SheetView { WorkbookViewId = 0U };
        if (freeze)
        {
            if (!SetFrozenPanes(view, cell))
                return;
        }
        else
            view.ShowGridLines = edit.Kind == "showGridlines";

        if (sheetViews.Length == 0)
            worksheet.AddChild(new SheetViews(view));
        if (windows.Length == 0)
            workbook.AddChild(new BookViews(new WorkbookView()));
    }

    private static bool SetFrozenPanes(SheetView view, CellAddress cell)
    {
        var previous = view.Pane;
        if (!SupportsFrozenPanes(view.View?.InnerText, view.RightToLeft?.InnerText) ||
            view.ChildElements.Any(child => child is not (Pane or Selection) || HasExtraMetadata(child)) ||
            view.Elements<Pane>().Skip(1).Any() ||
            previous is not null && FrozenCounts(previous.State?.InnerText, previous.HorizontalSplit?.InnerText,
                previous.VerticalSplit?.InnerText, previous.TopLeftCell?.InnerText) is null)
            throw new InvalidDataException("Open this worksheet in Excel to change its split or unsupported panes.");

        if (cell == BrowserWorkbook.Grid.Start)
        {
            if (previous is null)
                return false;
            var activePane = previous.ActivePane?.InnerText ?? "topLeft";
            var selection = view.Elements<Selection>().FirstOrDefault(item =>
                (item.Pane?.InnerText ?? "topLeft") == activePane);
            view.RemoveAllChildren<Pane>();
            view.RemoveAllChildren<Selection>();
            if (selection is not null)
            {
                selection.Pane = null;
                view.Append(selection);
            }
            return true;
        }

        var active = cell.Row == 1 ? PaneValues.TopRight : cell.Column == 1 ? PaneValues.BottomLeft : PaneValues.BottomRight;
        view.RemoveAllChildren<Pane>();
        view.RemoveAllChildren<Selection>();
        view.TopLeftCell = null;
        view.Append(new Pane
        {
            HorizontalSplit = cell.Column == 1 ? null : cell.Column - 1,
            VerticalSplit = cell.Row == 1 ? null : cell.Row - 1,
            State = PaneStateValues.Frozen,
            TopLeftCell = cell.ToString(),
            ActivePane = active,
        });
        if (active == PaneValues.BottomRight)
            view.Append(SelectCell(PaneValues.TopRight, new(1, cell.Column)),
                SelectCell(PaneValues.BottomLeft, new(cell.Row, 1)));
        view.Append(SelectCell(active, cell));
        return true;
    }

    private static Selection SelectCell(PaneValues pane, CellAddress cell)
    {
        var address = cell.ToString();
        return new Selection
        {
            Pane = pane,
            ActiveCell = address,
            SequenceOfReferences = new ListValue<StringValue> { InnerText = address },
        };
    }

    private static (int Rows, int Columns)? FrozenCounts(string? state, string? horizontal, string? vertical, string? origin)
    {
        if (state is not ("frozen" or "frozenSplit") ||
            !TryCount(horizontal, CellAddress.LastColumn, out var columns) ||
            !TryCount(vertical, CellAddress.LastRow, out var rows) ||
            rows == 0 && columns == 0 || origin is not null &&
                (!TryCell(origin, out var cell) || cell.Row <= rows || cell.Column <= columns))
            return null;

        return (rows, columns);
    }

    private static bool TryCount(string? text, int limit, out int count)
    {
        count = 0;
        if (text is null)
            return true;
        if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ||
            value < 0 || value >= limit || value != Math.Truncate(value))
            return false;
        count = (int)value;
        return true;
    }

    private static bool TryCell(string? text, out CellAddress cell)
    {
        cell = default;
        if (text?.Contains(':') != false || !ExcelPlainTable.TryRange(text, out var range))
            return false;
        cell = range.Start;
        return true;
    }

    private static bool SupportsFrozenPanes(string? mode, string? rightToLeft) =>
        (mode is null or "normal") && IsOff(rightToLeft);

    private static bool IsOff(string? value) => value is null or "0" or "false";

    private static bool HasExtraMetadata(OpenXmlElement element) =>
        element.ExtendedAttributes.Any() || element.MCAttributes is not null;

    private static InvalidDataException UnsupportedViews() =>
        new("Open this workbook in Excel to edit multiple or unsupported worksheet views.");
}
