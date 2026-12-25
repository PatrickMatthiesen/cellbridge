using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserChartSource(string Sheet, string Range);
internal sealed record BrowserChartSeriesEdit(int? Index, string? Color = null, BrowserChartSource? Source = null);
internal sealed record BrowserChartEdit(string Id, string? Title = null, bool? Legend = null,
    BrowserChartSource? CategorySource = null, BrowserChartSeriesEdit?[]? Series = null);

internal static partial class BrowserWorkbookVisuals
{
    private static void UpdateChart(ExcelPackage workbook, WorkbookPart book, WorksheetPart sheet, S.Worksheet worksheet,
        BrowserChartEdit? edit)
    {
        if (edit?.Id is not { Length: > 0 })
            throw BrowserWorkbook.InputError("Select the chart to edit.");
        var (_, _, target, body) = FindChart(sheet, worksheet, edit.Id, null);
        var chart = body.Parent!.Parent!;
        var series = body.Elements(C + "ser").ToArray();
        var updates = edit.Series ?? [];
        if (updates.Length > series.Length)
            throw BrowserWorkbook.InputError("Choose each chart series only once.");

        var indices = new HashSet<int>();
        foreach (var update in updates)
        {
            if (update?.Index is not { } index || index < 0 || index >= series.Length || !indices.Add(index))
                throw BrowserWorkbook.InputError("Choose each chart series only once.");
            if (update.Color is { } color)
                UpdateChartColor(series[index], color, body.Name == C + "lineChart");
        }

        if (edit.CategorySource is not null || updates.Any(update => update?.Source is not null))
            UpdateChartSources(workbook, book, series, edit.CategorySource, updates);
        if (edit.Title is { } title)
            UpdateChartTitle(chart, title);
        if (edit.Legend is { } show)
        {
            var legend = chart.Element(C + "legend");
            if (show && legend is null)
                chart.Element(C + "plotArea")!.AddAfterSelf(ChartLegend());
            else if (!show)
                legend?.Remove();
        }
        SavePart(target.Part, chart.Parent!);
    }

    private static void UpdateChartTitle(XElement chart, string title)
    {
        var existing = chart.Element(C + "title");
        var automatic = chart.Element(C + "autoTitleDeleted");
        if (title.Length == 0)
        {
            existing?.Remove();
            if (automatic is null)
                chart.AddFirst(Valued("autoTitleDeleted", 1));
            else
                automatic.SetAttributeValue("val", 1);
            return;
        }

        title = ReadTitle(title);
        if (existing is null)
            chart.AddFirst(new XElement(C + "title", ChartTitleText(title), Valued("overlay", 0)));
        else
        {
            var text = existing.Element(C + "tx")!;
            if (text.Element(C + "rich") is { } rich)
            {
                var paragraph = rich.Elements(A + "p").Take(2).ToArray();
                if (paragraph is not [var line] || line.Elements().Any(node =>
                    node.Name != A + "r" && node.Name != A + "pPr" && node.Name != A + "endParaRPr"))
                    throw BrowserWorkbook.InputError("Open this formatted chart title in Excel to change its text.");
                var runs = line.Elements(A + "r").ToArray();
                if (runs is [])
                {
                    var end = line.Element(A + "endParaRPr");
                    var run = new XElement(A + "r", new XElement(A + "t", title));
                    if (end is null)
                        line.Add(run);
                    else
                        end.AddBeforeSelf(run);
                }
                else
                {
                    if (runs.Any(run => run.Elements(A + "t").Take(2).ToArray() is not [{ HasElements: false }]))
                        throw BrowserWorkbook.InputError("Open this formatted chart title in Excel to change its text.");
                    runs[0].Element(A + "t")!.Value = title;
                    foreach (var run in runs.Skip(1))
                        run.Element(A + "t")!.Value = "";
                }
            }
            else if (text.Element(C + "strLit")?.Elements(C + "pt").Take(2).ToArray() is
                [var point] && point.Element(C + "v") is { HasElements: false } value)
                value.Value = title;
            else
                throw BrowserWorkbook.InputError("Open this formatted chart title in Excel to change its text.");
        }
        automatic?.SetAttributeValue("val", 0);
    }

    private static void UpdateChartColor(XElement series, string color, bool line)
    {
        if (color.Length != 7 || color[0] != '#' || !color[1..].All(Uri.IsHexDigit))
            throw BrowserWorkbook.InputError("Enter a chart series color in #RRGGBB form.");
        if (series.Elements(C + "spPr").Skip(1).Any())
            throw BrowserWorkbook.InputError("Open this chart in Excel to change its series formatting.");
        var shape = series.Element(C + "spPr");
        if (shape is null)
        {
            shape = new XElement(C + "spPr");
            (series.Element(C + "tx") ?? series.Element(C + "order")!).AddAfterSelf(shape);
        }

        var owner = shape;
        if (line)
        {
            if (shape.Elements(A + "ln").Skip(1).Any())
                throw BrowserWorkbook.InputError("Open this chart in Excel to change its series formatting.");
            owner = shape.Element(A + "ln") ?? new XElement(A + "ln");
            if (owner.Parent is null)
            {
                var before = shape.Elements().FirstOrDefault(element => element.Name.Namespace == A &&
                    element.Name.LocalName is "effectLst" or "effectDag" or "scene3d" or "sp3d" or "extLst");
                if (before is null)
                    shape.Add(owner);
                else
                    before.AddBeforeSelf(owner);
            }
        }

        var fills = owner.Elements().Where(element => element.Name.Namespace == A &&
            element.Name.LocalName is "noFill" or "solidFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill")
            .Take(2).ToArray();
        var fill = new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", color[1..].ToUpperInvariant())));
        if (fills is [var existing])
            existing.ReplaceWith(fill);
        else if (fills.Length > 1)
            throw BrowserWorkbook.InputError("Open this chart in Excel to change its series formatting.");
        else
        {
            var previous = line ? null : owner.Elements().LastOrDefault(element => element.Name.Namespace == A &&
                element.Name.LocalName is "xfrm" or "prstGeom" or "custGeom");
            if (previous is null)
                owner.AddFirst(fill);
            else
                previous.AddAfterSelf(fill);
        }
    }

    private static void UpdateChartSources(ExcelPackage workbook, WorkbookPart book, XElement[] series,
        BrowserChartSource? categories, BrowserChartSeriesEdit?[] updates)
    {
        var sheets = workbook.VisibleWorksheets(BrowserWorkbook.MaxSheets)
            .ToDictionary(sheet => sheet.Name, StringComparer.OrdinalIgnoreCase);
        var calculator = new Lazy<BrowserFormula.WorkbookCalculator>(() => new(workbook, new()));
        var shared = new Lazy<S.SharedStringItem[]>(() =>
            book.SharedStringTablePart?.SharedStringTable?.Elements<S.SharedStringItem>().ToArray() ?? []);
        if (categories is not null)
        {
            var range = ReadSource(categories);
            foreach (var item in series)
                ReplaceSource(item, "cat", range, allowText: true);
        }
        foreach (var update in updates)
            if (update?.Source is { } source)
                ReplaceSource(series[update.Index!.Value], "val", ReadSource(source), allowText: false);

        int? count = null;
        var hasNumbers = false;
        foreach (var item in series)
        {
            var values = BrowserWorkbookCharts.ReadPoints(item.Element(C + "val"), allowText: false);
            var category = item.Element(C + "cat");
            var labels = BrowserWorkbookCharts.ReadPoints(category, allowText: true);
            if (values is null || category is not null && labels?.Length != values.Length ||
                count is { } previous && values.Length != previous)
                throw BrowserWorkbook.InputError("Choose category and value ranges with the same number of cells.");
            count = values.Length;
            hasNumbers |= values.Any(value => BrowserWorkbookCharts.Number(value) is not null);
        }
        if (!hasNumbers)
            throw BrowserWorkbook.InputError("A chart needs at least one numeric value.");

        (string Formula, (string? Value, S.CellValues? Type)[] Cells) ReadSource(BrowserChartSource source)
        {
            if (source.Sheet is not { Length: > 0 and <= 31 } name || !sheets.TryGetValue(name, out var selected) ||
                name.IndexOfAny(['[', ']', ':', '*', '?', '/', '\\']) >= 0 ||
                ParseGridRange(source.Range) is not { } range ||
                range.Start.Row != range.End.Row && range.Start.Column != range.End.Column ||
                BrowserWorkbookCharts.PointCount(range) > BrowserWorkbookCharts.MaxPoints ||
                workbook.TypedWorksheet(book, selected.SheetId)?.Worksheet is not { } data)
                throw BrowserWorkbook.InputError("Choose up to 128 cells in one row or column on a visible worksheet.");

            var read = ChartSourceReader(workbook, selected.SheetId, data, range, calculator, shared);
            var formula = ChartSheetReference(selected.Name) + Absolute(range.Start);
            if (range.Start != range.End)
                formula += ":" + Absolute(range.End);
            return (formula, range.Enumerate(BrowserWorkbookCharts.MaxPoints).Select(read).ToArray());
        }
    }

    private static void ReplaceSource(XElement series, string name,
        (string Formula, (string? Value, S.CellValues? Type)[] Cells) source, bool allowText)
    {
        var wrapper = series.Elements(C + name).Take(2).ToArray();
        if (wrapper is not [var container] || container.Elements().Take(2).ToArray() is not [var reference] ||
            BrowserWorkbookCharts.ReadReference(container, allowText) is not { Range: not null } binding ||
            !HasChildren(reference, C + "f", C + (binding.Numeric ? "numCache" : "strCache")))
            throw BrowserWorkbook.InputError("This chart source is not a simple worksheet range.");

        var cache = reference.Elements().Last();
        var count = cache.Elements(C + "ptCount").Take(2).ToArray();
        var points = cache.Elements(C + "pt").ToArray();
        if (count is not [var length] || BrowserWorkbookCharts.ReadPoints(container, allowText) is null ||
            cache.Elements().Except(points).Any(node => node != length && (!binding.Numeric || node.Name != C + "formatCode")) ||
            points.Any(point => point.Attributes().Count() != 1 || !HasChildren(point, C + "v") ||
                point.Element(C + "v")!.HasAttributes))
            throw BrowserWorkbook.InputError("Open this chart in Excel to change its formatted data source.");

        var values = binding.Numeric ? Array.ConvertAll(source.Cells, ChartNumber) : Array.ConvertAll(source.Cells, ChartLabel);
        reference.Element(C + "f")!.Value = source.Formula;
        length.SetAttributeValue("val", values.Length);
        foreach (var point in points)
            point.Remove();
        length.AddAfterSelf(ChartPoints(values));
    }
}
