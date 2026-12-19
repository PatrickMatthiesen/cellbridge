using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Client;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserWorkbookChartAnchor(int Row, int Column, double X, double Y);
internal sealed record BrowserWorkbookChartSeries(string Name, double?[] Values, string? Color, bool Dashed, bool Markers);
internal sealed record BrowserWorkbookChart(BrowserWorkbookChartAnchor Start, BrowserWorkbookChartAnchor End,
    string Kind, string? Title, string[] Labels, BrowserWorkbookChartSeries[] Series, bool Legend,
    bool ReverseCategories, string? Format, double? Minimum, double? Maximum, double? MajorUnit,
    string? Background, string? Border, string? Gridline, string? TextColor)
{
    public bool UsesSavedData { get; init; } = true;
    internal BrowserWorkbookChartSources? Sources { get; init; }
    internal BrowserWorkbookChart? Saved { get; init; }
}

internal sealed record BrowserWorkbookChartSources(BrowserWorkbookChartSeriesSources[] Series,
    BrowserWorkbookChartReference? Title, string? CategoryFormat);
internal sealed record BrowserWorkbookChartSeriesSources(BrowserWorkbookChartReference? Values,
    BrowserWorkbookChartReference? Categories, int CategoryCount, BrowserWorkbookChartReference? Name, bool HasNameCache);
internal sealed record BrowserWorkbookChartReference(string? Sheet, CellRange? Range, bool Numeric);

internal static partial class BrowserWorkbookCharts
{
    private static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace S = ExcelPackage.S;
    internal const int MaxCharts = 24;
    internal const int MaxAnchorsPerDrawing = 128;
    internal const int MaxSeries = 6;
    internal const int MaxPoints = 128;
    internal const int MaxLabel = 120;
    internal const int MaxDrawingPartBytes = 256 * 1024;
    private const int MaxDistinctChartParts = 64;
    private const double EmuPerPixel = 9525;

    internal static BrowserSheet[] Refresh(BrowserSheet[] sheets)
    {
        if (!sheets.Any(sheet => sheet.Charts is { Length: > 0 }))
            return sheets;

        var projected = new Dictionary<string, Lazy<Dictionary<string, BrowserCell>>>(StringComparer.OrdinalIgnoreCase);
        foreach (var sheet in sheets)
            projected.TryAdd(sheet.Name, new(() => sheet.Cells.ToDictionary(cell => cell.Address, StringComparer.Ordinal)));

        return Array.ConvertAll(sheets, sheet => sheet.Charts is { Length: > 0 } charts
            ? sheet with { Charts = Array.ConvertAll(charts, chart => RefreshChart(chart, sheet)) }
            : sheet);

        BrowserWorkbookChart RefreshChart(BrowserWorkbookChart chart, BrowserSheet owner)
        {
            var saved = chart.Saved ?? chart;
            if (saved.Sources is not { } sources)
                return saved;

            var series = new BrowserWorkbookChartSeries[saved.Series.Length];
            var hasValueReference = false;
            for (var index = 0; index < series.Length; index++)
            {
                var existing = saved.Series[index];
                var reference = sources.Series[index].Values;
                series[index] = existing;
                if (reference is null)
                    continue;

                hasValueReference = true;
                var values = Resolve(owner.Name, reference, existing.Values.Length, NumericPoint);
                if (values is null)
                    return saved;
                series[index] = existing with { Values = values };
            }

            var usesSavedData = !hasValueReference;
            string[]? categories = null;
            var categoriesResolved = true;
            for (var index = 0; index < series.Length; index++)
            {
                var source = sources.Series[index];
                if (source.Name is { } nameReference)
                {
                    if (Resolve(owner.Name, nameReference, 1, TextPoint) is [var name])
                        series[index] = series[index] with { Name = name.Length > 0 ? name : $"Series {index + 1}" };
                    else
                        usesSavedData |= source.HasNameCache;
                }

                if (source.CategoryCount == 0)
                    continue;
                var labels = source.Categories is { } categoryReference
                    ? Resolve(owner.Name, categoryReference, source.CategoryCount, cell =>
                        CategoryPoint(cell, categoryReference.Numeric, sources.CategoryFormat, owner.Date1904))
                    : saved.Labels[..source.CategoryCount];
                if (labels is null || categories is not null && !categories.SequenceEqual(labels))
                    categoriesResolved = false;
                categories ??= labels;
            }

            var title = saved.Title;
            if (sources.Title is { } titleReference)
            {
                if (Resolve(owner.Name, titleReference, 1, TextPoint) is [var text])
                    title = text.Length > 0 ? text : null;
                else
                    usesSavedData |= title is not null;
            }

            var chartLabels = saved.Labels;
            if (categories is not null && categoriesResolved)
            {
                chartLabels = (string[])saved.Labels.Clone();
                categories.CopyTo(chartLabels, 0);
            }
            else if (!categoriesResolved)
                usesSavedData = true;

            return saved with
            {
                Title = title, Labels = chartLabels, Series = series, UsesSavedData = usesSavedData, Saved = saved
            };
        }

        T[]? Resolve<T>(string owner, BrowserWorkbookChartReference reference, int count,
            Func<BrowserCell?, (bool Resolved, T Value)> read)
        {
            if (reference.Range is not { } range || PointCount(range) != count ||
                !projected.TryGetValue(reference.Sheet ?? owner, out var sheet))
                return null;

            var values = new T[count];
            var index = 0;
            foreach (var address in range.Enumerate(MaxPoints))
            {
                var cell = sheet.Value.GetValueOrDefault(address.ToString());
                if (cell is { Calculated: false } && IsFormula(cell))
                    return null;
                var (resolved, value) = read(cell);
                if (!resolved)
                    return null;
                values[index++] = value;
            }
            return values;
        }
    }

    private static bool IsFormula(BrowserCell cell) => cell.Formula is not null || cell.RawType == "formula";
    private static string? CellType(BrowserCell cell) => IsFormula(cell) ? cell.ResultType : cell.RawType;

    private static (bool, double?) NumericPoint(BrowserCell? cell)
    {
        if (cell is null)
            return (true, null);
        var type = CellType(cell);
        if (type == "blank" || cell.Value.Length == 0 && type is "text" or "string")
            return (true, null);
        return type == "number" && Number(cell.Value) is { } number
            ? (true, number)
            : (false, null);
    }

    private static (bool, string) TextPoint(BrowserCell? cell)
    {
        if (cell is null || CellType(cell) == "blank")
            return (true, "");
        return (cell.Value.Length <= MaxLabel && CellType(cell) is not "error", cell.Value);
    }

    private static (bool, string) CategoryPoint(BrowserCell? cell, bool numeric, string? format, bool date1904)
    {
        if (!numeric)
            return TextPoint(cell);
        var (resolved, value) = NumericPoint(cell);
        if (!resolved || cell?.Value.Length > MaxLabel)
            return (false, "");
        return (true, Category(value is null ? null : cell!.Value, format, date1904));
    }

    internal static IReadOnlyDictionary<string, BrowserWorkbookChart[]> Read(ExcelPackage package)
    {
        var result = new Dictionary<string, BrowserWorkbookChart[]>(StringComparer.Ordinal);
        var budget = new PackageMemoryBudget(96 * 1024 * 1024);
        try
        {
            budget.Charge(package.PackageLength);
            if (package.TypedWorkbook() is not { } book)
                return result;

            var chartParts = new Dictionary<string, BrowserWorkbookChart?>(StringComparer.OrdinalIgnoreCase);
            var remainingCharts = MaxCharts;
            var remainingPoints = 4096;
            foreach (var sheet in package.VisibleWorksheets(128))
            {
                if (package.TypedWorksheet(book, sheet.SheetId) is not { } worksheet || worksheet.DrawingsPart is null ||
                    ReadRoot(worksheet, S + "worksheet")?.Element(S + "drawing") is not { } drawingRef ||
                    Related<DrawingsPart>(worksheet, drawingRef) is not { } drawing ||
                    ReadRoot(drawing, Xdr + "wsDr", MaxDrawingPartBytes) is not { } drawingRoot)
                    continue;

                var charts = new List<BrowserWorkbookChart>();
                foreach (var anchor in drawingRoot.Elements(Xdr + "twoCellAnchor").Take(MaxAnchorsPerDrawing))
                {
                    if (ReadAnchor(anchor.Element(Xdr + "from")) is not { } start ||
                        ReadAnchor(anchor.Element(Xdr + "to")) is not { } end ||
                        start.Row > end.Row || start.Column > end.Column ||
                        anchor.Element(Xdr + "graphicFrame") is not { } frame ||
                        (string?)frame.Element(Xdr + "nvGraphicFramePr")?.Element(Xdr + "cNvPr")?.Attribute("hidden") is "1" or "true" ||
                        frame.Element(A + "graphic")?.Element(A + "graphicData")?.Element(C + "chart") is not { } reference ||
                        Related<ChartPart>(drawing, reference) is not { } part)
                        continue;

                    var path = PartPath(part);
                    if (!chartParts.TryGetValue(path, out var chart))
                    {
                        if (chartParts.Count >= MaxDistinctChartParts)
                            continue;
                        chart = ReadRoot(part, C + "chartSpace", MaxDrawingPartBytes) is { } root
                            ? ReadChart(root, start, end, package.Date1904) : null;
                        chartParts.Add(path, chart);
                    }
                    if (chart is null)
                        continue;

                    var points = chart.Labels.Length * chart.Series.Length;
                    if (points > remainingPoints)
                        continue;
                    charts.Add(chart with { Start = start, End = end });
                    remainingPoints -= points;
                    if (--remainingCharts == 0)
                        break;
                }
                if (charts.Count != 0)
                    result.TryAdd(sheet.Name, charts.ToArray());
                if (remainingCharts == 0)
                    break;
            }

            XElement? ReadRoot(OpenXmlPart part, XName expected, long maximumBytes = long.MaxValue)
            {
                try
                {
                    var root = package.ReadExistingPart(PartPath(part), maximumBytes, budget)?.Root;
                    return root?.Name == expected ? root : null;
                }
                catch (XmlException)
                {
                    return null;
                }
            }
        }
        catch (Exception error) when (error is InvalidDataException or IOException or XmlException
            or ArgumentException or FormatException or InvalidOperationException or NotSupportedException or OpenXmlPackageException)
        {
            // Chart previews are optional. The workbook reader independently validates the grid and edits.
        }
        return result;
    }

    private static string PartPath(OpenXmlPart part) => part.Uri.OriginalString.TrimStart('/');

    private static T? Related<T>(OpenXmlPartContainer source, XElement reference) where T : OpenXmlPart =>
        (string?)reference.Attribute(R + "id") is { Length: > 0 } id &&
        source.TryGetPartById(id, out var part) ? part as T : null;

    private static BrowserWorkbookChartAnchor? ReadAnchor(XElement? marker)
    {
        var grid = BrowserWorkbook.Grid.End;
        if (!Index((string?)marker?.Element(Xdr + "row"), out var row) || row > grid.Row ||
            !Index((string?)marker?.Element(Xdr + "col"), out var column) || column > grid.Column ||
            !Index((string?)marker?.Element(Xdr + "colOff"), out var x) || x > 4096 * EmuPerPixel ||
            !Index((string?)marker?.Element(Xdr + "rowOff"), out var y) || y > 4096 * EmuPerPixel)
            return null;
        return new(row, column, x / EmuPerPixel, y / EmuPerPixel);
    }

    private static BrowserWorkbookChart? ReadChart(XElement root, BrowserWorkbookChartAnchor start,
        BrowserWorkbookChartAnchor end, bool date1904)
    {
        var chart = root.Element(C + "chart");
        var plot = chart?.Element(C + "plotArea");
        if (plot is null || SupportedBody(plot) is not { } body)
            return null;

        var kind = body.Name.LocalName switch
        {
            "lineChart" => "line",
            "pieChart" => "pie",
            _ => Val(body, "barDir") == "col" ? "column" : "bar"
        };
        var valueAxis = plot.Element(C + "valAx");
        var scale = valueAxis?.Element(C + "scaling");

        var categoryAxis = plot.Element(C + "dateAx") ?? plot.Element(C + "catAx");
        var categoryFormat = Format(categoryAxis);
        var series = new List<BrowserWorkbookChartSeries>();
        var sources = new List<BrowserWorkbookChartSeriesSources>();
        string[]? labels = null;
        var count = 0;
        foreach (var item in body.Elements(C + "ser").Take(MaxSeries + 1))
        {
            var valueSource = item.Element(C + "val");
            if (series.Count == MaxSeries || ReadPoints(valueSource, allowText: false) is not { } values)
                return null;

            var categorySource = item.Element(C + "cat");
            var categories = ReadPoints(categorySource, allowText: true);
            if (categories is null && categorySource is not null)
                return null;
            if (categories is not null)
            {
                var formatted = categories.Select(point => Category(point, categoryFormat, date1904)).ToArray();
                if (labels is not null && !labels.SequenceEqual(formatted))
                    return null;
                labels = formatted;
            }

            var text = item.Element(C + "tx");
            var directName = (string?)text?.Element(C + "v");
            var name = Label(directName ?? ReadPoints(text, allowText: true)?.FirstOrDefault());
            var shape = item.Element(C + "spPr");
            var line = shape?.Element(A + "ln");
            var symbol = Val(item.Element(C + "marker"), "symbol");
            var markers = symbol is null ? Val(body, "marker") is "1" or "true" : symbol != "none";
            series.Add(new(name ?? $"Series {series.Count + 1}", Array.ConvertAll(values, Number),
                Fill(kind == "line" ? line : shape),
                (string?)line?.Element(A + "prstDash")?.Attribute("val") is { } dash && dash != "solid", markers));
            sources.Add(new(ReadReference(valueSource, allowText: false), ReadReference(categorySource, allowText: true),
                categories?.Length ?? 0, directName is null ? ReadReference(text, allowText: true) : null, name is not null));
            count = Math.Max(count, values.Length);
        }
        if (!series.Any(item => item.Values.Any(value => value.HasValue)))
            return null;

        labels = Enumerable.Range(0, Math.Max(count, labels?.Length ?? 0))
            .Select(index => labels is not null && index < labels.Length ? labels[index] : (index + 1).ToString(CultureInfo.InvariantCulture))
            .ToArray();
        var title = chart?.Element(C + "title")?.Element(C + "tx");
        var titleText = ReadTitle(title);
        var border = root.Element(C + "spPr");
        var axisText = valueAxis?.Element(C + "txPr")?.Descendants(A + "defRPr").FirstOrDefault();
        return new(start, end, kind, titleText, labels, series.ToArray(), chart?.Element(C + "legend") is not null,
            Val(categoryAxis?.Element(C + "scaling"), "orientation") == "maxMin", Format(valueAxis),
            Number(Val(scale, "min")), Number(Val(scale, "max")), Number(Val(valueAxis, "majorUnit")),
            Fill(border), Fill(border?.Element(A + "ln")),
            Fill(valueAxis?.Element(C + "majorGridlines")?.Element(C + "spPr")?.Element(A + "ln")), Fill(axisText))
        {
            Sources = new(sources.ToArray(), ReadReference(title, allowText: true), categoryFormat)
        };
    }

    internal static string? ReadTitle(XElement? titleText) =>
        titleText?.Element(C + "rich") is { } rich
            ? Label(string.Concat(rich.Descendants(A + "t").Take(32).Select(text => Label(text.Value))))
            : Label(ReadPoints(titleText, allowText: true)?.FirstOrDefault());

    private static XElement? SupportedBody(XElement plot)
    {
        var types = plot.Elements().Where(item => item.Name.Namespace == C &&
            item.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal)).Take(2).ToArray();
        if (types is not [{ } body])
            return null;
        var scale = plot.Element(C + "valAx")?.Element(C + "scaling");
        if (scale?.Element(C + "logBase") is not null || Val(scale, "orientation") == "maxMin")
            return null;
        return body.Name.LocalName switch
        {
            "lineChart" when Val(body, "grouping") is null or "standard" => body,
            "barChart" when Val(body, "barDir") is "bar" or "col" && Val(body, "grouping") is null or "clustered" => body,
            "pieChart" when body.Elements(C + "ser").Take(2).Count() == 1 => body,
            _ => null
        };
    }

    private static BrowserWorkbookChartReference? ReadReference(XElement? source, bool allowText)
    {
        var numeric = source?.Element(C + "numRef");
        var reference = numeric ?? (allowText ? source?.Element(C + "strRef") : null);
        if (reference is null)
            return null;
        var unsupported = new BrowserWorkbookChartReference(null, null, numeric is not null);
        if (reference.Element(C + "f") is not { HasElements: false } formula ||
            formula.Value is not { Length: > 0 and <= 96 } text)
            return unsupported;

        string? sheet = null;
        var separator = text.LastIndexOf('!');
        if (separator >= 0)
        {
            var qualifier = text[..separator];
            if (qualifier.Length >= 2 && qualifier[0] == '\'' && qualifier[^1] == '\'')
            {
                var escaped = qualifier[1..^1];
                sheet = escaped.Replace("''", "'", StringComparison.Ordinal);
                if (sheet.Replace("'", "''", StringComparison.Ordinal) != escaped)
                    return unsupported;
            }
            else
            {
                if (!qualifier.All(character => char.IsLetterOrDigit(character) || character is '_' or '.'))
                    return unsupported;
                sheet = qualifier;
            }
            if (sheet.Length is 0 or > 31 || sheet.IndexOfAny(['[', ']', ':', '*', '?', '/', '\\']) >= 0)
                return unsupported;
        }

        try
        {
            var range = CellRange.Parse(text[(separator + 1)..]);
            if (BrowserWorkbook.Grid.Contains(range.Start) && BrowserWorkbook.Grid.Contains(range.End) &&
                (range.Start.Row == range.End.Row || range.Start.Column == range.End.Column) && PointCount(range) <= MaxPoints)
                return new(sheet, range, numeric is not null);
        }
        catch (ArgumentException)
        {
            // A named range, expression or other unsupported reference can still have a saved cache.
        }
        return unsupported;
    }

    private static int PointCount(CellRange range) =>
        (range.End.Row - range.Start.Row + 1) * (range.End.Column - range.Start.Column + 1);

    private static string?[]? ReadPoints(XElement? source, bool allowText)
    {
        var cache = source?.Element(C + "numRef")?.Element(C + "numCache") ?? source?.Element(C + "numLit");
        if (cache is null && allowText)
            cache = source?.Element(C + "strRef")?.Element(C + "strCache") ?? source?.Element(C + "strLit");
        if (!Index(Val(cache, "ptCount"), out var count) || count is 0 or > MaxPoints)
            return null;

        var result = new string?[count];
        foreach (var point in cache!.Elements(C + "pt"))
        {
            if (!Index((string?)point.Attribute("idx"), out var index) || index >= count || result[index] is not null ||
                point.Element(C + "v") is not { HasElements: false } value)
                return null;
            result[index] = Label(value.Value) ?? "";
        }
        return result;
    }

    private static string Category(string? point, string? format, bool date1904)
    {
        if (format is not null && Number(point) is >= 0 and < 2_957_003 and { } serial)
        {
            var dateFormat = format.ToLowerInvariant() switch
            {
                "mmm" => "MMM",
                "mmmm" => "MMMM",
                "mmm-yy" => "MMM-yy",
                "mm/dd/yyyy" => "MM/dd/yyyy",
                "m/d/yy" => "M/d/yy",
                _ => null
            };
            if (dateFormat is not null)
                return DateTime.FromOADate(serial + (date1904 ? 1462 : serial < 60 ? 1 : 0))
                    .ToString(dateFormat, CultureInfo.InvariantCulture);
        }
        return point ?? "";
    }

    private static string? Fill(XElement? shape) =>
        (string?)shape?.Element(A + "solidFill")?.Element(A + "srgbClr")?.Attribute("val") is { Length: 6 } rgb &&
        rgb.All(Uri.IsHexDigit) ? "#" + rgb : null;

    private static string? Label(string? value) => value is { Length: > 0 and <= MaxLabel } ? value : null;
    private static string? Val(XElement? source, string name) => (string?)source?.Element(C + name)?.Attribute("val");
    private static string? Format(XElement? axis) => Label((string?)axis?.Element(C + "numFmt")?.Attribute("formatCode"));
    private static bool Index(string? value, out int index) =>
        int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out index);
    private static double? Number(string? value) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) &&
        double.IsFinite(number) && Math.Abs(number) <= 1e100 ? number : null;
}
