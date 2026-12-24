using System.Globalization;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Client;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserWorkbookChartAnchor(int Row, int Column, double X, double Y);
internal sealed record BrowserWorkbookChartSeries(string Name, double?[] Values, string? Color, bool Dashed, bool Markers,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? DataFormat = null)
{
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public BrowserWorkbookChartValueLabels? ValueLabels { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public BrowserChartSource? Source { get; init; }
    internal string? SchemeAccent { get; init; }
}

internal sealed record BrowserWorkbookChartValueLabels(string Position,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Format,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] int[]? ExcludedPoints);

internal sealed record BrowserWorkbookChart(BrowserWorkbookChartAnchor Start, BrowserWorkbookChartAnchor End,
    string Kind, string? Title, string[] Labels, BrowserWorkbookChartSeries[] Series, bool Legend,
    bool ReverseCategories, string? Format, double? Minimum, double? Maximum, double? MajorUnit,
    string? Background, string? Border, string? Gridline, string? TextColor)
{
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? Id { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public BrowserChartSource? CategorySource { get; init; }
    public bool UsesSavedData { get; init; } = true;
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool CategoriesBetweenTicks { get; init; }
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
    internal const int MaxProjectedPoints = 4096;
    internal const int MaxDrawingPartBytes = 256 * 1024;
    internal const int MaxDistinctChartParts = 64;
    private const double EmuPerPixel = 9525;
    private static readonly BrowserWorkbookChartAnchor NoAnchor = new(0, 0, 0, 0);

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

            var chartParts = new Dictionary<string, (BrowserWorkbookChart? Chart, bool Editable)>(StringComparer.OrdinalIgnoreCase);
            var remainingCharts = MaxCharts;
            var remainingPoints = MaxProjectedPoints;
            var visible = package.VisibleWorksheets(128);
            var names = visible.ToDictionary(sheet => sheet.Name, sheet => sheet.Name, StringComparer.OrdinalIgnoreCase);
            var allowEdit = !package.BlocksPlainEdits();
            foreach (var sheet in visible)
            {
                if (package.TypedWorksheet(book, sheet.SheetId) is not { } worksheet || worksheet.DrawingsPart is null ||
                    ReadRoot(worksheet, S + "worksheet") is not { } sheetRoot ||
                    sheetRoot.Element(S + "drawing") is not { } drawingRef ||
                    Related<DrawingsPart>(worksheet, drawingRef) is not { } drawing ||
                    ReadRoot(drawing, Xdr + "wsDr", MaxDrawingPartBytes) is not { } drawingRoot)
                    continue;

                var editableDrawing = allowEdit && sheetRoot.Element(S + "sheetProtection") is null &&
                    sheetRoot.Element(S + "protectedRanges") is null &&
                    sheetRoot.Descendants(S + "drawing").Take(2).Count() == 1 &&
                    UniqueRelated<DrawingsPart>(worksheet, drawingRef) == drawing &&
                    !drawingRoot.Elements().Skip(MaxAnchorsPerDrawing).Any();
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
                    if (!chartParts.TryGetValue(path, out var cached))
                    {
                        if (chartParts.Count >= MaxDistinctChartParts)
                            continue;
                        var root = ReadRoot(part, C + "chartSpace", MaxDrawingPartBytes);
                        cached = root is null ? default :
                            (ReadChart(root, start, end, package.Date1904), EditableChartBody(root) is not null);
                        chartParts.Add(path, cached);
                    }
                    if (cached.Chart is not { } chart)
                        continue;

                    var points = chart.Labels.Length * chart.Series.Length;
                    if (points > remainingPoints)
                        continue;
                    var positioned = chart with { Start = start, End = end };
                    var id = editableDrawing && cached.Editable
                        ? BrowserWorkbookVisuals.EditableChartId(drawing, drawingRoot, anchor, reference, part) : null;
                    charts.Add(id is null ? positioned : AddEditableSources(positioned, id, sheet.Name, names));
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

    private static BrowserWorkbookChart AddEditableSources(BrowserWorkbookChart chart, string id, string owner,
        IReadOnlyDictionary<string, string> sheetNames)
    {
        var series = (BrowserWorkbookChartSeries[])chart.Series.Clone();
        var sources = chart.Sources!.Series;
        var categories = Source(sources[0].Categories);
        for (var index = 0; index < series.Length; index++)
        {
            if (categories != Source(sources[index].Categories))
                categories = null;
            series[index] = series[index] with { Source = Source(sources[index].Values) };
        }
        return chart with { Id = id, CategorySource = categories, Series = series };

        BrowserChartSource? Source(BrowserWorkbookChartReference? reference) =>
            reference is { Range: { } range } && sheetNames.TryGetValue(reference.Sheet ?? owner, out var sheet)
                ? new(sheet, range.ToString()) : null;
    }

    internal static XElement? EditableChartBody(XElement root)
    {
        if (root.Element(C + "pivotSource") is not null || root.Element(C + "externalData") is not null ||
            root.Elements(C + "protection").Elements().Any(flag => (string?)flag.Attribute("val") is not ("0" or "false")) ||
            root.Descendants(AlternateContent).Any(element => !element.Ancestors(C + "ext").Any()) ||
            OnlyChild(root, C + "chart") is not { } chart || OnlyChild(chart, C + "plotArea") is not { } plot ||
            chart.Elements(C + "legend").Skip(1).Any() || chart.Elements(C + "autoTitleDeleted").Skip(1).Any() ||
            SupportedBody(plot) is not { } body)
            return null;

        var titles = chart.Elements(C + "title").Take(2).ToArray();
        if (titles.Length > 1 || titles is [var title] &&
            (OnlyChild(title, C + "tx")?.Elements().Take(2).ToArray() is not [var text] ||
                text.Name != C + "rich" && text.Name != C + "strLit"))
            return null;

        var series = body.Elements(C + "ser").Take(MaxSeries + 1).ToArray();
        if (series.Length is 0 or > MaxSeries)
            return null;
        var ids = new HashSet<uint>();
        var orders = new HashSet<uint>();
        foreach (var item in series)
            if (!AxisId(OnlyChild(item, C + "idx"), out var idx) || !ids.Add(idx) ||
                !AxisId(OnlyChild(item, C + "order"), out var order) || !orders.Add(order))
                return null;
        return body;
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

    internal static BrowserWorkbookChart? ReadSlideCache(XElement root)
    {
        if (root.Name != C + "chartSpace" || root.Element(C + "pivotSource") is not null ||
            root.Descendants(AlternateContent).Any(element => !element.Ancestors(C + "ext").Any()))
            return null;

        return ReadChart(root, NoAnchor, NoAnchor, Val(root, "date1904") is "1" or "true", slideCache: true);
    }

    private static BrowserWorkbookChart? ReadChart(XElement root, BrowserWorkbookChartAnchor start,
        BrowserWorkbookChartAnchor end, bool date1904, bool slideCache = false)
    {
        var chart = slideCache ? OnlyChild(root, C + "chart") : root.Element(C + "chart");
        var plot = slideCache ? OnlyChild(chart, C + "plotArea") : chart?.Element(C + "plotArea");
        if (plot is null)
            return null;

        var bodies = slideCache ? SupportedSlideBodies(plot) : SupportedBody(plot) is { } body ? [body] : null;
        if (bodies is null)
            return null;

        var kind = bodies[0].Name.LocalName switch
        {
            "lineChart" => "line",
            "pieChart" => "pie",
            _ => Val(bodies[0], "barDir") == "col" ? "column" : "bar"
        };
        var valueAxis = plot.Element(C + "valAx");
        var scale = valueAxis?.Element(C + "scaling");

        var categoryAxis = plot.Element(C + "dateAx") ?? plot.Element(C + "catAx");
        var categoryFormat = Format(categoryAxis);
        var series = new List<BrowserWorkbookChartSeries>();
        var sources = slideCache ? null : new List<BrowserWorkbookChartSeriesSources>();
        string[]? labels = null;
        string?[]? sharedCategories = null;
        var count = 0;
        foreach (var item in bodies.SelectMany(item => item.Elements(C + "ser")).Take(MaxSeries + 1))
        {
            var valueSource = item.Element(C + "val");
            if (series.Count == MaxSeries || ReadPoints(valueSource, allowText: false) is not { } values)
                return null;

            var categorySource = item.Element(C + "cat");
            var categories = ReadPoints(categorySource, allowText: true, allowSingleLevel: slideCache);
            if (categories is null && categorySource is not null)
                return null;
            if (bodies.Length > 1)
            {
                if (categories is null || categories.Length != values.Length ||
                    sharedCategories is not null && !sharedCategories.SequenceEqual(categories))
                    return null;
                sharedCategories ??= categories;
            }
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
            var markers = symbol is null ? Val(item.Parent, "marker") is "1" or "true" : symbol != "none";
            var dataFormat = ReadDataFormat(valueSource);
            var paint = kind == "line" ? line : shape;
            series.Add(new(name ?? $"Series {series.Count + 1}", Array.ConvertAll(values, Number),
                Fill(paint),
                (string?)line?.Element(A + "prstDash")?.Attribute("val") is { } dash && dash != "solid", markers,
                dataFormat)
            {
                ValueLabels = ReadValueLabels(item, kind, values.Length, dataFormat),
                SchemeAccent = slideCache && root.Element(C + "clrMapOvr") is null ? ReadSchemeAccent(paint) : null
            });
            sources?.Add(new(ReadReference(valueSource, allowText: false), ReadReference(categorySource, allowText: true),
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
            CategoriesBetweenTicks = kind == "line" && Val(valueAxis, "crossBetween") == "between",
            Sources = sources is null ? null : new(sources.ToArray(), ReadReference(title, allowText: true), categoryFormat)
        };
    }

    internal static string? ReadTitle(XElement? titleText) =>
        titleText?.Element(C + "rich") is { } rich
            ? Label(string.Concat(rich.Descendants(A + "t").Take(32).Select(text => Label(text.Value))))
            : Label(ReadPoints(titleText, allowText: true)?.FirstOrDefault());

    private static XElement? SupportedBody(XElement plot)
    {
        if (ChartBodies(plot).Take(2).ToArray() is not [var body] || !SupportedValueScale(plot))
            return null;
        return IsSupportedBody(body) ? body : null;
    }

    private static IEnumerable<XElement> ChartBodies(XElement plot) =>
        plot.Elements().Where(item => item.Name.Namespace == C &&
            item.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal));

    private static bool SupportedValueScale(XElement plot)
    {
        var scale = plot.Element(C + "valAx")?.Element(C + "scaling");
        return scale?.Element(C + "logBase") is null && Val(scale, "orientation") != "maxMin";
    }

    private static bool IsSupportedBody(XElement body) =>
        body.Name.LocalName switch
        {
            "lineChart" => Val(body, "grouping") is null or "standard",
            "barChart" => Val(body, "barDir") is "bar" or "col" && Val(body, "grouping") is null or "clustered",
            "pieChart" => body.Elements(C + "ser").Take(2).Count() == 1,
            _ => false
        };

    private static XElement[]? SupportedSlideBodies(XElement plot)
    {
        var bodies = ChartBodies(plot).Take(MaxSeries + 1).ToArray();
        if (bodies.Length is 0 or > MaxSeries || !SupportedValueScale(plot) ||
            bodies.Any(body => !IsSupportedBody(body) || !body.Elements(C + "ser").Any()) ||
            bodies.Length > 1 && bodies.Any(body => body.Name != C + "lineChart"))
            return null;

        var axes = plot.Elements().Where(item => item.Name.Namespace == C &&
            item.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal)).Take(3).ToArray();
        if (bodies[0].Name == C + "pieChart")
            return axes.Length == 0 && !bodies[0].Elements(C + "axId").Any() ? bodies : null;

        if (axes.Length != 2 || OnlyChild(plot, C + "valAx") is not { } value ||
            (OnlyChild(plot, C + "dateAx") ?? OnlyChild(plot, C + "catAx")) is not { } category ||
            !AxisId(OnlyChild(value, C + "axId"), out var valueId) ||
            !AxisId(OnlyChild(category, C + "axId"), out var categoryId) || valueId == categoryId ||
            !AxisId(OnlyChild(value, C + "crossAx"), out var valueCross) || valueCross != categoryId ||
            !AxisId(OnlyChild(category, C + "crossAx"), out var categoryCross) || categoryCross != valueId)
            return null;

        uint? extraAxis = null;
        foreach (var body in bodies)
        {
            var references = body.Elements(C + "axId").Take(4).ToArray();
            if (references.Length is < 2 or > 3 || !AxisId(references[0], out var first) ||
                !AxisId(references[1], out var second) ||
                !((first == categoryId && second == valueId) || (first == valueId && second == categoryId)))
                return null;

            // Some PowerPoint charts have a trailing axis ID with no corresponding axis definition.
            if (references.Length == 3)
            {
                if (!AxisId(references[2], out var extra) || extra == first || extra == second ||
                    body != bodies[0] && extraAxis != extra)
                    return null;
                extraAxis = extra;
            }
            else if (extraAxis.HasValue)
                return null;
        }
        return bodies;
    }

    private static bool AxisId(XElement? element, out uint id) =>
        uint.TryParse((string?)element?.Attribute("val"), NumberStyles.None, CultureInfo.InvariantCulture, out id);

    internal static BrowserWorkbookChartReference? ReadReference(XElement? source, bool allowText)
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

    internal static int PointCount(CellRange range) =>
        (range.End.Row - range.Start.Row + 1) * (range.End.Column - range.Start.Column + 1);

    private static XElement? NumericCache(XElement? source) =>
        source?.Element(C + "numRef")?.Element(C + "numCache") ?? source?.Element(C + "numLit");

    private static string? ReadDataFormat(XElement? source) =>
        OnlyChild(NumericCache(source), C + "formatCode") is { HasElements: false } format &&
        IsSimpleFormat(format.Value) ? format.Value : null;

    private static BrowserWorkbookChartValueLabels? ReadValueLabels(XElement item, string kind, int pointCount,
        string? dataFormat)
    {
        if (kind is not ("line" or "column"))
            return null;

        XName labelsName = C + "dLbls";
        var series = item.Element(labelsName);
        var body = item.Parent?.Element(labelsName);
        var showValue = Setting("showVal");
        if (!Enabled(showValue) || Enabled(Setting("delete")) ||
            new[] { "showLegendKey", "showCatName", "showSerName", "showPercent", "showBubbleSize" }
                .Any(name => Enabled(Setting(name))) ||
            series?.Element(C + "extLst") is not null || body?.Element(C + "extLst") is not null)
            return null;

        var position = (string?)Setting("dLblPos")?.Attribute("val") ?? (kind == "line" ? "t" : "outEnd");
        if (kind == "line" ? position is not ("b" or "t") : position != "outEnd")
            return null;

        var numFmt = Setting("numFmt");
        var format = (string?)numFmt?.Attribute("formatCode");
        if ((string?)numFmt?.Attribute("sourceLinked") is "1" or "true")
            format = dataFormat ?? format;
        if (format is not (null or "General") && !IsSimpleFormat(format))
            return null;

        // Point-specific labels may be deleted, contain custom text or use different formatting.
        var excluded = new SortedSet<int>();
        foreach (var point in (series?.Elements(C + "dLbl") ?? []).Concat(body?.Elements(C + "dLbl") ?? []))
            if (Index(Val(point, "idx"), out var index) && index < pointCount)
                excluded.Add(index);

        return new(position, format, excluded.Count == 0 ? null : excluded.ToArray());

        XElement? Setting(string name) => series?.Element(C + name) ?? body?.Element(C + name);
        static bool Enabled(XElement? element) => element is not null &&
            (string?)element.Attribute("val") is null or "1" or "true";
    }

    private static bool IsSimpleFormat(string code) =>
        code.Length is > 0 and <= 20 && SimpleChartFormat().IsMatch(code);

    // Keep this subset aligned with simpleFormat in workbook-charts.js.
    [GeneratedRegex("""\A0(?:\.0{1,4})?(?:%|"[^"]{1,12}")?\z""")]
    private static partial Regex SimpleChartFormat();

    internal static string?[]? ReadPoints(XElement? source, bool allowText, bool allowSingleLevel = false)
    {
        var cache = NumericCache(source);
        if (cache is null && allowText)
            cache = source?.Element(C + "strRef")?.Element(C + "strCache") ?? source?.Element(C + "strLit");
        var multiLevel = allowSingleLevel && source?.Element(C + "multiLvlStrRef") is not null;
        if (multiLevel)
        {
            if (source!.Elements().Take(2).ToArray() is not [var reference] ||
                OnlyChild(reference, C + "multiLvlStrCache") is not { } saved ||
                OnlyChild(saved, C + "ptCount") is null || OnlyChild(saved, C + "lvl") is null)
                return null;
            cache = saved;
        }
        if (!Index(Val(cache, "ptCount"), out var count) || count is 0 or > MaxPoints)
            return null;

        var result = new string?[count];
        var points = multiLevel ? cache!.Element(C + "lvl")! : cache!;
        foreach (var point in points.Elements(C + "pt"))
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

    private static string? ReadSchemeAccent(XElement? shape) =>
        shape?.Element(A + "solidFill")?.Elements().Take(2).ToArray() is [var color] &&
        color.Name == A + "schemeClr" && !color.HasElements &&
        (string?)color.Attribute("val") is { } accent &&
        accent is "accent1" or "accent2" or "accent3" or "accent4" or "accent5" or "accent6"
            ? accent : null;

    private static string? Label(string? value) => value is { Length: > 0 and <= MaxLabel } ? value : null;
    private static string? Val(XElement? source, string name) => (string?)source?.Element(C + name)?.Attribute("val");
    private static string? Format(XElement? axis) => Label((string?)axis?.Element(C + "numFmt")?.Attribute("formatCode"));
    private static bool Index(string? value, out int index) =>
        int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out index);
    internal static double? Number(string? value) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) &&
        double.IsFinite(number) && Math.Abs(number) <= 1e100 ? number : null;
}
