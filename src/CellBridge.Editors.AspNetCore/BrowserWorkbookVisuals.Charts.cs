using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookVisuals
{
    private static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private static void AddChart(ExcelPackage workbook, uint sheetId, WorkbookPart book, WorksheetPart sheet,
        S.Worksheet worksheet, CellRange range, BrowserWorkbookEdit edit)
    {
        var points = range.End.Row - range.Start.Row;
        var seriesCount = range.End.Column - range.Start.Column;
        if (edit.Type is not ("bar" or "column" or "line" or "pie"))
            throw new InvalidDataException("This chart type is not supported.");
        if (points is < 1 or > BrowserWorkbookCharts.MaxPoints || seriesCount is < 1 or > BrowserWorkbookCharts.MaxSeries ||
            edit.Type == "pie" && seriesCount != 1)
            throw new InvalidDataException("Select a header row, a column of categories and up to six value columns. Pie charts require one value column.");

        var (drawingPart, drawing) = ReadDrawing(sheet, worksheet);
        var charts = drawingPart is null ? [] : ChartFrames(drawingPart, drawing).ToArray();
        if (drawing.Elements().Count() >= BrowserWorkbookCharts.MaxAnchorsPerDrawing || charts.Length >= BrowserWorkbookCharts.MaxCharts)
            throw new InvalidDataException("This worksheet drawing has reached the browser's chart or object limit.");

        var titles = charts.Select(chart => chart.Part).Distinct().Select(part =>
            BrowserWorkbookCharts.ReadTitle(ReadPart(part, C + "chartSpace").Element(C + "chart")?
                .Element(C + "title")?.Element(C + "tx"))).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var title = edit.Name is null or "" ? "Chart" : ReadTitle(edit.Name);
        if (edit.Name is null or "")
        {
            for (var suffix = 2; titles.Contains(title); suffix++)
                title = $"Chart {suffix}";
        }
        else if (titles.Contains(title))
            throw new InvalidDataException("Choose a chart title that is unique on this worksheet.");

        var calculator = new Lazy<BrowserFormula.WorkbookCalculator>(() => new(workbook, new()));
        var shared = new Lazy<S.SharedStringItem[]>(() =>
            book.SharedStringTablePart?.SharedStringTable?.Elements<S.SharedStringItem>().ToArray() ?? []);
        var readSource = ChartSourceReader(workbook, sheetId, worksheet, range, calculator, shared);
        var relationship = book.GetIdOfPart(sheet);
        var names = book.Workbook?.Sheets?.Elements<S.Sheet>().Where(item => item.Id?.Value == relationship).Take(2).ToArray();
        var sheetName = names is [var entry] ? entry.Name?.Value : null;
        if (sheetName is not { Length: > 0 and <= 31 } || sheetName.IndexOfAny(['[', ']', ':', '*', '?', '/', '\\']) >= 0)
            throw new InvalidDataException("The selected worksheet has an invalid name for a chart reference.");

        var sheetReference = ChartSheetReference(sheetName);
        var firstDataRow = range.Start.Row + 1;
        var labels = Enumerable.Range(firstDataRow, points)
            .Select(row => ChartLabel(readSource(new(row, range.Start.Column)))).ToArray();
        var series = new List<XElement>(seriesCount);
        var hasNumbers = false;
        for (var index = 0; index < seriesCount; index++)
        {
            var column = range.Start.Column + index + 1;
            var header = new CellAddress(range.Start.Row, column);
            var values = Enumerable.Range(firstDataRow, points)
                .Select(row => ChartNumber(readSource(new(row, column)))).ToArray();
            hasNumbers |= values.Any(value => value is not null);
            series.Add(new XElement(C + "ser", Valued("idx", index), Valued("order", index),
                new XElement(C + "tx", Reference("str", sheetReference + Absolute(header),
                    [ChartLabel(readSource(header))])),
                new XElement(C + "cat", Reference("str", RangeReference(range.Start.Column), labels)),
                new XElement(C + "val", Reference("num", RangeReference(column), values))));
        }
        if (!hasNumbers)
            throw new InvalidDataException("A chart needs at least one numeric value.");

        var chart = ChartXml(edit.Type, title, series);
        var id = 0u;
        foreach (var node in drawing.Descendants(Xdr + "cNvPr"))
        {
            if (!uint.TryParse((string?)node.Attribute("id"), NumberStyles.None, CultureInfo.InvariantCulture, out var existing))
                throw new InvalidDataException("The worksheet drawing has an invalid object ID.");
            id = Math.Max(id, existing);
        }
        if (id == uint.MaxValue)
            throw new InvalidDataException("This worksheet drawing has exhausted its object IDs.");
        var (start, end) = ChartPosition(drawing, range);
        if (drawingPart is null)
        {
            drawingPart = sheet.AddNewPart<DrawingsPart>();
            worksheet.AddChild(new S.Drawing { Id = sheet.GetIdOfPart(drawingPart) });
        }
        var chartPart = drawingPart.AddNewPart<ChartPart>();
        drawing.Add(ChartAnchor(drawingPart.GetIdOfPart(chartPart), id + 1, start, end));
        SavePart(chartPart, chart);
        SavePart(drawingPart, drawing);

        string RangeReference(int column) =>
            sheetReference + Absolute(new(firstDataRow, column)) + ":" + Absolute(new(range.End.Row, column));
    }

    private static Func<CellAddress, (string? Value, S.CellValues? Type)> ChartSourceReader(ExcelPackage workbook,
        uint sheetId, S.Worksheet worksheet, CellRange range, Lazy<BrowserFormula.WorkbookCalculator> calculator,
        Lazy<S.SharedStringItem[]> shared)
    {
        var cells = ReadChartCells(worksheet, range);
        return address =>
        {
            var cell = cells.GetValueOrDefault(address);
            if (cell?.CellFormula is { } formula)
            {
                var (_, result) = calculator.Value.Calculate(sheetId, address, formula.Text);
                if (result is not null)
                    return result.Type switch
                    {
                        ExcelCellType.String => (result.RawValue, S.CellValues.String),
                        ExcelCellType.Number => (BrowserFormula.Display(result), S.CellValues.Number),
                        ExcelCellType.Boolean => (result.RawValue, S.CellValues.Boolean),
                        ExcelCellType.Error => (result.RawValue, S.CellValues.Error),
                        _ => (null, null)
                    };
                if (workbook.CalculationIncomplete)
                    return (null, null);
            }
            return ReadChartCell(cell, shared);
        };
    }

    private static void DeleteChart(WorksheetPart sheet, S.Worksheet worksheet, string? id, string? title)
    {
        var (part, drawing, match, _) = FindChart(sheet, worksheet, id, title);

        match.Anchor.Remove();
        part.DeletePart(match.Relationship);
        SavePart(part, drawing);
    }

    private static (DrawingsPart Part, XElement Drawing, ChartFrame Match, XElement Body) FindChart(
        WorksheetPart sheet, S.Worksheet worksheet, string? id, string? title)
    {
        if (id is null)
            title = ReadTitle(title);
        else if (id.Length is 0 or > 400)
            throw BrowserWorkbook.InputError("Choose a chart on this worksheet.");
        var (part, drawing) = ReadDrawing(sheet, worksheet);
        if (part is null || drawing.Elements().Skip(BrowserWorkbookCharts.MaxAnchorsPerDrawing).Any())
            throw BrowserWorkbook.InputError("Choose a chart in a supported worksheet drawing.");

        var roots = new Dictionary<ChartPart, XElement>();
        XElement ReadChartPart(ChartPart chartPart)
        {
            if (!roots.TryGetValue(chartPart, out var root))
            {
                if (roots.Count == BrowserWorkbookCharts.MaxDistinctChartParts)
                    throw new InvalidDataException("The worksheet drawing has too many chart parts.");
                roots.Add(chartPart, root = ReadPart(chartPart, C + "chartSpace"));
            }
            return root;
        }

        var matches = ChartFrames(part, drawing).Where(frame => id is not null
            ? ChartIdentifier(part, frame.Reference) == id
            : string.Equals(BrowserWorkbookCharts.ReadTitle(ReadChartPart(frame.Part).Element(C + "chart")?
                .Element(C + "title")?.Element(C + "tx"))?.Trim(), title, StringComparison.OrdinalIgnoreCase))
            .Take(2).ToArray();
        if (matches is not [var match])
            throw BrowserWorkbook.InputError(id is null
                ? "Choose a chart with a unique title on this worksheet."
                : "This chart is missing or its drawing identifier is duplicated.");

        var chart = ReadChartPart(match.Part);
        if (EditableChartId(part, drawing, match.Anchor, match.Reference, match.Part) is null ||
            BrowserWorkbookCharts.EditableChartBody(chart) is not { } body)
            throw BrowserWorkbook.InputError("Choose an unlocked, supported chart with an unshared two-cell anchor and no linked title.");
        return (part, drawing, match, body);
    }

    private static string ReadTitle(string? title)
    {
        if (title is null || title.Trim() is not { Length: > 0 and <= BrowserWorkbookCharts.MaxLabel } cleaned)
            throw BrowserWorkbook.InputError("Enter a chart title of up to 120 characters.");
        try
        {
            return XmlConvert.VerifyXmlChars(cleaned);
        }
        catch (XmlException error)
        {
            throw BrowserWorkbook.InputError("The chart title contains invalid characters.", error);
        }
    }

    private static (DrawingsPart? Part, XElement Root) ReadDrawing(WorksheetPart sheet, S.Worksheet worksheet)
    {
        var references = worksheet.Descendants<S.Drawing>().Take(2).ToArray();
        if (references.Length == 0 && sheet.DrawingsPart is null)
            return (null, new XElement(Xdr + "wsDr", new XAttribute(XNamespace.Xmlns + "xdr", Xdr),
                new XAttribute(XNamespace.Xmlns + "a", A), new XAttribute(XNamespace.Xmlns + "r", R)));
        if (references is not [var reference] || reference.Parent != worksheet ||
            reference.Id?.Value is not { } id || !sheet.TryGetPartById(id, out var related) || related is not DrawingsPart drawing ||
            drawing.GetParentParts().Take(2).Count() != 1 || sheet.Parts.Count(pair => pair.OpenXmlPart == drawing) != 1)
            throw new InvalidDataException("The worksheet drawing relationship is missing or shared.");
        return (drawing, ReadPart(drawing, Xdr + "wsDr"));
    }

    private sealed record ChartFrame(XElement Anchor, XElement Reference, ChartPart Part, string Relationship);

    private static IEnumerable<ChartFrame> ChartFrames(DrawingsPart drawing, XElement root)
    {
        // Include nested references so an unsupported anchor cannot hide a duplicate title.
        foreach (var anchor in root.Elements())
        foreach (var reference in anchor.Descendants(C + "chart"))
        {
            if (reference.Attribute(R + "id")?.Value is not { } id ||
                !drawing.TryGetPartById(id, out var part) || part is not ChartPart chart)
                continue;
            yield return new(anchor, reference, chart, id);
        }
    }

    private static XElement ReadPart(OpenXmlPart part, XName expected)
    {
        try
        {
            using var reader = BrowserWorkbook.OpenPartReader(part, BrowserWorkbookCharts.MaxDrawingPartBytes);
            var root = XDocument.Load(reader, LoadOptions.PreserveWhitespace).Root;
            return root?.Name == expected ? root : throw new InvalidDataException("The worksheet drawing part has an unexpected root.");
        }
        catch (XmlException error)
        {
            throw new InvalidDataException("The worksheet drawing part is invalid or exceeds the browser's size limit.", error);
        }
    }

    private static void SavePart(OpenXmlPart part, XElement root)
    {
        using var buffer = new MemoryStream();
        root.Save(buffer, SaveOptions.DisableFormatting);
        if (buffer.Length > BrowserWorkbookCharts.MaxDrawingPartBytes)
            throw new InvalidDataException("The worksheet drawing part exceeds the browser's size limit.");
        buffer.Position = 0;
        part.FeedData(buffer);
    }

    private static Dictionary<CellAddress, S.Cell> ReadChartCells(S.Worksheet sheet, CellRange range)
    {
        var cells = new Dictionary<CellAddress, S.Cell>();
        var data = sheet.GetFirstChild<S.SheetData>() ?? throw new InvalidDataException("The worksheet data is missing.");
        var row = 0;
        foreach (var source in data.Elements<S.Row>())
        {
            row = source.RowIndex?.Value is { } index && index <= CellAddress.LastRow ? (int)index : row + 1;
            if (row > range.End.Row)
                break;
            if (row < range.Start.Row)
                continue;
            var column = 0;
            foreach (var cell in source.Elements<S.Cell>())
            {
                var address = cell.CellReference?.Value is { } reference
                    ? BrowserWorkbook.ParseRange(reference)?.Start ?? throw new InvalidDataException("The chart source contains an invalid cell reference.")
                    : new CellAddress(row, column + 1);
                column = address.Column;
                if (column > range.End.Column)
                    break;
                if (range.Contains(address) && !cells.TryAdd(address, cell))
                    throw new InvalidDataException("The chart source contains duplicate cells.");
            }
        }
        return cells;
    }

    private static (string? Value, S.CellValues? Type) ReadChartCell(S.Cell? cell, Lazy<S.SharedStringItem[]> shared)
    {
        var value = cell?.CellValue?.InnerText;
        var type = cell?.DataType?.Value;
        if (type == S.CellValues.SharedString)
        {
            if (!int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out var index) || index >= shared.Value.Length)
                throw new InvalidDataException("A chart label has an invalid shared string reference.");
            value = BrowserWorkbook.ReadRichText(shared.Value[index]);
        }
        else if (type == S.CellValues.InlineString)
            value = BrowserWorkbook.ReadRichText(cell!.InlineString);
        return (value, type);
    }

    private static string ChartLabel((string? Value, S.CellValues? Type) source)
    {
        var (value, type) = source;
        var label = type == S.CellValues.Boolean ? (value == "1" ? "TRUE" : "FALSE") : value ?? "";
        if (type == S.CellValues.Error || label.Length > BrowserWorkbookCharts.MaxLabel)
            throw BrowserWorkbook.InputError("Chart labels must contain up to 120 characters and cannot contain spreadsheet errors.");
        return label;
    }

    private static string? ChartNumber((string? Value, S.CellValues? Type) source)
    {
        var (raw, type) = source;
        if (type == S.CellValues.SharedString || type == S.CellValues.InlineString || type == S.CellValues.String)
        {
            if (ChartLabel(source).Length == 0)
                return null;
        }
        else if (string.IsNullOrEmpty(raw) && (type is null || type == S.CellValues.Number))
            return null;
        else if ((type is null || type == S.CellValues.Number) &&
            double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && Math.Abs(number) <= 1e100)
            return NumberText(number);
        throw BrowserWorkbook.InputError("Chart values must contain numbers or blanks.");
    }

    private static string Absolute(CellAddress address)
    {
        var text = address.ToString();
        var letters = text.Length - address.Row.ToString(CultureInfo.InvariantCulture).Length;
        return "$" + text[..letters] + "$" + text[letters..];
    }

    private static string ChartSheetReference(string sheet) =>
        "'" + sheet.Replace("'", "''", StringComparison.Ordinal) + "'!";

    private static XElement Reference(string type, string formula, string?[] values) =>
        new(C + (type + "Ref"), new XElement(C + "f", formula),
            new XElement(C + (type + "Cache"), type == "num" ? new XElement(C + "formatCode", "General") : null,
                Valued("ptCount", values.Length), ChartPoints(values)));

    private static IEnumerable<XElement?> ChartPoints(string?[] values) =>
        values.Select((value, index) => value is null ? null :
            new XElement(C + "pt", new XAttribute("idx", index), new XElement(C + "v", value)));

    private static XElement ChartXml(string type, string title, List<XElement> series)
    {
        const int categoryId = 1;
        const int valueId = 2;
        var line = type == "line";
        var pie = type == "pie";
        var horizontal = type == "bar";
        var body = pie ? new XElement(C + "pieChart", Valued("varyColors", 1), series) :
            new XElement(C + (line ? "lineChart" : "barChart"), line ? null : Valued("barDir", horizontal ? "bar" : "col"),
                Valued("grouping", line ? "standard" : "clustered"), series,
                Valued("axId", categoryId), Valued("axId", valueId));
        return new XElement(C + "chartSpace", new XAttribute(XNamespace.Xmlns + "c", C), new XAttribute(XNamespace.Xmlns + "a", A),
            new XElement(C + "chart",
                new XElement(C + "title", ChartTitleText(title), Valued("overlay", 0)),
                new XElement(C + "plotArea", new XElement(C + "layout"), body,
                    pie ? null : Axis(category: true, categoryId, valueId, horizontal),
                    pie ? null : Axis(category: false, valueId, categoryId, horizontal)),
                pie || series.Count > 1 ? ChartLegend() : null,
                Valued("plotVisOnly", 1), Valued("dispBlanksAs", "gap")));
    }

    private static XElement ChartTitleText(string title) =>
        new(C + "tx", new XElement(C + "rich", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"),
            new XElement(A + "p", new XElement(A + "r", new XElement(A + "t", title)))));

    private static XElement ChartLegend() =>
        new(C + "legend", Valued("legendPos", "b"), Valued("overlay", 0));

    private static XElement Axis(bool category, int id, int cross, bool horizontal) =>
        new(C + (category ? "catAx" : "valAx"), Valued("axId", id),
            new XElement(C + "scaling", Valued("orientation", horizontal && category ? "maxMin" : "minMax")),
            Valued("delete", 0), Valued("axPos", horizontal ? (category ? "l" : "b") : (category ? "b" : "l")),
            category ? null : new XElement(C + "majorGridlines"), Valued("tickLblPos", "nextTo"),
            Valued("crossAx", cross), Valued("crosses", "autoZero"),
            category ? Valued("lblAlgn", "ctr") : Valued("crossBetween", "between"));

    private static XElement Valued(string name, object value) => new(C + name, new XAttribute("val", value));

    private readonly record struct DrawingCell(int Row, int Column);

    private static (DrawingCell Start, DrawingCell End) ChartPosition(XElement drawing, CellRange source)
    {
        const int width = 6;
        const int height = 13;
        var grid = BrowserWorkbook.Grid.End;
        var column = Math.Min(source.End.Column + 1, grid.Column - width);
        var first = Math.Min(source.Start.Row - 1, grid.Row - height);
        var anchors = drawing.Elements(Xdr + "twoCellAnchor").Select(anchor =>
            (From: ReadMarker(anchor.Element(Xdr + "from")), To: ReadMarker(anchor.Element(Xdr + "to")))).ToArray();
        for (var row = first; row <= grid.Row - height; row++)
        {
            if (anchors.All(anchor => anchor.From.Column >= column + width || anchor.To.Column <= column ||
                anchor.From.Row >= row + height || anchor.To.Row <= row))
                return (new(row, column), new(row + height, column + width));
        }
        throw new InvalidDataException("No room remains for a chart at this selection.");

        static DrawingCell ReadMarker(XElement? marker)
        {
            if (!int.TryParse((string?)marker?.Element(Xdr + "row"), NumberStyles.None, CultureInfo.InvariantCulture, out var row) ||
                !int.TryParse((string?)marker?.Element(Xdr + "col"), NumberStyles.None, CultureInfo.InvariantCulture, out var column))
                throw new InvalidDataException("An existing object has an invalid drawing position.");
            return new(row, column);
        }
    }

    private static XElement ChartAnchor(string relationship, uint id, DrawingCell start, DrawingCell end) =>
        new(Xdr + "twoCellAnchor", Marker("from", start), Marker("to", end),
            new XElement(Xdr + "graphicFrame", new XAttribute("macro", ""),
                new XElement(Xdr + "nvGraphicFramePr", new XElement(Xdr + "cNvPr", new XAttribute("id", id),
                    new XAttribute("name", $"Chart {id}")), new XElement(Xdr + "cNvGraphicFramePr")),
                new XElement(Xdr + "xfrm", new XElement(A + "off", new XAttribute("x", 0), new XAttribute("y", 0)),
                    new XElement(A + "ext", new XAttribute("cx", 0), new XAttribute("cy", 0))),
                new XElement(A + "graphic", new XElement(A + "graphicData", new XAttribute("uri", C.NamespaceName),
                    new XElement(C + "chart", new XAttribute(R + "id", relationship))))),
            new XElement(Xdr + "clientData"));

    private static XElement Marker(string name, DrawingCell address) => new(Xdr + name,
        new XElement(Xdr + "col", address.Column), new XElement(Xdr + "colOff", 0),
        new XElement(Xdr + "row", address.Row), new XElement(Xdr + "rowOff", 0));
}
