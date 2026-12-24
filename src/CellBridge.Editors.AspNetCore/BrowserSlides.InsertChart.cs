using System.Text.Json.Serialization;
using System.Xml.Linq;
using CellBridge.Client;

namespace CellBridge.Editors.AspNetCore;

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
[JsonNumberHandling(JsonNumberHandling.Strict)]
internal sealed record BrowserSlideChartInsert([property: JsonRequired] string? Type,
    [property: JsonRequired] string? Title, [property: JsonRequired] string?[]? Categories,
    [property: JsonRequired] BrowserSlideChartInsertSeries?[]? Series);

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
[JsonNumberHandling(JsonNumberHandling.Strict)]
internal sealed record BrowserSlideChartInsertSeries([property: JsonRequired] string? Name,
    [property: JsonRequired] double[]? Values);

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const int MaxNewChartCategories = 50;
        private const string ChartWorksheetPath = "xl/worksheets/sheet1.xml";
        private const string ChartWorksheetReference = "Sheet1!";
        private static readonly string[] ChartAccentFallbacks =
            ["156B60", "934C38", "426B9F", "805A9C", "975F1D", "52772D"];

        private sealed record NewChartSeries(string Name, string[] Values);

        private void InsertChart(Slide slide, BrowserSlideEdit edit)
        {
            if (edit.SlideId != slide.Id ||
                edit is not { Chart: { } chart, Shape: null, X: null, Y: null, Width: null, Height: null,
                    Type: null, Text: null, Data: null, Color: null, Row: 0, Column: 0, Rows: 1, Columns: 1,
                    Target: null, ExtraProperties: null or { Count: 0 } })
                throw new InvalidDataException("Choose the current slide and send its chart data.");
            if (HasProtection(slide.Tree.Document!.Root!) || R.NamespaceName != ChartRelationshipPrefix.TrimEnd('/'))
                throw new InvalidDataException("Open this slide in PowerPoint to insert a chart.");
            if (chart is not { Type: "column" or "bar" or "line" or "pie", Title: { } title,
                    Categories: { Length: >= 1 and <= MaxNewChartCategories } categories,
                    Series: { Length: >= 1 and <= BrowserWorkbookCharts.MaxSeries } series } ||
                chart.Type == "pie" && series.Length != 1)
                throw new InvalidDataException("Use a supported chart type, 1 to 50 categories and 1 to 6 series. Pie charts require one series.");

            var labels = Array.ConvertAll(categories, RequireChartText);
            var data = Array.ConvertAll(series, item =>
            {
                if (item?.Values is not { } values || values.Length != labels.Length)
                    throw new InvalidDataException("Each chart series needs one value per category.");
                return new NewChartSeries(RequireChartText(item.Name), Array.ConvertAll(values, value =>
                    FormatChartEditNumber(value) ?? throw new InvalidDataException(
                        "Enter numbers Excel can store with up to 15 significant digits.")));
            });
            RequireChartText(title);
            EnsureChartProjectionCapacity(labels.Length * data.Length);

            // Validate existing relationship targets before allocating paths or relationship IDs.
            ReadChartIncomingLinks();
            var chartNumber = 1;
            var workbookNumber = 1;
            var chartPath = NextPart("charts/chart", ref chartNumber);
            var workbookPath = NextPart("embeddings/worksheet", ref workbookNumber, "xlsx");
            var workbookId = AddRelationship(chartPath, workbookPath, "package");
            var chartId = AddRelationship(slide.Path, chartPath, "chart");
            var shapeId = NextObjectId(slide);
            AppendObject(slide, NewChartFrame(shapeId, chartId));
            if (!UsesRelationshipOnce(slide.Tree.Document!.Root!, chartId))
                throw InvalidChartData();

            AddPart(chartPath, NewChartSpace(slide, chart.Type, title, labels, data, workbookId));
            AddContentType(chartPath, ChartContentType);
            _addedChartWorkbooks.Add((workbookPath, CreateChartWorkbook(labels, data)));
            AddContentType(workbookPath, EmbeddedWorkbookType);
        }

        private static string RequireChartText(string? value) =>
            IsEditableChartLabelText(value) ? value! : throw new InvalidDataException(
                $"Enter a title, category labels and series names on one line each, up to {BrowserWorkbookCharts.MaxLabel} characters.");

        private void EnsureChartProjectionCapacity(int points)
        {
            // Reserve room for the new chart without pushing an existing chart out of the preview.
            foreach (var slide in _slides)
                foreach (var frame in slide.Tree.Elements(P + "graphicFrame").Where(IsChartFrame))
                    ReadChartProjection(slide, frame);
            if (_remainingSlideCharts == 0 || _remainingSlideChartPoints < points ||
                _slideChartCaches.Count == BrowserWorkbookCharts.MaxDistinctChartParts)
                throw new InvalidDataException("The presentation has reached the browser's chart limit.");
        }

        private XElement NewChartFrame(uint id, string relationship)
        {
            var bounds = ValidateObjectBounds(new Bounds(_width / 8, _height / 8, _width * 0.75, _height * 0.75));
            return new XElement(P + "graphicFrame",
                new XElement(P + "nvGraphicFramePr", new XElement(P + "cNvPr",
                    new XAttribute("id", id), new XAttribute("name", FormattableString.Invariant($"Chart {id}"))),
                    new XElement(P + "cNvGraphicFramePr"), new XElement(P + "nvPr")),
                new XElement(P + "xfrm",
                    new XElement(A + "off", Emu("x", bounds.X), Emu("y", bounds.Y)),
                    new XElement(A + "ext", Emu("cx", bounds.Width), Emu("cy", bounds.Height))),
                new XElement(A + "graphic", new XElement(A + "graphicData",
                    new XAttribute("uri", SlideChartNamespace.NamespaceName),
                    new XElement(SlideChartNamespace + "chart", new XAttribute(R + "id", relationship)))));
        }

        private XElement NewChartSpace(Slide slide, string type, string title, string[] categories,
            NewChartSeries[] data, string workbookId)
        {
            const int categoryAxis = 1;
            const int valueAxis = 2;
            var c = SlideChartNamespace;
            var line = type == "line";
            var pie = type == "pie";
            var horizontal = type == "bar";
            var series = data.Select((item, index) =>
            {
                var column = (char)('B' + index);
                var accent = FormattableString.Invariant($"accent{index + 1}");
                var color = ResolveChartAccent(slide, accent) is not null
                    ? new XElement(A + "schemeClr", new XAttribute("val", accent))
                    : new XElement(A + "srgbClr", new XAttribute("val", ChartAccentFallbacks[index]));
                var fill = new XElement(A + "solidFill", color);
                return new XElement(c + "ser", NewChartValue("idx", index), NewChartValue("order", index),
                    new XElement(c + "tx", NewChartReference(false, $"${column}$1", [item.Name])),
                    pie ? null : new XElement(c + "spPr", line ? new XElement(A + "ln", fill) : fill),
                    line ? new XElement(c + "marker", NewChartValue("symbol", "circle")) : null,
                    new XElement(c + "cat", NewChartReference(false, ChartDataRange('A', categories.Length), categories)),
                    new XElement(c + "val", NewChartReference(true, ChartDataRange(column, categories.Length), item.Values)));
            });
            var body = pie ? new XElement(c + "pieChart", NewChartValue("varyColors", 1), series) :
                new XElement(c + (line ? "lineChart" : "barChart"),
                    line ? null : NewChartValue("barDir", horizontal ? "bar" : "col"),
                    NewChartValue("grouping", line ? "standard" : "clustered"), NewChartValue("varyColors", 0), series,
                    NewChartValue("axId", categoryAxis), NewChartValue("axId", valueAxis));
            var titleText = new XElement(c + "rich", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"),
                new XElement(A + "p", new XElement(A + "r", new XElement(A + "t", title))));
            return new XElement(c + "chartSpace", new XAttribute(XNamespace.Xmlns + "c", c),
                new XAttribute(XNamespace.Xmlns + "a", A), new XAttribute(XNamespace.Xmlns + "r", R),
                new XElement(c + "chart",
                    new XElement(c + "title", new XElement(c + "tx", titleText), NewChartValue("overlay", 0)),
                    new XElement(c + "plotArea", new XElement(c + "layout"), body,
                        pie ? null : NewChartAxis(true, categoryAxis, valueAxis, horizontal),
                        pie ? null : NewChartAxis(false, valueAxis, categoryAxis, horizontal)),
                    pie || data.Length > 1
                        ? new XElement(c + "legend", NewChartValue("legendPos", "b"), NewChartValue("overlay", 0)) : null,
                    NewChartValue("plotVisOnly", 1), NewChartValue("dispBlanksAs", "gap")),
                new XElement(c + "externalData", new XAttribute(R + "id", workbookId), NewChartValue("autoUpdate", 0)));
        }

        private static string ChartDataRange(char column, int count) =>
            count == 1 ? $"${column}$2" : FormattableString.Invariant($"${column}$2:${column}${count + 1}");

        private static XElement NewChartReference(bool numeric, string range, string[] values)
        {
            var c = SlideChartNamespace;
            var kind = numeric ? "num" : "str";
            return new XElement(c + (kind + "Ref"), new XElement(c + "f", ChartWorksheetReference + range),
                new XElement(c + (kind + "Cache"), numeric ? new XElement(c + "formatCode", "General") : null,
                    NewChartValue("ptCount", values.Length), values.Select((value, index) =>
                        new XElement(c + "pt", new XAttribute("idx", index), new XElement(c + "v", value)))));
        }

        private static XElement NewChartAxis(bool category, int id, int cross, bool horizontal)
        {
            var c = SlideChartNamespace;
            return new XElement(c + (category ? "catAx" : "valAx"), NewChartValue("axId", id),
                new XElement(c + "scaling", NewChartValue("orientation", horizontal && category ? "maxMin" : "minMax")),
                NewChartValue("delete", 0), NewChartValue("axPos", horizontal == category ? "l" : "b"),
                category ? null : new XElement(c + "majorGridlines"), NewChartValue("tickLblPos", "nextTo"),
                NewChartValue("crossAx", cross), NewChartValue("crosses", "autoZero"),
                category ? NewChartValue("lblAlgn", "ctr") : NewChartValue("crossBetween", "between"));
        }

        private static XElement NewChartValue(string name, object value) =>
            new(SlideChartNamespace + name, new XAttribute("val", value));

        private byte[] CreateChartWorkbook(string[] categories, NewChartSeries[] series)
        {
            var s = SheetNamespace;
            var data = new XElement(s + "sheetData",
                new XElement(s + "row", new XAttribute("r", 1), TextCell("A1", "Category"),
                    series.Select((item, index) => TextCell($"{(char)('B' + index)}1", item.Name))));
            for (var index = 0; index < categories.Length; index++)
            {
                var row = index + 2;
                data.Add(new XElement(s + "row", new XAttribute("r", row),
                    TextCell(FormattableString.Invariant($"A{row}"), categories[index]),
                    series.Select((item, column) => new XElement(s + "c",
                        new XAttribute("r", FormattableString.Invariant($"{(char)('B' + column)}{row}")),
                        new XElement(s + "v", item.Values[index])))));
            }

            var template = OfficeDocumentTemplates.CreateExcelWorkbook();
            _budget.Charge(template.Length);
            using var workbook = new RawOfficeZip(template, EmbeddedChartLimits.MaxExpandedBytes, _budget,
                EmbeddedChartLimits.MaxPartBytes, EmbeddedChartLimits.MaxEntries);
            var changes = new Dictionary<string, XDocument> { [ChartWorksheetPath] = new(new XElement(s + "worksheet", data)) };
            return workbook.Rewrite(changes, new HashSet<string>(), EmbeddedChartLimits, _budget);

            XElement TextCell(string address, string value)
            {
                var label = new XElement(s + "t");
                SetChartLabelText(label, value);
                return new XElement(s + "c", new XAttribute("r", address), new XAttribute("t", "inlineStr"),
                    new XElement(s + "is", label));
            }
        }
    }
}
