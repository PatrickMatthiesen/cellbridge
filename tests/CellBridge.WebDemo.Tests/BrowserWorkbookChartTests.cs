using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookChartTests
{
    private const string DrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    private const string ArtNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string ChartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string RelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private static IReadOnlyDictionary<string, BrowserWorkbookChart[]> ReadSavedCharts(byte[] bytes)
    {
        using var input = new MemoryStream(bytes, writable: false);
        return BrowserWorkbook.Read(input).Where(sheet => sheet.Charts is { Length: > 0 })
            .ToDictionary(sheet => sheet.Name, sheet => Array.ConvertAll(sheet.Charts!, chart => chart.Saved ?? chart));
    }

    [Fact]
    public void ReadsSavedChartPointsAndTwoCellOffsets()
    {
        var charts = ReadSavedCharts(Workbook());
        var chart = Assert.Single(charts["Dashboard"]);

        Assert.Equal("line", chart.Kind);
        Assert.Equal(new BrowserWorkbookChartAnchor(3, 1, 2, 1), chart.Start);
        Assert.Equal(new BrowserWorkbookChartAnchor(10, 7, 0, 0), chart.End);
        Assert.Equal(new[] { "May", "Jun", "Jul" }, chart.Labels);
        var series = Assert.Single(chart.Series);
        Assert.Equal("Saved series", series.Name);
        Assert.Equal(new double?[] { .75, null, .25 }, series.Values);
        Assert.Equal("#00756B", series.Color);
        Assert.True(series.Dashed);
        Assert.True(series.Markers);
        Assert.True(chart.Legend);
        Assert.Equal("0%", chart.Format);
        Assert.Equal(0d, chart.Minimum);
        Assert.Equal(1d, chart.Maximum);
        Assert.Equal(.25, chart.MajorUnit);
        Assert.True(chart.UsesSavedData);
    }

    [Theory]
    [InlineData(true, 3, "bar")]
    [InlineData(false, 129, null)]
    public void BoundsCachePointsAndUsesTheHorizontalBarAxis(bool bar, int pointCount, string? kind)
    {
        var charts = ReadSavedCharts(Workbook(bar, pointCount: pointCount));
        if (kind is null)
        {
            Assert.Empty(charts);
            return;
        }

        var chart = Assert.Single(charts["Dashboard"]);
        Assert.Equal(kind, chart.Kind);
        Assert.True(chart.ReverseCategories);
        Assert.Equal(new[] { "North", "West", "East" }, chart.Labels);
        Assert.Equal("#00756B", Assert.Single(chart.Series).Color);
    }

    [Fact]
    public void IgnoresExternalChartPartsAndChartsWithoutSavedPoints()
    {
        Assert.Empty(ReadSavedCharts(Workbook(external: true)));
        Assert.Empty(ReadSavedCharts(Workbook(includeCache: false)));
    }

    [Fact]
    public void RefreshesValuesAndLabelsFromProjectedSheets()
    {
        var xml = ChartXml(false, 3, true)
            .Replace("Dashboard!$A$1:$A$3", "'DATA O''Brien!'!$B$2:$D$2", StringComparison.Ordinal)
            .Replace("<c:numLit>", "<c:numRef><c:f>Dashboard!$S$2:$S$4</c:f><c:numCache>", StringComparison.Ordinal)
            .Replace("</c:numLit>", "</c:numCache></c:numRef>", StringComparison.Ordinal)
            .Replace("<c:tx><c:v>Saved series</c:v></c:tx>", $"""
                <c:tx>{TextReference("'Data O''Brien!'!$A$1", "Saved series")}</c:tx>
                """, StringComparison.Ordinal)
            .Replace("<c:plotArea>", $"""
                <c:title><c:tx>{TextReference("Dashboard!$A$1", "Saved title")}</c:tx></c:title><c:plotArea>
                """, StringComparison.Ordinal);
        var dashboard = Dashboard(xml, new("A1", "Current title", null, false, RawType: "string"),
            Number("S2", "44712"), Number("S3", "44742"), Number("S4", "44773"));
        var data = dashboard with
        {
            Name = "Data O'Brien!", Charts = null,
            Cells = [
                new("A1", "Current series", null, false, RawType: "string"),
                Number("B2", "0.5"),
                new("D2", "0.875", "=7/8", false, true, "formula", ResultType: "number")
            ]
        };

        var refreshed = BrowserWorkbookCharts.Refresh([dashboard, data]);
        var chart = Assert.Single(refreshed[0].Charts!);

        Assert.False(chart.UsesSavedData);
        Assert.Equal("Current title", chart.Title);
        Assert.Equal(["Jun", "Jul", "Aug"], chart.Labels);
        Assert.Equal("Current series", Assert.Single(chart.Series).Name);
        Assert.Equal(new double?[] { .5, null, .875 }, chart.Series[0].Values);
        Assert.Equal(.75, dashboard.Charts![0].Series[0].Values[0]);
        Assert.Same(data, refreshed[1]);

        var json = System.Text.Json.JsonSerializer.Serialize(chart, System.Text.Json.JsonSerializerOptions.Web);
        Assert.Contains("\"usesSavedData\":false", json);
        Assert.DoesNotContain("Dashboard!", json);
        Assert.DoesNotContain("sources", json);
    }

    [Theory]
    [InlineData("Hidden!$A$1:$A$3")]
    [InlineData("'[External.xlsx]Dashboard'!$A$1:$A$3")]
    [InlineData("Dashboard:Hidden!$A$1:$A$3")]
    [InlineData("WorkbookName")]
    [InlineData("Dashboard!$A$9999:$A$10001")]
    [InlineData("Dashboard!$A$1:$A$2")]
    [InlineData("Dashboard!$A$1:$A$129")]
    [InlineData("Dashboard!$A$1:$B$3")]
    public void KeepsSavedValuesForUnsupportedOrUnavailableRanges(string reference)
    {
        var xml = ChartXml(false, 3, true).Replace("Dashboard!$A$1:$A$3", reference, StringComparison.Ordinal);
        var sheet = Dashboard(xml, Number("A1", "0.5"), Number("A2", "0.6"), Number("A3", "0.7"));

        var chart = Assert.Single(Assert.Single(BrowserWorkbookCharts.Refresh([sheet])).Charts!);

        Assert.True(chart.UsesSavedData);
        Assert.Equal(new double?[] { .75, null, .25 }, Assert.Single(chart.Series).Values);
    }

    [Theory]
    [InlineData("=OTHER()", "formula", "number", false)]
    [InlineData(null, "formula", "number", false)]
    [InlineData(null, "string", null, false)]
    [InlineData(null, "boolean", null, false)]
    [InlineData("=OTHER()", "formula", "text", true)]
    public void KeepsEverySavedSeriesWhenOneSourceCannotResolve(string? formula, string rawType, string? resultType,
        bool calculated)
    {
        var xml = ChartXml(false, 3, true);
        var second = xml[xml.IndexOf("<c:ser>", StringComparison.Ordinal)..xml.IndexOf("</c:ser>", StringComparison.Ordinal)]
            .Replace("Dashboard!$A$1:$A$3", "$B$1:$B$3", StringComparison.Ordinal);
        xml = xml.Replace("</c:ser>", $"</c:ser>{second}</c:ser>", StringComparison.Ordinal);
        var source = new BrowserCell("B1", "1", formula, false, calculated, rawType, ResultType: resultType);
        var sheet = Dashboard(xml, Number("A1", "0.5"), Number("A2", "0.6"), Number("A3", "0.7"), source);

        var chart = Assert.Single(Assert.Single(BrowserWorkbookCharts.Refresh([sheet])).Charts!);

        Assert.True(chart.UsesSavedData);
        Assert.Equal(2, chart.Series.Length);
        Assert.All(chart.Series, series => Assert.Equal(new double?[] { .75, null, .25 }, series.Values));

        sheet = sheet with { Cells = [.. sheet.Cells[..3], Number("B1", "0.875")] };
        var live = Assert.Single(BrowserWorkbookCharts.Refresh([sheet]));
        Assert.False(live.Charts![0].UsesSavedData);
        Assert.Equal(new double?[] { .5, .6, .7 }, live.Charts[0].Series[0].Values);
        Assert.Equal(new double?[] { .875, null, null }, live.Charts[0].Series[1].Values);

        var stale = Assert.Single(BrowserWorkbookCharts.Refresh([live with { Cells = [.. sheet.Cells[..3], source] }]));
        Assert.True(stale.Charts![0].UsesSavedData);
        Assert.Equal(new double?[] { .75, null, .25 }, stale.Charts[0].Series[0].Values);
    }

    [Fact]
    public void RefreshesNumbersAndMarksSavedCategoryLabels()
    {
        var xml = ChartXml(true, 3, true)
            .Replace("<c:strLit>", "<c:strRef><c:f>Hidden!$B$1:$B$3</c:f><c:strCache>", StringComparison.Ordinal)
            .Replace("</c:strLit>", "</c:strCache></c:strRef>", StringComparison.Ordinal);
        var sheet = Dashboard(xml, Number("A1", "0.5"),
            new("A2", "", "=IF(FALSE,2,\"\")", false, true, "formula", ResultType: "text"), Number("A3", "0.7"));

        var chart = Assert.Single(Assert.Single(BrowserWorkbookCharts.Refresh([sheet])).Charts!);

        Assert.True(chart.UsesSavedData);
        Assert.Equal(["North", "West", "East"], chart.Labels);
        Assert.Equal(new double?[] { .5, null, .7 }, Assert.Single(chart.Series).Values);
    }

    [Fact]
    public void ReadRefreshesFormulaChartAfterInputEdit()
    {
        var data = new SheetData(
            new Row(new Cell(new CellFormula("B1/2"), new CellValue("0.75")) { CellReference = "A1" },
                new Cell(new CellValue("1")) { CellReference = "B1" }) { RowIndex = 1u },
            new Row(new Cell(new CellValue("0.2")) { CellReference = "A3" }) { RowIndex = 3u });
        using var workbook = new MemoryStream(Workbook(data: data));
        var before = Assert.Single(Assert.Single(BrowserWorkbook.Read(workbook)).Charts!);

        workbook.Position = 0;
        using var edited = BrowserWorkbook.Apply(workbook, [new("Dashboard", "B1", "0.5")]);
        var after = Assert.Single(Assert.Single(BrowserWorkbook.Read(edited)).Charts!);

        Assert.False(before.UsesSavedData);
        Assert.False(after.UsesSavedData);
        Assert.Equal(new double?[] { .5, null, .2 }, Assert.Single(before.Series).Values);
        Assert.Equal(new double?[] { .25, null, .2 }, Assert.Single(after.Series).Values);
        Assert.Equal(new double?[] { .25, null, .2 },
            ReadSavedCharts(edited.ToArray())["Dashboard"][0].Series[0].Values);
    }

    [Fact]
    public void RetriesBudgetInterruptedFormulaBeforeProjectingChartValues()
    {
        const string total = "SUM(Inputs!G1:G2)";
        // Each dependency scans 54,000 cells. Together they exceed one cell's allowance.
        const string dependency = "SUMPRODUCT(A1:F9000)";
        var data = new SheetData(new Row(
            new Cell(new CellFormula(total)) { CellReference = "A1" }) { RowIndex = 1u });
        var inputs = new SheetData(
            new Row(new Cell(new CellValue("0.25")) { CellReference = "A1" },
                new Cell(new CellFormula(dependency)) { CellReference = "G1" }) { RowIndex = 1u },
            new Row(new Cell(new CellFormula(dependency)) { CellReference = "G2" }) { RowIndex = 2u });
        using var workbook = new MemoryStream(Workbook(data: data, inputs: inputs));

        Verify(BrowserWorkbook.Read(workbook), "0.5", .5);

        BrowserChange[] changes = [new("Inputs", "A1", "0.375")];
        workbook.Position = 0;
        Verify(BrowserWorkbook.Preview(workbook, changes), "0.75", .75);

        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        Verify(BrowserWorkbook.Read(saved), "0.75", .75);

        static void Verify(BrowserSheet[] sheets, string expected, double chartPoint)
        {
            var dashboard = sheets.Single(sheet => sheet.Name == "Dashboard");
            var cell = Assert.Single(dashboard.Cells, cell => cell.Address == "A1");
            Assert.Equal(expected, cell.Value);
            Assert.Equal("=" + total, cell.Formula);
            Assert.Equal("number", cell.ResultType);
            Assert.True(cell.Calculated);
            Assert.False(cell.ReadOnly);
            var chart = Assert.Single(dashboard.Charts!);
            Assert.False(chart.UsesSavedData);
            Assert.Equal(chartPoint, Assert.Single(chart.Series).Values[0]);
        }
    }

    [Fact]
    public void ReadsAndSavesChartValuesCalculatedFromNamesAndTableColumns()
    {
        var data = new SheetData(new Row(
            new Cell(new CellFormula("SUM(Measurements[Reading])/Scale"), new CellValue("0.75")) { CellReference = "A1" },
            new Cell(new CellValue("8")) { CellReference = "B1" }) { RowIndex = 1u });
        var inputs = new SheetData(
            new Row(new Cell(new CellValue("Reading")) { CellReference = "A1", DataType = CellValues.String }) { RowIndex = 1u },
            new Row(new Cell(new CellValue("4")) { CellReference = "A2" }) { RowIndex = 2u });
        using var workbook = new MemoryStream(Workbook(data: data, inputs: inputs, withTable: true));

        var before = Assert.Single(BrowserWorkbook.Read(workbook)[0].Charts!);
        Assert.False(before.UsesSavedData);
        Assert.Equal(new double?[] { .5, null, null }, Assert.Single(before.Series).Values);

        workbook.Position = 0;
        using var edited = BrowserWorkbook.Apply(workbook, [new("Dashboard", "B1", "16")]);
        var after = Assert.Single(ReadSavedCharts(edited.ToArray())["Dashboard"]);
        Assert.Equal(new double?[] { .25, null, null }, Assert.Single(after.Series).Values);
    }

    [Theory]
    [InlineData("[External.xlsx]Inputs!$A$1:$A$3")]
    [InlineData("Missing!$A$1:$A$3")]
    [InlineData("Dashboard!$H$1:$H$2")]
    public void SavePreservesTheChartWhenAnotherSeriesCannotBeResolved(string reference)
    {
        var xml = ChartXml(false, 3, true);
        var second = xml[xml.IndexOf("<c:ser>", StringComparison.Ordinal)..xml.IndexOf("</c:ser>", StringComparison.Ordinal)]
            .Replace("Dashboard!$A$1:$A$3", reference, StringComparison.Ordinal);
        xml = xml.Replace("</c:ser>", $"</c:ser>{second}</c:ser>", StringComparison.Ordinal);
        using var workbook = new MemoryStream(Workbook(chartXml: xml));

        using var edited = BrowserWorkbook.Apply(workbook, [new("Dashboard", "A1", "0.5")]);

        Assert.Equal(ChartMarkup(workbook), ChartMarkup(edited));
        Assert.Equal("0.5", BrowserWorkbook.Read(edited)[0].Cells.Single(cell => cell.Address == "A1").Value);
    }

    [Fact]
    public void SaveUpdatesSparseCacheAndPreservesChartMarkupOutsideNumericPoints()
    {
        var xml = ChartXml(false, 3, true).Replace("</c:numCache>",
            """<c:extLst><c:ext uri="test"><test:data xmlns:test="urn:test"/></c:ext></c:extLst></c:numCache>""",
            StringComparison.Ordinal);
        using var workbook = new MemoryStream(Workbook(chartXml: xml));
        using var cleared = BrowserWorkbook.Apply(workbook, [new("Dashboard", "A1", "")]);
        using var refilled = BrowserWorkbook.Apply(cleared, [new("Dashboard", "A2", "0.125")]);

        Assert.Equal(new double?[] { null, .125, null },
            ReadSavedCharts(refilled.ToArray())["Dashboard"][0].Series[0].Values);
        var chart = XDocument.Parse(ChartMarkup(refilled));
        var original = XDocument.Parse(ChartMarkup(workbook));
        XNamespace ns = ChartNamespace;
        var cache = Assert.Single(chart.Descendants(ns + "numCache"));
        Assert.Equal("3", (string?)cache.Element(ns + "ptCount")?.Attribute("val"));
        cache.Elements(ns + "pt").Remove();
        Assert.Single(original.Descendants(ns + "numCache")).Elements(ns + "pt").Remove();
        Assert.True(XNode.DeepEquals(original, chart));
    }

    [Fact]
    public void PreviewMatchesSavedChartWithValuesOnAnotherSheet()
    {
        var data = new SheetData(
            new Row(new Cell(new CellFormula("B1/2"), new CellValue("0.75")) { CellReference = "A1" },
                new Cell(new CellValue("1")) { CellReference = "B1" }) { RowIndex = 1u },
            new Row(new Cell(new CellValue("0.2")) { CellReference = "A3" }) { RowIndex = 3u });
        var xml = ChartXml(false, 3, true).Replace("Dashboard!$A$1:$A$3", "Inputs!$A$1:$A$3", StringComparison.Ordinal);
        using var workbook = new MemoryStream(Workbook(chartXml: xml, inputs: data));
        BrowserChange[] changes =
        [
            new("Dashboard", "B1", "4"),
            new("Dashboard", "B2", "0.2"),
            new("Inputs", "B1", "0.5"),
            new("Inputs", "A1", "=IFERROR(SUM(Inputs!B1:B2)/Dashboard!B1,0)", Formula: true),
            new("Inputs", "A2", "=0.1+Dashboard!B2", Formula: true)
        ];

        var preview = BrowserWorkbook.Preview(workbook, changes);
        workbook.Position = 0;
        using var edited = BrowserWorkbook.Apply(workbook, changes);
        var saved = BrowserWorkbook.Read(edited);

        var previewChart = Assert.Single(preview[0].Charts!);
        var savedChart = Assert.Single(saved[0].Charts!);
        Assert.False(previewChart.UsesSavedData);
        Assert.Equal(savedChart.UsesSavedData, previewChart.UsesSavedData);
        Assert.Equal(savedChart.Labels, previewChart.Labels);
        var values = Assert.Single(previewChart.Series).Values;
        Assert.Equal(new double?[] { .125, .3, .2 }, values);
        Assert.Equal(Assert.Single(savedChart.Series).Values, values);
        Assert.Equal(values, ReadSavedCharts(edited.ToArray())["Dashboard"][0].Series[0].Values);
    }

    private static string ChartMarkup(MemoryStream workbook)
    {
        using var input = new MemoryStream(workbook.ToArray());
        using var document = SpreadsheetDocument.Open(input, false);
        var sheet = Assert.Single(document.WorkbookPart!.WorksheetParts, sheet => sheet.DrawingsPart is not null);
        var part = Assert.Single(sheet.DrawingsPart!.ChartParts);
        using var reader = new StreamReader(part.GetStream());
        return reader.ReadToEnd();
    }

    [Fact]
    public void FormattingOnlySavePreservesTheChartCache()
    {
        using var workbook = new MemoryStream(Workbook());

        using var edited = BrowserWorkbook.Apply(workbook,
            [new("Dashboard", "A1", "", Format: new(Bold: true), FormatOnly: true)]);

        Assert.Equal(ChartMarkup(workbook), ChartMarkup(edited));
        Assert.True(BrowserWorkbook.Read(edited)[0].Cells.Single(cell => cell.Address == "A1").Format?.Bold);
    }

    private static BrowserCell Number(string address, string value) => new(address, value, null, false, RawType: "number");

    private static string TextReference(string formula, string cache) => $"""
        <c:strRef><c:f>{formula}</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{cache}</c:v></c:pt></c:strCache></c:strRef>
        """;

    private static BrowserSheet Dashboard(string chartXml, params BrowserCell[] cells)
    {
        var bytes = Workbook(chartXml: chartXml);
        var charts = ReadSavedCharts(bytes);
        using var stream = new MemoryStream(bytes);
        var sheet = Assert.Single(BrowserWorkbook.Read(stream));
        return sheet with { Cells = cells, Charts = charts["Dashboard"] };
    }

    private static byte[] Workbook(bool bar = false, int pointCount = 3, bool external = false, bool includeCache = true,
        string? chartXml = null, SheetData? data = null, SheetData? inputs = null, bool withTable = false)
    {
        using var output = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(output, DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            var sheet = book.AddNewPart<WorksheetPart>();
            var drawing = sheet.AddNewPart<DrawingsPart>();
            book.Workbook = new Workbook(new WorkbookProperties { Date1904 = true }, new Sheets(new Sheet
            {
                Id = book.GetIdOfPart(sheet),
                Name = "Dashboard",
                SheetId = 1u
            }));
            if (inputs is not null)
            {
                var part = book.AddNewPart<WorksheetPart>();
                part.Worksheet = new Worksheet(inputs);
                book.Workbook.Sheets!.Append(new Sheet { Id = book.GetIdOfPart(part), Name = "Inputs", SheetId = 2u });
                if (withTable)
                {
                    book.Workbook.Append(new DefinedNames(new DefinedName("Dashboard!$B$1") { Name = "Scale" }));
                    var table = part.AddNewPart<TableDefinitionPart>();
                    table.Table = new Table(new TableColumns(new TableColumn { Id = 1u, Name = "Reading" }))
                    {
                        Id = 1u, Name = "Measurements", DisplayName = "Measurements", Reference = "A1:A2"
                    };
                    part.Worksheet.Append(new TableParts(new TablePart { Id = part.GetIdOfPart(table) }));
                }
            }
            data ??= new SheetData(new Row(new Cell(new CellValue("8")) { CellReference = "A1" }) { RowIndex = 1u });
            sheet.Worksheet = new Worksheet(data, new Drawing { Id = sheet.GetIdOfPart(drawing) });
            const string chartId = "rId1";
            if (external)
                drawing.AddExternalRelationship(RelationshipNamespace + "/chart", new Uri("https://example.invalid/chart.xml"), chartId);
            else
                Write(drawing.AddNewPart<ChartPart>(chartId), chartXml ?? ChartXml(bar, pointCount, includeCache));

            Write(drawing, $"""
                <xdr:wsDr xmlns:xdr="{DrawingNamespace}" xmlns:a="{ArtNamespace}" xmlns:c="{ChartNamespace}" xmlns:r="{RelationshipNamespace}">
                  <xdr:twoCellAnchor>
                    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>19050</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>9525</xdr:rowOff></xdr:from>
                    <xdr:to><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
                    <xdr:graphicFrame><a:graphic><a:graphicData uri="{ChartNamespace}"><c:chart r:id="{chartId}"/></a:graphicData></a:graphic></xdr:graphicFrame>
                    <xdr:clientData/>
                  </xdr:twoCellAnchor>
                </xdr:wsDr>
                """);
        }
        return output.ToArray();
    }

    private static string ChartXml(bool bar, int pointCount, bool includeCache)
    {
        var categoryCache = bar
            ? """
              <c:strLit><c:ptCount val="3"/><c:pt idx="0"><c:v>North</c:v></c:pt>
                <c:pt idx="1"><c:v>West</c:v></c:pt><c:pt idx="2"><c:v>East</c:v></c:pt></c:strLit>
              """
            : """
              <c:numLit><c:ptCount val="3"/><c:pt idx="2"><c:v>44742</c:v></c:pt>
                <c:pt idx="0"><c:v>44681</c:v></c:pt><c:pt idx="1"><c:v>44712</c:v></c:pt></c:numLit>
              """;
        var valueCache = includeCache ? $"""
              <c:numCache><c:ptCount val="{pointCount}"/><c:pt idx="2"><c:v>0.25</c:v></c:pt>
                <c:pt idx="0"><c:v>0.75</c:v></c:pt></c:numCache>
              """ : "";
        var color = "<a:solidFill><a:srgbClr val=\"00756B\"/></a:solidFill>";
        var style = bar ? color : $"<a:ln>{color}<a:prstDash val=\"dash\"/></a:ln>";
        var axis = bar
            ? "<c:catAx><c:scaling><c:orientation val=\"maxMin\"/></c:scaling></c:catAx>"
            : "<c:dateAx><c:numFmt formatCode=\"mmm\"/></c:dateAx>";
        var type = bar ? "barChart" : "lineChart";
        var barDirection = bar ? "<c:barDir val=\"bar\"/>" : "";
        return $"""
            <c:chartSpace xmlns:c="{ChartNamespace}" xmlns:a="{ArtNamespace}">
              <c:chart>
                <c:plotArea>
                  <c:{type}>{barDirection}<c:ser>
                    <c:tx><c:v>Saved series</c:v></c:tx><c:spPr>{style}</c:spPr>
                    <c:marker><c:symbol val="circle"/></c:marker><c:cat>{categoryCache}</c:cat>
                    <c:val><c:numRef><c:f>Dashboard!$A$1:$A$3</c:f>{valueCache}</c:numRef></c:val>
                  </c:ser></c:{type}>
                  {axis}
                  <c:valAx><c:scaling><c:min val="0"/><c:max val="1"/></c:scaling><c:numFmt formatCode="0%"/><c:majorUnit val="0.25"/></c:valAx>
                </c:plotArea>
                <c:legend/>
              </c:chart>
            </c:chartSpace>
            """;
    }

    private static void Write(OpenXmlPart part, string text)
    {
        using var input = new MemoryStream(Encoding.UTF8.GetBytes(text));
        part.FeedData(input);
    }
}
