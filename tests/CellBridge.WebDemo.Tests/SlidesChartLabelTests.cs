using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesChartLabelTests
{
    private const int ShapeId = 40;
    private const int FirstSeries = 3;
    private const int SecondSeries = 7;
    private const string ChartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string SpreadsheetType = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
    private const string SheetPath = "xl/worksheets/sheet1.xml";
    private const string StringsPath = "xl/sharedStrings.xml";
    private static readonly XNamespace C = ChartNamespace;
    private static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UpdatesEveryCacheForTheCategoryCellAndPreservesOtherSharedStringUsers(bool splitLineChart)
    {
        var fixture = CreateDeck(splitLineChart: splitLineChart);
        using var source = new MemoryStream(fixture.Bytes, writable: false);
        var shape = ReadChart(source);
        var permissions = Assert.IsType<BrowserSlideChartLabelEdits>(shape.ChartLabelEdits);
        Assert.Equal([FirstSeries, SecondSeries], permissions.SeriesNames);
        Assert.Equal(FirstSeries, permissions.CategorySeries);
        Assert.Equal([0, 1], permissions.CategoryPoints);

        const string replacement = " August & friends ";
        var edit = new BrowserSlideEdit("chartLabel", 0, ShapeId,
            ChartLabel: new(fixture.SlideId, SecondSeries, "Aug", replacement, Point: 0));
        using var edited = Author(source, edit);
        Assert.Equal(fixture.Bytes, source.ToArray());
        var before = Parts(fixture.Bytes);
        var after = Parts(edited.ToArray());
        AssertChangedParts(before, after, fixture.ChartPath, fixture.WorkbookPath);
        var chart = ReadXml(before[fixture.ChartPath]);
        var caches = chart.Descendants(C + "multiLvlStrCache").ToArray();
        Assert.Equal(2, caches.Length);
        foreach (var cache in caches)
            cache.Descendants(C + "pt").Single(item => (int?)item.Attribute("idx") == 0).Element(C + "v")!.Value = replacement;
        // The title also references A2.
        chart.Descendants(C + "title").Single().Descendants(C + "v").Single().Value = replacement;
        Assert.True(XNode.DeepEquals(chart, ReadXml(after[fixture.ChartPath])));

        var oldWorkbook = Parts(before[fixture.WorkbookPath]);
        var newWorkbook = Parts(after[fixture.WorkbookPath]);
        AssertChangedParts(oldWorkbook, newWorkbook, SheetPath, StringsPath);
        var sheet = ReadXml(oldWorkbook[SheetPath]);
        Cell(sheet, "A2").Element(S + "v")!.Value = "4";
        Assert.True(XNode.DeepEquals(sheet, ReadXml(newWorkbook[SheetPath])));
        var strings = ReadXml(oldWorkbook[StringsPath]);
        strings.Root!.SetAttributeValue("uniqueCount", 5);
        strings.Root.Add(new XElement(S + "si", new XElement(S + "t", new XAttribute(XNamespace.Xml + "space", "preserve"),
            replacement)));
        Assert.True(XNode.DeepEquals(strings, ReadXml(newWorkbook[StringsPath])));

        shape = ReadChart(edited);
        Assert.Equal([replacement, "Sep"], shape.Chart!.Labels);
        Assert.Equal(replacement, shape.Chart.Title);
        Assert.Equal(new double?[] { 0.924, 0.95 }, shape.Chart.Series[1].Values);
        Assert.Throws<InvalidDataException>(() => Author(edited, edit));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RenamesSeriesAndKeepsExistingNumericEditsAvailable(bool inline)
    {
        var fixture = CreateDeck(inlineName: inline);
        using var source = new MemoryStream(fixture.Bytes, writable: false);
        using var renamed = Author(source, new("chartLabel", 0, ShapeId,
            ChartLabel: new(fixture.SlideId, SecondSeries, "Actual", "Target")));
        var chart = ReadChart(renamed).Chart!;
        Assert.Equal("Target", chart.Series[0].Name);
        Assert.Equal("Target", chart.Series[1].Name);
        Assert.Equal(["Aug", "Sep"], chart.Labels);

        var original = Parts(fixture.Bytes);
        var edited = Parts(renamed.ToArray());
        var oldWorkbook = Parts(original[fixture.WorkbookPath]);
        var newWorkbook = Parts(edited[fixture.WorkbookPath]);
        AssertChangedParts(oldWorkbook, newWorkbook, SheetPath);
        var sheet = ReadXml(oldWorkbook[SheetPath]);
        var cell = Cell(sheet, "C1");
        cell.Descendants(S + (inline ? "t" : "v")).Single().Value = inline ? "Target" : "2";
        Assert.True(XNode.DeepEquals(sheet, ReadXml(newWorkbook[SheetPath])));

        using var numeric = Author(renamed, new("chartPoint", 0, ShapeId,
            ChartPoint: new(fixture.SlideId, SecondSeries, 1, 0.95, 0.956)));
        Assert.Equal(0.956, ReadChart(numeric).Chart!.Series[1].Values[1]);
        Assert.Equal("Target", ReadChart(numeric).Chart!.Series[1].Name);
    }

    [Fact]
    public void MakesPartialCategoryChangesAndLiteralNamesReadOnly()
    {
        var fixture = CreateDeck(separateCategories: true, literalName: true);
        using var source = new MemoryStream(fixture.Bytes, writable: false);
        var shape = ReadChart(source);
        Assert.Equal([FirstSeries, SecondSeries], Assert.IsType<int[]>(shape.ChartSeriesIds));
        var permissions = Assert.IsType<BrowserSlideChartLabelEdits>(shape.ChartLabelEdits);
        Assert.Equal([FirstSeries], permissions.SeriesNames);
        Assert.Null(permissions.CategorySeries);
        Assert.Empty(permissions.CategoryPoints);
        Assert.Throws<InvalidDataException>(() => Author(source, new("chartLabel", 0, ShapeId,
            ChartLabel: new(fixture.SlideId, SecondSeries, "Aug", "August", Point: 0))));
        Assert.Throws<InvalidDataException>(() => Author(source, new("chartLabel", 0, ShapeId,
            ChartLabel: new(fixture.SlideId, SecondSeries, "Actual", "Delivered"))));
        Assert.Equal(fixture.Bytes, source.ToArray());
    }

    [Fact]
    public void RejectsSharedStringEditingWhenAnUnrelatedCellUsesAnInvalidIndex()
    {
        var fixture = CreateDeck(invalidStringIndex: true);
        using var source = new MemoryStream(fixture.Bytes, writable: false);
        var shape = ReadChart(source);
        Assert.Equal([FirstSeries, SecondSeries], Assert.IsType<int[]>(shape.ChartSeriesIds));
        Assert.Null(shape.ChartLabelEdits);
        Assert.Throws<InvalidDataException>(() => Author(source, new("chartLabel", 0, ShapeId,
            ChartLabel: new(fixture.SlideId, FirstSeries, "Aug", "August", Point: 0))));
        Assert.Equal(fixture.Bytes, source.ToArray());
    }

    [Fact]
    public void RequiresMatchingSlideChartSourceAndSavedValue()
    {
        var fixture = CreateDeck();
        using var source = new MemoryStream(fixture.Bytes, writable: false);
        var command = new BrowserSlideChartLabel(fixture.SlideId, FirstSeries, "Target", "Forecast");
        var edit = new BrowserSlideEdit("chartLabel", 0, ShapeId, ChartLabel: command);
        using var same = Author(source, edit with { ChartLabel = command with { Text = "Target" } });
        Assert.Equal(fixture.Bytes, same.ToArray());
        foreach (var invalid in new[]
        {
            edit with { Shape = ShapeId + 1 },
            edit with { ChartLabel = command with { SlideId = fixture.SlideId + 1 } },
            edit with { ChartLabel = command with { Series = 0 } },
            edit with { ChartLabel = command with { Point = 2 } },
            edit with { ChartLabel = command with { Expected = "target" } },
            edit with { ChartLabel = command with { Text = new string('a', BrowserWorkbookCharts.MaxLabel + 1) } },
            edit with { ChartLabel = command with { Text = "   " } },
            edit with { ChartLabel = command with { Text = "Forecast\nactual" } },
            edit with { ChartLabel = command with { Text = "_x0041_" } },
            edit with { ChartLabel = command with { Text = "Forecast\uFFFF" } },
            edit with { Text = "Extra field" }
        })
            Assert.Throws<InvalidDataException>(() => Author(source, invalid));
        Assert.Equal(fixture.Bytes, source.ToArray());
    }

    [Theory]
    [InlineData("""{"slideId":256,"series":"3","expected":"Target","text":"Forecast"}""")]
    [InlineData("""{"slideId":256,"series":3,"point":"0","expected":"Aug","text":"August"}""")]
    [InlineData("""{"slideId":256,"series":3,"text":"Forecast"}""")]
    [InlineData("""{"slideId":256,"series":3,"expected":"Target","text":"Forecast","value":2}""")]
    public void RejectsMalformedLabelCommands(string json) =>
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserSlideChartLabel>(json, JsonSerializerOptions.Web));

    private static MemoryStream Author(MemoryStream source, BrowserSlideEdit edit)
    {
        source.Position = 0;
        return BrowserSlides.Author(source, edit);
    }

    private static BrowserShape ReadChart(MemoryStream source)
    {
        source.Position = 0;
        return Assert.Single(Assert.Single(BrowserSlides.Read(source).Slides).Shapes, shape => shape.Id == ShapeId);
    }

    private static (byte[] Bytes, uint SlideId, string ChartPath, string WorkbookPath) CreateDeck(bool splitLineChart = false,
        bool inlineName = false, bool separateCategories = false, bool literalName = false, bool invalidStringIndex = false)
    {
        using var stream = new MemoryStream();
        stream.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
        stream.Position = 0;
        uint slideId;
        string chartPath;
        string workbookPath;
        using (var document = PresentationDocument.Open(stream, true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            slideId = Assert.Single(document.PresentationPart!.Presentation!.SlideIdList!.Elements<P.SlideId>()).Id!.Value;
            var chart = slide.AddNewPart<ChartPart>("rIdChart");
            chartPath = chart.Uri.OriginalString.TrimStart('/');
            using var chartXml = new MemoryStream(Encoding.UTF8.GetBytes(ChartXml(splitLineChart, separateCategories, literalName)));
            chart.FeedData(chartXml);
            var workbook = chart.AddEmbeddedPackagePart(SpreadsheetType + "sheet", "rIdData");
            workbookPath = workbook.Uri.OriginalString.TrimStart('/');
            using var workbookBytes = Workbook(inlineName, invalidStringIndex);
            workbook.FeedData(workbookBytes);
            slide.Slide!.CommonSlideData!.ShapeTree!.Append(new P.GraphicFrame($"""
                <p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                    xmlns:c="{ChartNamespace}" xmlns:r="{OfficeRelationships}">
                  <p:nvGraphicFramePr><p:cNvPr id="{ShapeId}" name="Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
                  <p:xfrm><a:off x="0" y="0"/><a:ext cx="3657600" cy="2743200"/></p:xfrm>
                  <a:graphic><a:graphicData uri="{ChartNamespace}"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic>
                </p:graphicFrame>
                """));
            slide.Slide.Save();
        }
        return (stream.ToArray(), slideId, chartPath, workbookPath);
    }

    private static string ChartXml(bool split, bool separateCategories, bool literalName)
    {
        const string axes = """<c:axId val="1"/><c:axId val="2"/>""";
        var first = Series(FirstSeries, 0, "B", "A", TextReference("$B$1", "Target"), "0.96", "0.96");
        var second = Series(SecondSeries, 1, "C", separateCategories ? "D" : "A",
            literalName ? "<c:v>Actual</c:v>" : TextReference("$C$1", "Actual"), "0.924", "0.95");
        var bodies = split
            ? $"<c:lineChart>{first}{axes}</c:lineChart><c:lineChart>{second}{axes}</c:lineChart>"
            : $"""<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>{first}{second}{axes}</c:barChart>""";
        return $"""
            <c:chartSpace xmlns:c="{ChartNamespace}" xmlns:r="{OfficeRelationships}">
              <c:chart>
                <c:title><c:tx>{TextReference("$A$2", "Aug")}</c:tx></c:title>
                <c:plotArea>
                  {bodies}
                  <c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx>
                  <c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx>
                </c:plotArea>
              </c:chart>
              <c:externalData r:id="rIdData"><c:autoUpdate val="0"/></c:externalData>
            </c:chartSpace>
            """;

        static string Series(int id, int order, string values, string categories, string title, string first, string second) => $"""
            <c:ser><c:idx val="{id}"/><c:order val="{order}"/><c:tx>{title}</c:tx>
              <c:cat><c:multiLvlStrRef><c:f>Sheet1!${categories}$2:${categories}$3</c:f><c:multiLvlStrCache>
                <c:ptCount val="2"/><c:lvl><c:pt idx="0"><c:v>Aug</c:v></c:pt><c:pt idx="1"><c:v>Sep</c:v></c:pt></c:lvl>
              </c:multiLvlStrCache></c:multiLvlStrRef></c:cat>
              <c:val><c:numRef><c:f>Sheet1!${values}$2:${values}$3</c:f><c:numCache>
                <c:formatCode>0.0%</c:formatCode><c:ptCount val="2"/>
                <c:pt idx="0"><c:v>{first}</c:v></c:pt><c:pt idx="1"><c:v>{second}</c:v></c:pt>
              </c:numCache></c:numRef></c:val>
            </c:ser>
            """;

        static string TextReference(string cell, string text) => $"""
            <c:strRef><c:f>Sheet1!{cell}</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{text}</c:v></c:pt></c:strCache></c:strRef>
            """;
    }

    private static MemoryStream Workbook(bool inlineName, bool invalidStringIndex)
    {
        var stream = new MemoryStream();
        var actual = inlineName ? """<c r="C1" t="inlineStr"><is><t>Actual</t></is></c>""" : SharedCell("C1", 3);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            AddPart(zip, "[Content_Types].xml", $"""
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="{SpreadsheetType}sheet.main+xml"/>
                  <Override PartName="/{SheetPath}" ContentType="{SpreadsheetType}worksheet+xml"/>
                  <Override PartName="/{StringsPath}" ContentType="{SpreadsheetType}sharedStrings+xml"/>
                </Types>
                """);
            AddPart(zip, "_rels/.rels", $"""
                <Relationships xmlns="{PackageRelationships}">
                  <Relationship Id="book" Target="xl/workbook.xml" Type="{OfficeRelationships}/officeDocument"/>
                </Relationships>
                """);
            AddPart(zip, "xl/_rels/workbook.xml.rels", $"""
                <Relationships xmlns="{PackageRelationships}">
                  <Relationship Id="data" Target="worksheets/sheet1.xml" Type="{OfficeRelationships}/worksheet"/>
                  <Relationship Id="strings" Target="sharedStrings.xml" Type="{OfficeRelationships}/sharedStrings"/>
                </Relationships>
                """);
            AddPart(zip, "xl/workbook.xml", $"""
                <workbook xmlns="{S}" xmlns:r="{OfficeRelationships}">
                  <sheets><sheet name="Sheet1" sheetId="1" r:id="data"/></sheets>
                </workbook>
                """);
            AddPart(zip, SheetPath, $"""
                <worksheet xmlns="{S}"><sheetData>
                  <row r="1">{SharedCell("B1", 2)}{actual}{SharedCell("D1", invalidStringIndex ? 4 : 0)}</row>
                  <row r="2">{SharedCell("A2", 0)}<c r="B2"><v>0.96</v></c><c r="C2"><v>0.924</v></c>{SharedCell("D2", 0)}</row>
                  <row r="3">{SharedCell("A3", 1)}<c r="B3"><v>0.96</v></c><c r="C3"><v>0.95</v></c>{SharedCell("D3", 1)}</row>
                </sheetData></worksheet>
                """);
            AddPart(zip, StringsPath, $"""
                <sst xmlns="{S}" count="7" uniqueCount="4">
                  <si><t>Aug</t></si><si><t>Sep</t></si><si><t>Target</t></si><si><t>Actual</t></si>
                </sst>
                """);
        }
        stream.Position = 0;
        return stream;
    }

    private static string SharedCell(string address, int index) => $"""<c r="{address}" t="s"><v>{index}</v></c>""";

    private static void AddPart(ZipArchive zip, string path, string xml)
    {
        using var writer = new StreamWriter(zip.CreateEntry(path).Open());
        writer.Write(xml);
    }

    private static Dictionary<string, byte[]> Parts(byte[] bytes)
    {
        using var zip = new ZipArchive(new MemoryStream(bytes));
        return zip.Entries.ToDictionary(entry => entry.FullName, entry =>
        {
            using var input = entry.Open();
            using var output = new MemoryStream();
            input.CopyTo(output);
            return output.ToArray();
        });
    }

    private static XElement Cell(XDocument sheet, string address) =>
        sheet.Descendants(S + "c").Single(element => (string?)element.Attribute("r") == address);

    private static XDocument ReadXml(byte[] bytes) => XDocument.Load(new MemoryStream(bytes));

    private static void AssertChangedParts(Dictionary<string, byte[]> before, Dictionary<string, byte[]> after, params string[] changed)
    {
        Assert.Equal(before.Keys.Order(), after.Keys.Order());
        Assert.Equal(changed.Order(), before.Keys.Where(path => !before[path].AsSpan().SequenceEqual(after[path])).Order());
    }
}
