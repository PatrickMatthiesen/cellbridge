using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesChartSeriesTests
{
    private const int ShapeId = 40;
    private const string ChartId = "rIdChart";
    private const string WorkbookId = "rIdData";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string ChartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string DrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string WorkbookType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    private static readonly XNamespace Chart = ChartNamespace;
    private static readonly XNamespace Drawing = DrawingNamespace;

    [Fact]
    public void EditsTheSecondLineBodyInRenderedOrderAndPreservesThePackage()
    {
        using var source = Deck(line: true);
        var (slideId, shape) = Read(source);
        Assert.Equal([0, 1], shape.ChartSeriesEdits!.Colors);
        Assert.Equal([0, 1], shape.ChartSeriesEdits.Lines);
        Assert.Equal([3, 7], shape.ChartSeriesIds!);
        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>(
            $$$"""{"kind":"chartSeries","slide":0,"shape":40,"chartSeries":{"slideId":{{{slideId}}},"series":1,"color":"#4070a0","dashed":true,"markers":true}}""",
            JsonSerializerOptions.Web)!;

        using var result = Apply(source, edit);
        var (_, after) = Read(result);
        var updated = after.Chart!.Series[1];
        Assert.Equal(("Actual", "#4070A0", true, true), (updated.Name, updated.Color, updated.Dashed, updated.Markers));
        Assert.Equal(shape.Chart!.Series[1].Values, updated.Values);
        Assert.Equal(shape.Chart.Labels, after.Chart.Labels);

        var native = ValidateChart(result);
        var target = Assert.Single(native.Descendants(Chart + "ser"), item =>
            (int?)item.Element(Chart + "idx")?.Attribute("val") == 7);
        Assert.Equal(["idx", "order", "tx", "spPr", "marker", "dLbls", "cat", "val"],
            target.Elements().Select(item => item.Name.LocalName).ToArray());
        var line = target.Element(Chart + "spPr")!.Element(Drawing + "ln")!;
        Assert.Equal(["solidFill", "prstDash"], line.Elements().Select(item => item.Name.LocalName).ToArray());
        Assert.Equal("4070A0", (string?)line.Element(Drawing + "solidFill")?.Element(Drawing + "srgbClr")?.Attribute("val"));
        Assert.Equal("dash", (string?)line.Element(Drawing + "prstDash")?.Attribute("val"));
        Assert.Equal("circle", (string?)target.Element(Chart + "marker")?.Element(Chart + "symbol")?.Attribute("val"));

        target.Element(Chart + "spPr")!.Remove();
        target.Element(Chart + "marker")!.Remove();
        Assert.True(XNode.DeepEquals(ReadChartXml(source), native));
        AssertOnlyChartChanged(source, result);

        using var repeated = Apply(result, edit);
        Assert.Equal(result.ToArray(), repeated.ToArray());
    }

    [Fact]
    public void UpdatesExistingLineStyleAndRetainsMarkerSizeAndOutlineFormatting()
    {
        using var source = Deck(line: true);
        var (slideId, _) = Read(source);
        using var result = Apply(source, MakeEdit(slideId, new(slideId, 0, "#428056", Dashed: false, Markers: false)));
        var series = Read(result).Shape.Chart!.Series[0];
        Assert.Equal(("#428056", false, false), (series.Color, series.Dashed, series.Markers));

        var chart = ValidateChart(result);
        var first = chart.Descendants(Chart + "ser").First();
        var line = first.Element(Chart + "spPr")!.Element(Drawing + "ln")!;
        Assert.Equal("20320", (string?)line.Attribute("w"));
        Assert.NotNull(line.Element(Drawing + "round"));
        var marker = first.Element(Chart + "marker")!;
        Assert.Equal("none", (string?)marker.Element(Chart + "symbol")?.Attribute("val"));
        Assert.Equal("6", (string?)marker.Element(Chart + "size")?.Attribute("val"));
        Assert.NotNull(marker.Element(Chart + "spPr"));

        line.Element(Drawing + "solidFill")!.Element(Drawing + "srgbClr")!.SetAttributeValue("val", "8DA69B");
        line.Element(Drawing + "prstDash")!.SetAttributeValue("val", "dash");
        marker.Element(Chart + "symbol")!.SetAttributeValue("val", "square");
        Assert.True(XNode.DeepEquals(ReadChartXml(source), chart));
        AssertOnlyChartChanged(source, result);
    }

    [Fact]
    public void EditsImportedLineSeriesWithAnExistingMarkerAfterLabels()
    {
        using var source = Deck(line: true, variation: "imported lines");
        var (slideId, shape) = Read(source);
        Assert.Equal([0, 1], shape.ChartSeriesEdits!.Lines);
        using var result = Apply(source, MakeEdit(slideId, new(slideId, 1, Dashed: true, Markers: true)));
        var style = Read(result).Shape.Chart!.Series[1];
        Assert.True(style.Dashed);
        Assert.True(style.Markers);

        var chart = ReadChartXml(result);
        var series = chart.Descendants(Chart + "ser").Last();
        Assert.Equal(["idx", "order", "tx", "spPr", "invertIfNegative", "dLbls", "marker", "cat", "val"],
            series.Elements().Select(item => item.Name.LocalName).ToArray());
        series.Element(Chart + "spPr")!.Remove();
        series.Element(Chart + "marker")!.Element(Chart + "symbol")!.SetAttributeValue("val", "none");
        Assert.True(XNode.DeepEquals(ReadChartXml(source), chart));
        AssertOnlyChartChanged(source, result);
    }

    [Fact]
    public void ChangesTheColumnFillBeforeEffectsAndOffersOnlyColors()
    {
        using var source = Deck();
        var (slideId, shape) = Read(source);
        Assert.Equal([0, 1], shape.ChartSeriesEdits!.Colors);
        Assert.Empty(shape.ChartSeriesEdits.Lines);
        using var result = Apply(source, MakeEdit(slideId));
        Assert.Equal("#123ABC", Read(result).Shape.Chart!.Series[0].Color);
        var chart = ValidateChart(result);
        var properties = chart.Descendants(Chart + "ser").First().Element(Chart + "spPr")!;
        Assert.Equal(["solidFill", "effectLst"], properties.Elements().Select(item => item.Name.LocalName).ToArray());
        properties.Element(Drawing + "solidFill")!.Remove();
        Assert.True(XNode.DeepEquals(ReadChartXml(source), chart));
        AssertOnlyChartChanged(source, result);
    }

    [Theory]
    [InlineData("linked workbook")]
    [InlineData("protected workbook")]
    [InlineData("protected chart")]
    [InlineData("shared chart")]
    [InlineData("locked frame")]
    [InlineData("duplicate series")]
    [InlineData("duplicate fill")]
    public void RejectsReadOnlyOrAmbiguousSeries(string variation)
    {
        using var source = Deck(variation: variation);
        var (slideId, shape) = Read(source);
        Assert.NotNull(shape.Chart);
        Assert.DoesNotContain(0, shape.ChartSeriesEdits?.Colors ?? []);
        var bytes = source.ToArray();
        Assert.Throws<InvalidDataException>(() => Apply(source, MakeEdit(slideId)));
        Assert.Equal(bytes, source.ToArray());
    }

    [Fact]
    public void RejectsStaleAndMalformedCommands()
    {
        using var source = Deck();
        var (slideId, _) = Read(source);
        var edit = MakeEdit(slideId);
        var command = edit.ChartSeries!;
        BrowserSlideEdit[] invalid =
        [
            edit with { Slide = 1 },
            edit with { Shape = ShapeId + 1 },
            edit with { X = 100 },
            edit with { Kind = "transform" },
            edit with { ChartSeries = command with { SlideId = slideId + 1 } },
            edit with { ChartSeries = command with { Series = 2 } },
            edit with { ChartSeries = command with { Series = 7 } },
            edit with { ChartSeries = command with { Color = "#123" } },
            edit with { ChartSeries = command with { Color = null } },
            edit with { ChartSeries = command with { Dashed = true } },
            edit with { ChartSeries = command with { Markers = false } }
        ];
        var bytes = source.ToArray();
        foreach (var request in invalid)
            Assert.Throws<InvalidDataException>(() => Apply(source, request));
        Assert.Equal(bytes, source.ToArray());
    }

    [Theory]
    [InlineData("""{"slideId":256,"color":"#123ABC"}""")]
    [InlineData("""{"series":0,"color":"#123ABC"}""")]
    [InlineData("""{"slideId":256,"series":"0","color":"#123ABC"}""")]
    [InlineData("""{"slideId":256,"series":0,"markers":"true"}""")]
    [InlineData("""{"slideId":256,"series":0,"marker":"circle"}""")]
    public void RejectsMalformedJson(string command) =>
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserSlideChartSeriesEdit>(command, JsonSerializerOptions.Web));

    private static BrowserSlideEdit MakeEdit(uint slideId, BrowserSlideChartSeriesEdit? command = null) =>
        new("chartSeries", 0, ShapeId, ChartSeries: command ?? new(slideId, 0, "#123ABC"));

    private static MemoryStream Apply(MemoryStream source, BrowserSlideEdit edit)
    {
        source.Position = 0;
        return BrowserSlides.Author(source, edit);
    }

    private static (uint SlideId, BrowserShape Shape) Read(MemoryStream source)
    {
        source.Position = 0;
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        return (slide.SlideId, Assert.Single(slide.Shapes, shape => shape.Id == ShapeId));
    }

    private static ChartPart GetChart(PresentationDocument presentation) =>
        Assert.IsType<ChartPart>(Assert.Single(SlidesTestDeck.OrderedSlides(presentation)).GetPartById(ChartId));

    private static XDocument ValidateChart(MemoryStream source)
    {
        source.Position = 0;
        using var presentation = PresentationDocument.Open(source, false);
        var part = GetChart(presentation);
        var chart = Assert.IsType<C.ChartSpace>(part.ChartSpace);
        Assert.NotEmpty(chart.Descendants<C.SeriesText>());
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(part));
        using var xml = part.GetStream();
        return XDocument.Load(xml);
    }

    private static XDocument ReadChartXml(MemoryStream source)
    {
        source.Position = 0;
        using var presentation = PresentationDocument.Open(source, false);
        using var xml = GetChart(presentation).GetStream();
        return XDocument.Load(xml);
    }

    private static void AssertOnlyChartChanged(MemoryStream before, MemoryStream after)
    {
        after.Position = 0;
        string chartPath;
        using (var presentation = PresentationDocument.Open(after, false))
            chartPath = GetChart(presentation).Uri.OriginalString.TrimStart('/');
        var original = Parts(before);
        var edited = Parts(after);
        Assert.Equal(original.Keys.Order(), edited.Keys.Order());
        Assert.Equal([chartPath], original.Keys.Where(path => !original[path].SequenceEqual(edited[path])).ToArray());

        static Dictionary<string, byte[]> Parts(MemoryStream source)
        {
            source.Position = 0;
            using var zip = new ZipArchive(source, ZipArchiveMode.Read, leaveOpen: true);
            return zip.Entries.ToDictionary(entry => entry.FullName, entry =>
            {
                using var input = entry.Open();
                using var output = new MemoryStream();
                input.CopyTo(output);
                return output.ToArray();
            });
        }
    }

    private static MemoryStream Deck(bool line = false, string? variation = null)
    {
        var stream = new MemoryStream();
        stream.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
        stream.Position = 0;
        using var presentation = PresentationDocument.Open(stream, true);
        var slide = Assert.Single(SlidesTestDeck.OrderedSlides(presentation));
        var part = slide.AddNewPart<ChartPart>(ChartId);
        using var chart = new MemoryStream(Encoding.UTF8.GetBytes(ChartXml(line, variation)));
        part.FeedData(chart);

        if (variation == "linked workbook")
            part.AddExternalRelationship(Relationships + "/package", new Uri("https://example.invalid/data.xlsx"), WorkbookId);
        else
        {
            using var workbook = Workbook(variation == "protected workbook");
            part.AddEmbeddedPackagePart(WorkbookType, WorkbookId).FeedData(workbook);
        }

        var tree = slide.Slide!.CommonSlideData!.ShapeTree!;
        tree.Append(Frame(ShapeId, variation == "locked frame"));
        if (variation == "shared chart")
            tree.Append(Frame(ShapeId + 1, locked: false));
        slide.Slide.Save();
        return stream;
    }

    private static P.GraphicFrame Frame(int shape, bool locked)
    {
        var locks = locked ? """<a:graphicFrameLocks noDrilldown="1"/>""" : "";
        return new($"""
            <p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                xmlns:a="{DrawingNamespace}" xmlns:c="{ChartNamespace}" xmlns:r="{Relationships}">
              <p:nvGraphicFramePr><p:cNvPr id="{shape}" name="Chart"/>
                <p:cNvGraphicFramePr>{locks}</p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>
              <p:xfrm><a:off x="0" y="0"/><a:ext cx="3657600" cy="2743200"/></p:xfrm>
              <a:graphic><a:graphicData uri="{ChartNamespace}"><c:chart r:id="{ChartId}"/></a:graphicData></a:graphic>
            </p:graphicFrame>
            """);
    }

    private static string ChartXml(bool line, string? variation)
    {
        const string axes = """<c:axId val="1"/><c:axId val="2"/>""";
        var firstStyle = line ? """
            <c:spPr><a:ln w="20320"><a:solidFill><a:srgbClr val="8DA69B"/></a:solidFill>
              <a:prstDash val="dash"/><a:round/></a:ln><a:effectLst/></c:spPr>
            <c:marker><c:symbol val="square"/><c:size val="6"/>
              <c:spPr><a:solidFill><a:srgbClr val="8DA69B"/></a:solidFill></c:spPr></c:marker>
            """ : variation == "duplicate fill" ? """
            <c:spPr><a:solidFill><a:srgbClr val="8DA69B"/></a:solidFill><a:noFill/></c:spPr>
            """ : "<c:spPr><a:effectLst/></c:spPr>";
        var first = Series(3, 0, "Target", "B", 9, 8, firstStyle);
        var secondStyle = variation == "imported lines" ? """
            <c:invertIfNegative val="0"/><c:dLbls><c:showVal val="1"/></c:dLbls>
            <c:marker><c:symbol val="none"/><c:size val="6"/></c:marker>
            """ : line ? """<c:dLbls><c:showVal val="1"/></c:dLbls>""" : "";
        var second = Series(variation == "duplicate series" ? 3 : 7, 1, "Actual", "C", 6, 7, secondStyle);
        var bodies = line ? $"""
            <c:lineChart><c:grouping val="standard"/>{first}<c:marker val="1"/>{axes}</c:lineChart>
            <c:lineChart><c:grouping val="standard"/>{second}<c:marker val="0"/>{axes}</c:lineChart>
            """ : $"""<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>{first}{second}{axes}</c:barChart>""";
        var protection = variation == "protected chart" ? """<c:protection><c:formatting val="1"/></c:protection>""" : "";
        return $"""
            <c:chartSpace xmlns:c="{ChartNamespace}" xmlns:a="{DrawingNamespace}" xmlns:r="{Relationships}">
              {protection}
              <c:chart><c:plotArea>
                {bodies}
                <c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>
                <c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>
              </c:plotArea><c:legend><c:legendPos val="b"/></c:legend></c:chart>
              <c:externalData r:id="{WorkbookId}"><c:autoUpdate val="0"/></c:externalData>
            </c:chartSpace>
            """;

        static string Series(int id, int order, string name, string column, int first, int second, string style) => $"""
            <c:ser><c:idx val="{id}"/><c:order val="{order}"/><c:tx><c:v>{name}</c:v></c:tx>{style}
              <c:cat><c:strRef><c:f>Sheet1!$A$1:$A$2</c:f><c:strCache><c:ptCount val="2"/>
                <c:pt idx="0"><c:v>Aug</c:v></c:pt><c:pt idx="1"><c:v>Sep</c:v></c:pt>
              </c:strCache></c:strRef></c:cat>
              <c:val><c:numRef><c:f>Sheet1!${column}$1:${column}$2</c:f><c:numCache>
                <c:formatCode>0</c:formatCode><c:ptCount val="2"/>
                <c:pt idx="0"><c:v>{first}</c:v></c:pt><c:pt idx="1"><c:v>{second}</c:v></c:pt>
              </c:numCache></c:numRef></c:val>
            </c:ser>
            """;
    }

    private static MemoryStream Workbook(bool locked)
    {
        const string sheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string packageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
        var protection = locked ? """<workbookProtection lockStructure="1"/>""" : "";
        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            AddPart("[Content_Types].xml", $"""
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="{WorkbookType}.main+xml"/>
                  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                </Types>
                """);
            AddPart("_rels/.rels", $"""
                <Relationships xmlns="{packageRelationships}">
                  <Relationship Id="book" Target="xl/workbook.xml" Type="{Relationships}/officeDocument"/>
                </Relationships>
                """);
            AddPart("xl/_rels/workbook.xml.rels", $"""
                <Relationships xmlns="{packageRelationships}">
                  <Relationship Id="data" Target="worksheets/sheet1.xml" Type="{Relationships}/worksheet"/>
                </Relationships>
                """);
            AddPart("xl/workbook.xml", $"""
                <workbook xmlns="{sheet}" xmlns:r="{Relationships}">
                  {protection}<sheets><sheet name="Sheet1" sheetId="1" r:id="data"/></sheets>
                </workbook>
                """);
            AddPart("xl/worksheets/sheet1.xml", $"""
                <worksheet xmlns="{sheet}"><sheetData>
                  <row r="1"><c r="A1" t="inlineStr"><is><t>Aug</t></is></c><c r="B1"><v>9</v></c><c r="C1"><v>6</v></c></row>
                  <row r="2"><c r="A2" t="inlineStr"><is><t>Sep</t></is></c><c r="B2"><v>8</v></c><c r="C2"><v>7</v></c></row>
                </sheetData></worksheet>
                """);

            void AddPart(string path, string xml)
            {
                using var writer = new StreamWriter(zip.CreateEntry(path).Open());
                writer.Write(xml);
            }
        }
        stream.Position = 0;
        return stream;
    }
}
