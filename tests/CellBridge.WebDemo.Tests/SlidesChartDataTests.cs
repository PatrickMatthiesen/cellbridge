using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesChartDataTests
{
    private const int ShapeId = 40;
    private const int SeriesId = 7;
    private const string OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string ChartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string WorkbookType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    private const string SheetPath = "xl/worksheets/sheet1.xml";
    private static readonly XNamespace C = ChartNamespace;
    private static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";

    [Fact]
    public void TransformsOnlyTheSelectedFrameAndPreservesChartData()
    {
        var fixture = CreateDeck(chartCount: 2);
        using var source = new MemoryStream(fixture.Bytes, writable: false);
        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>(
            """{"kind":"transform","slide":0,"shape":40,"x":-24,"y":36.5,"width":320,"height":150.25}""",
            JsonSerializerOptions.Web)!;
        using var edited = BrowserSlides.Author(source, edit);
        var before = Parts(fixture.Bytes);
        var after = Parts(edited.ToArray());
        AssertChangedParts(before, after, fixture.SlidePath);

        var expectedSlide = Xml(before[fixture.SlidePath]);
        var frame = Assert.Single(expectedSlide.Descendants(Presentation + "graphicFrame"), element =>
            (int?)element.Element(Presentation + "nvGraphicFramePr")?.Element(Presentation + "cNvPr")?.Attribute("id") == ShapeId);
        var transform = frame.Element(Presentation + "xfrm")!;
        transform.Element(Drawing + "off")!.SetAttributeValue("x", -304800);
        transform.Element(Drawing + "off")!.SetAttributeValue("y", 463550);
        transform.Element(Drawing + "ext")!.SetAttributeValue("cx", 4064000);
        transform.Element(Drawing + "ext")!.SetAttributeValue("cy", 1908175);
        Assert.True(XNode.DeepEquals(expectedSlide, Xml(after[fixture.SlidePath])));

        var slide = Assert.Single(BrowserSlides.Read(edited).Slides);
        var chart = Assert.Single(slide.Shapes, shape => shape.Id == ShapeId);
        Assert.Equal((-24d, 36.5d, 320d, 150.25d), (chart.X, chart.Y, chart.Width, chart.Height));
        Assert.Equal(new(true, true), chart.ChartTransform);
        Assert.Equal([3, SeriesId], Assert.IsType<int[]>(chart.ChartSeriesIds));
        Assert.Equal(0.95, chart.Chart!.Series[1].Values[1]);

        edited.Position = 0;
        using var unchanged = BrowserSlides.Author(edited, edit);
        Assert.Equal(edited.ToArray(), unchanged.ToArray());
    }

    [Fact]
    public void ChangesOnlyTheSelectedCachePointAndSourceCell()
    {
        var fixture = CreateDeck();
        using var source = new MemoryStream(fixture.Bytes.ToArray(), writable: false);
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        var shape = Assert.Single(slide.Shapes, shape => shape.Id == ShapeId);
        Assert.Equal([3, SeriesId], Assert.IsType<int[]>(shape.ChartSeriesIds));
        Assert.Equal(0.95, shape.Chart!.Series[1].Values[1]);

        source.Position = 0;
        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>(
            $$$"""{"kind":"chartPoint","slide":0,"shape":40,"chartPoint":{"slideId":{{{slide.SlideId}}},"series":7,"point":1,"expected":0.95,"value":0.956}}""",
            JsonSerializerOptions.Web)!;
        using var edited = BrowserSlides.Author(source, edit);
        Assert.Equal(fixture.Bytes, source.ToArray());
        VerifyUpdatedParts(fixture.Bytes, edited.ToArray(), fixture.ChartPath, fixture.WorkbookPath, SeriesId, 1, "C3");

        edited.Position = 0;
        var refreshed = Assert.Single(Assert.Single(BrowserSlides.Read(edited).Slides).Shapes,
            shape => shape.Id == ShapeId);
        Assert.Equal([3, SeriesId], Assert.IsType<int[]>(refreshed.ChartSeriesIds));
        Assert.Equal(0.956, refreshed.Chart!.Series[1].Values[1]);
        edited.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(edited, edit));
    }

    [Fact]
    public void AnUnchangedPointReturnsTheOriginalPackage()
    {
        var fixture = CreateDeck();
        using var source = new MemoryStream(fixture.Bytes.ToArray(), writable: false);
        using var edited = BrowserSlides.Author(source, Edit(fixture.SlideId, value: 0.95));
        Assert.Equal(fixture.Bytes, edited.ToArray());
    }

    [Fact]
    public void DuplicatesNativeChartsWithIndependentWorkbooks()
    {
        const int chartCount = 2;
        var fixture = CreateDeck(chartCount: chartCount);
        using var source = new MemoryStream(fixture.Bytes, writable: false);
        using var duplicated = BrowserSlides.Author(source, new("slideDuplicate", 0));
        var parts = Parts(duplicated.ToArray());
        var copiedCharts = new (string Chart, string Workbook)[chartCount];
        using (var graph = new MemoryStream(duplicated.ToArray(), writable: false))
        using (var presentation = PresentationDocument.Open(graph, false))
        {
            var slides = SlidesTestDeck.OrderedSlides(presentation);
            Assert.Equal(2, slides.Length);
            for (var index = 0; index < chartCount; index++)
            {
                var chart = Assert.IsType<ChartPart>(slides[0].GetPartById(ChartRelationship(index)));
                var copy = Assert.IsType<ChartPart>(slides[1].GetPartById(ChartRelationship(index)));
                var workbook = Assert.IsType<EmbeddedPackagePart>(chart.GetPartById("rIdData"));
                var copiedWorkbook = Assert.IsType<EmbeddedPackagePart>(copy.GetPartById("rIdData"));
                Assert.NotEqual(chart.Uri, copy.Uri);
                Assert.NotEqual(workbook.Uri, copiedWorkbook.Uri);

                var chartPath = copy.Uri.OriginalString.TrimStart('/');
                var workbookPath = copiedWorkbook.Uri.OriginalString.TrimStart('/');
                Assert.EndsWith(".xlsx", workbookPath);
                Assert.Equal(WorkbookType, copiedWorkbook.ContentType);
                Assert.True(XNode.DeepEquals(Xml(parts[chart.Uri.OriginalString.TrimStart('/')]).Root, Xml(parts[chartPath]).Root));
                Assert.Equal(parts[workbook.Uri.OriginalString.TrimStart('/')], parts[workbookPath]);
                copiedCharts[index] = (chartPath, workbookPath);
            }
        }

        var deck = BrowserSlides.Read(duplicated);
        Assert.Equal(fixture.SlideId, deck.Slides[0].SlideId);
        Assert.NotEqual(fixture.SlideId, deck.Slides[1].SlideId);
        for (var index = 0; index < chartCount; index++)
        {
            var original = Assert.Single(deck.Slides[0].Shapes, shape => shape.Id == ShapeId + index);
            var copy = Assert.Single(deck.Slides[1].Shapes, shape => shape.Id == ShapeId + index);
            Assert.Contains(SeriesId, copy.ChartSeriesIds!);
            Assert.Equal(original.Chart!.Series[1].Values, copy.Chart!.Series[1].Values);
        }

        duplicated.Position = 0;
        using var edited = BrowserSlides.Author(duplicated, Edit(deck.Slides[1].SlideId) with { Slide = 1 });
        VerifyUpdatedParts(duplicated.ToArray(), edited.ToArray(), copiedCharts[0].Chart, copiedCharts[0].Workbook, SeriesId, 1, "C3");

        using var editedOriginal = BrowserSlides.Author(edited, Edit(deck.Slides[0].SlideId, value: 0.957));
        VerifyUpdatedParts(edited.ToArray(), editedOriginal.ToArray(), fixture.ChartPath, fixture.WorkbookPath, SeriesId, 1, "C3",
            next: "0.957");
        var refreshed = BrowserSlides.Read(editedOriginal);
        Assert.Equal(0.957, Assert.Single(refreshed.Slides[0].Shapes, shape => shape.Id == ShapeId).Chart!.Series[1].Values[1]);
        Assert.Equal(0.956, Assert.Single(refreshed.Slides[1].Shapes, shape => shape.Id == ShapeId).Chart!.Series[1].Values[1]);
    }

    [Theory]
    [InlineData("external workbook")]
    [InlineData("external chart")]
    [InlineData("external OLE")]
    [InlineData("shared chart")]
    [InlineData("protected workbook")]
    public void RejectsUnsupportedChartLinksWhenDuplicating(string variation)
    {
        var fixture = CreateDeck(variation);
        using var source = new MemoryStream(fixture.Bytes.ToArray(), writable: false);
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(source, new("slideDuplicate", 0)));
        Assert.Equal(fixture.Bytes, source.ToArray());
    }

    [Fact]
    public void ChangesAndRestoresLargePointsWithTrailingZeroes()
    {
        var fixture = CreateDeck(savedPoint: "1000000000000000");
        using var source = new MemoryStream(fixture.Bytes, writable: false);
        using var edited = BrowserSlides.Author(source, Edit(fixture.SlideId, expected: 1e15, value: 2e15));
        VerifyUpdatedParts(fixture.Bytes, edited.ToArray(), fixture.ChartPath, fixture.WorkbookPath, SeriesId, 1, "C3",
            previous: "1000000000000000", next: "2E+15");

        using var restored = BrowserSlides.Author(edited, Edit(fixture.SlideId, expected: 2e15, value: 1e15));
        VerifyUpdatedParts(edited.ToArray(), restored.ToArray(), fixture.ChartPath, fixture.WorkbookPath, SeriesId, 1, "C3",
            previous: "2E+15", next: "1E+15");
        var chart = Assert.Single(Assert.Single(BrowserSlides.Read(restored).Slides).Shapes,
            shape => shape.Id == ShapeId).Chart!;
        Assert.Equal(1e15, chart.Series[1].Values[1]);
    }

    [Theory]
    [InlineData("0.9561234567890123", 0.9561234567890123)]
    [InlineData("5E-324", double.Epsilon)]
    public void RejectsOverwritingSavedPointsThatCannotBeRestored(string literal, double expected)
    {
        var fixture = CreateDeck(savedPoint: literal);
        using var source = new MemoryStream(fixture.Bytes, writable: false);
        var shape = Assert.Single(Assert.Single(BrowserSlides.Read(source).Slides).Shapes,
            shape => shape.Id == ShapeId);
        Assert.Equal(expected, shape.Chart!.Series[1].Values[1]);
        Assert.Contains(SeriesId, shape.ChartSeriesIds!);

        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(source, Edit(fixture.SlideId, expected: expected)));
        Assert.Equal(fixture.Bytes, source.ToArray());
    }

    [Theory]
    [InlineData("slide ID")]
    [InlineData("shape ID")]
    [InlineData("series order")]
    [InlineData("point index")]
    [InlineData("adjacent double")]
    [InlineData("too precise")]
    [InlineData("subnormal")]
    [InlineData("out of range")]
    [InlineData("infinity")]
    [InlineData("NaN")]
    [InlineData("mixed edit")]
    public void RejectsInvalidEditsWithoutChangingTheInput(string variation)
    {
        var fixture = CreateDeck();
        using var source = new MemoryStream(fixture.Bytes.ToArray(), writable: false);
        var edit = variation switch
        {
            "slide ID" => Edit(fixture.SlideId + 1),
            "shape ID" => Edit(fixture.SlideId) with { Shape = ShapeId + 1 },
            "series order" => Edit(fixture.SlideId, series: 1),
            "point index" => Edit(fixture.SlideId, point: 2),
            "adjacent double" => Edit(fixture.SlideId, expected: Math.BitIncrement(0.95)),
            "too precise" => Edit(fixture.SlideId, value: 0.9561234567890123),
            "subnormal" => Edit(fixture.SlideId, value: double.Epsilon),
            "out of range" => Edit(fixture.SlideId, value: Math.BitIncrement(1e100)),
            "infinity" => Edit(fixture.SlideId, value: double.PositiveInfinity),
            "NaN" => Edit(fixture.SlideId, value: double.NaN),
            _ => Edit(fixture.SlideId) with { X = 10 }
        };

        Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(source, edit));
        Assert.Equal(fixture.Bytes, source.ToArray());
    }

    [Theory]
    [InlineData("external workbook")]
    [InlineData("external reference")]
    [InlineData("shared chart")]
    [InlineData("shared workbook")]
    [InlineData("aliased worksheet")]
    [InlineData("overlapping values")]
    [InlineData("overlapping labels")]
    [InlineData("duplicate series")]
    [InlineData("malformed range")]
    [InlineData("stale workbook")]
    [InlineData("formula cell")]
    [InlineData("protected sheet")]
    [InlineData("protected workbook")]
    [InlineData("locked frame")]
    [InlineData("corrupt workbook")]
    public void ProjectsUnsupportedSourcesWithoutOfferingAnEdit(string variation)
    {
        var fixture = CreateDeck(variation);
        using var source = new MemoryStream(fixture.Bytes.ToArray(), writable: false);
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        var shape = Assert.Single(slide.Shapes, shape => shape.Id == ShapeId);
        Assert.NotNull(shape.Chart);
        Assert.Null(shape.ChartSeriesIds);

        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(source, Edit(fixture.SlideId)));
        Assert.Equal(fixture.Bytes, source.ToArray());
    }

    private static BrowserSlideEdit Edit(uint slideId, int series = SeriesId, int point = 1, double expected = 0.95,
        double value = 0.956) => new("chartPoint", 0, ShapeId, ChartPoint: new(slideId, series, point, expected, value));

    private static (byte[] Bytes, uint SlideId, string ChartPath, string WorkbookPath, string SlidePath) CreateDeck(
        string variation = "", string savedPoint = "0.95", int chartCount = 1)
    {
        using var package = new MemoryStream();
        package.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
        package.Position = 0;
        var document = PresentationDocument.Open(package, true);
        var workbookPath = "";
        uint slideId;
        var chartPath = "";
        string slidePath;
        using (document)
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            slidePath = slide.Uri.OriginalString.TrimStart('/');
            slideId = Assert.Single(document.PresentationPart!.Presentation!.SlideIdList!.Elements<P.SlideId>()).Id!.Value;
            var tree = slide.Slide!.CommonSlideData!.ShapeTree!;
            for (var index = 0; index < chartCount; index++)
            {
                var relationship = ChartRelationship(index);
                var chart = slide.AddNewPart<ChartPart>(relationship);
                using var chartXml = new MemoryStream(Encoding.UTF8.GetBytes(ChartXml(variation, savedPoint)));
                chart.FeedData(chartXml);
                tree.Append(ChartFrame(ShapeId + index, locked: variation == "locked frame", relationship: relationship));
                if (index == 0)
                    chartPath = chart.Uri.OriginalString.TrimStart('/');

                if (variation == "external workbook")
                    chart.AddExternalRelationship(OfficeRelationships + "/package", new Uri("https://example.invalid/data.xlsx"), "rIdData");
                else
                {
                    var workbook = chart.AddEmbeddedPackagePart(WorkbookType, "rIdData");
                    using var workbookBytes = new MemoryStream(Workbook(variation, savedPoint));
                    workbook.FeedData(workbookBytes);
                    if (index == 0)
                        workbookPath = workbook.Uri.OriginalString.TrimStart('/');
                    if (variation == "shared workbook")
                        slide.AddNewPart<ChartPart>().AddPart(workbook);
                }
            }

            if (variation == "shared chart")
                tree.Append(ChartFrame(ShapeId + 1, locked: false, relationship: ChartRelationship(0)));
            if (variation == "external chart")
                slide.AddExternalRelationship(OfficeRelationships + "/chart", new Uri("https://example.invalid/chart.xml"), "rIdExternal");
            if (variation == "external OLE")
                slide.AddExternalRelationship(OfficeRelationships + "/oleObject", new Uri("https://example.invalid/data.xlsx"), "rIdExternal");
            slide.Slide.Save();
        }

        return (package.ToArray(), slideId, chartPath, workbookPath, slidePath);
    }

    private static string ChartRelationship(int index) => FormattableString.Invariant($"rIdChart{index}");

    private static P.GraphicFrame ChartFrame(int id, bool locked, string relationship)
    {
        var locks = locked ? """<a:graphicFrameLocks noSelect="1"/>""" : "";
        return new($"""
            <p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                            xmlns:c="{ChartNamespace}" xmlns:r="{OfficeRelationships}">
              <p:nvGraphicFramePr><p:cNvPr id="{id}" name="Chart"/>
                <p:cNvGraphicFramePr>{locks}</p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>
              <p:xfrm><a:off x="0" y="0"/><a:ext cx="3657600" cy="2743200"/></p:xfrm>
              <a:graphic><a:graphicData uri="{ChartNamespace}"><c:chart r:id="{relationship}"/></a:graphicData></a:graphic>
            </p:graphicFrame>
            """);
    }

    private static string ChartXml(string variation, string savedPoint)
    {
        var actualRange = variation switch
        {
            "external reference" => "'[Other.xlsx]Plan data'!$C$2:$C$3",
            "overlapping values" => "'plan data'!$B$2:$B$3",
            "malformed range" => "'Plan data'!$C$2:$XFE$3",
            _ => "'Plan data'!$C$2:$C$3"
        };
        const string firstRange = "'Plan data'!$B$2:$B$3";
        var firstValues = variation == "overlapping values" ? ("0.924", "0.95") : ("0.96", "0.96");
        var categories = variation == "overlapping labels"
            ? $"""<c:cat>{NumericReference(firstRange, "0.96", "0.96")}</c:cat>"""
            : """
              <c:cat><c:strRef><c:f>'Plan data'!$A$2:$A$3</c:f><c:strCache><c:ptCount val="2"/>
                <c:pt idx="0"><c:v>Aug</c:v></c:pt><c:pt idx="1"><c:v>Sep</c:v></c:pt>
              </c:strCache></c:strRef></c:cat>
              """;
        return $"""
            <c:chartSpace xmlns:c="{ChartNamespace}" xmlns:r="{OfficeRelationships}">
              <c:chart><c:plotArea>
                <c:lineChart><c:grouping val="standard"/>
                  <c:ser><c:idx val="3"/><c:order val="0"/><c:tx><c:v>Target</c:v></c:tx>{categories}
                    <c:val>{NumericReference(firstRange, firstValues.Item1, firstValues.Item2)}</c:val></c:ser>
                  <c:ser><c:idx val="{(variation == "duplicate series" ? 3 : SeriesId)}"/><c:order val="1"/>
                    <c:tx><c:v>Actual</c:v></c:tx>{categories}
                    <c:val>{NumericReference(actualRange, "0.924", savedPoint)}</c:val></c:ser>
                  <c:axId val="1"/><c:axId val="2"/>
                </c:lineChart>
                <c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx>
                <c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx>
              </c:plotArea></c:chart><c:externalData r:id="rIdData"><c:autoUpdate val="0"/></c:externalData>
            </c:chartSpace>
            """;
    }

    private static string NumericReference(string range, string first, string second) => $"""
        <c:numRef><c:f>{range}</c:f><c:numCache><c:formatCode>0.0%</c:formatCode><c:ptCount val="2"/>
          <c:pt idx="0"><c:v>{first}</c:v></c:pt><c:pt idx="1"><c:v>{second}</c:v></c:pt>
        </c:numCache></c:numRef>
        """;

    private static byte[] Workbook(string variation, string savedPoint)
    {
        if (variation == "corrupt workbook")
            return [1, 2, 3];
        var duplicate = variation == "aliased worksheet"
            ? $"""<Relationship Id="alias" Type="{OfficeRelationships}/extended-properties" Target="xl/./worksheets/sheet1.xml"/>"""
            : "";
        var protection = variation == "protected workbook" ? """<workbookProtection lockStructure="1"/>""" : "";
        var sheetProtection = variation == "protected sheet" ? """<sheetProtection sheet="1"/>""" : "";
        var formula = variation == "formula cell" ? "<f>0.5+0.45</f>" : "";
        var saved = variation == "stale workbook" ? "0.950000000000001" : savedPoint;
        var target = variation == "overlapping values" ? ("0.924", "0.95") : ("0.96", "0.96");

        using var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            AddPart(zip, "[Content_Types].xml", $"""
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="{WorkbookType}.main+xml"/>
                  <Override PartName="/{SheetPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                </Types>
                """);
            AddPart(zip, "_rels/.rels", $"""
                <Relationships xmlns="{PackageRelationships}">
                  <Relationship Id="book" Target="xl/workbook.xml" Type="{OfficeRelationships}/officeDocument"/>{duplicate}
                </Relationships>
                """);
            AddPart(zip, "xl/_rels/workbook.xml.rels", $"""
                <Relationships xmlns="{PackageRelationships}">
                  <Relationship Id="data" Target="worksheets/sheet1.xml" Type="{OfficeRelationships}/worksheet"/>
                </Relationships>
                """);
            AddPart(zip, "xl/workbook.xml", $"""
                <workbook xmlns="{S}" xmlns:r="{OfficeRelationships}">{protection}
                  <sheets><sheet name="Plan data" sheetId="1" r:id="data"/></sheets>
                </workbook>
                """);
            AddPart(zip, SheetPath, $"""
                <worksheet xmlns="{S}"><sheetData>
                  <row r="2"><c r="A2" t="inlineStr"><is><t>Aug</t></is></c><c r="B2"><v>{target.Item1}</v></c><c r="C2"><v>0.924</v></c></row>
                  <row r="3"><c r="A3" t="inlineStr"><is><t>Sep</t></is></c><c r="B3"><v>{target.Item2}</v></c><c r="C3">{formula}<v>{saved}</v></c></row>
                </sheetData>{sheetProtection}</worksheet>
                """);
        }

        return stream.ToArray();
    }

    private static void AddPart(ZipArchive zip, string path, string xml)
    {
        using var writer = new StreamWriter(zip.CreateEntry(path).Open());
        writer.Write(xml);
    }

    private static void VerifyUpdatedParts(byte[] original, byte[] edited, string chartPath, string workbookPath,
        int seriesId, int point, string cell, string previous = "0.95", string next = "0.956")
    {
        var before = Parts(original);
        var after = Parts(edited);
        AssertChangedParts(before, after, chartPath, workbookPath);

        var beforeChart = Xml(before[chartPath]);
        var cached = beforeChart.Descendants(C + "ser").Single(item => (int?)item.Element(C + "idx")?.Attribute("val") == seriesId)
            .Element(C + "val")!.Descendants(C + "pt").Single(item => (int?)item.Attribute("idx") == point).Element(C + "v")!;
        Assert.Equal(previous, cached.Value);
        cached.Value = next;
        Assert.True(XNode.DeepEquals(beforeChart, Xml(after[chartPath])));

        var beforeBook = Parts(before[workbookPath]);
        var afterBook = Parts(after[workbookPath]);
        AssertChangedParts(beforeBook, afterBook, SheetPath);
        var beforeSheet = Xml(beforeBook[SheetPath]);
        var number = beforeSheet.Descendants(S + "c").Single(item => (string?)item.Attribute("r") == cell).Element(S + "v")!;
        Assert.Equal(previous, number.Value);
        number.Value = next;
        Assert.True(XNode.DeepEquals(beforeSheet, Xml(afterBook[SheetPath])));
    }

    private static XDocument Xml(byte[] bytes) => XDocument.Load(new MemoryStream(bytes));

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

    private static void AssertChangedParts(Dictionary<string, byte[]> before, Dictionary<string, byte[]> after, params string[] changed)
    {
        Assert.Equal(before.Keys.Order(), after.Keys.Order());
        Assert.Equal(changed.Order(), before.Keys.Where(path => !before[path].AsSpan().SequenceEqual(after[path])).Order());
    }
}
