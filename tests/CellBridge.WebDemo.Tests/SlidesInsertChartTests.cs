using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.Editors.AspNetCore;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesInsertChartTests
{
    private static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    [Theory]
    [InlineData("column")]
    [InlineData("bar")]
    [InlineData("line")]
    [InlineData("pie")]
    public void InsertsAValidNativeChartWithEditableData(string type)
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        var deck = Read(source);
        var slideId = Assert.Single(deck.Slides).SlideId;
        var command = Insert(slideId, type);
        var json = JsonSerializer.Serialize(command.Chart, JsonSerializerOptions.Web);
        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>(
            $$"""{"kind":"insertChart","slide":0,"slideId":{{slideId}},"chart":{{json}}}""", JsonSerializerOptions.Web)!;
        using var saved = Edit(source, edit);

        var projected = ChartShape(saved);
        Assert.Equal(type, projected.Chart!.Kind);
        Assert.Equal("Revenue & expenses", projected.Chart.Title);
        Assert.Equal(["2025", "R&D"], projected.Chart.Labels);
        Assert.Equal("Actual", projected.Chart.Series[0].Name);
        Assert.Equal([1.25, 4], projected.Chart.Series[0].Values);
        Assert.Equal(type == "pie" ? [0] : new[] { 0, 1 }, projected.ChartSeriesIds);
        Assert.Equal(projected.ChartSeriesIds, projected.ChartLabelEdits!.SeriesNames);
        Assert.Equal(0, projected.ChartLabelEdits.CategorySeries);
        Assert.Equal([0, 1], projected.ChartLabelEdits.CategoryPoints);
        Assert.Equal(new(true, true), projected.ChartTransform);
        Assert.True(projected.CanDeleteChart);
        Assert.Equal(deck.Width / 2, projected.X + projected.Width / 2, 4);
        Assert.Equal(deck.Height / 2, projected.Y + projected.Height / 2, 4);
        Assert.InRange(projected.Width, 0.7 * deck.Width, 0.8 * deck.Width);
        Assert.InRange(projected.Height, 0.7 * deck.Height, 0.8 * deck.Height);
        if (type != "pie")
        {
            Assert.Equal("#4f81bd", projected.Chart.Series[0].Color);
            Assert.Equal([0, 1], projected.ChartSeriesEdits!.Colors);
        }

        using var document = Open(saved);
        Validate(document);
        var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
        SlidesTestDeck.AssertOriginalSlide(slide, "Original title");
        var chart = Assert.Single(slide.ChartParts);
        var xml = Xml(chart);
        var workbook = Workbook(chart, xml);
        Assert.EndsWith(".xlsx", workbook.Uri.OriginalString);
        Assert.Equal("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", workbook.ContentType);
        Assert.Equal("0", (string?)xml.Root!.Element(C + "externalData")?.Element(C + "autoUpdate")?.Attribute("val"));
        Assert.Equal(["Sheet1!$B$1", "Sheet1!$A$2:$A$3", "Sheet1!$B$2:$B$3"],
            xml.Descendants(C + "ser").First().Descendants(C + "f").Select(element => element.Value));
        if (type != "pie")
        {
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            Assert.Equal(["accent1", "accent2"], xml.Descendants(a + "schemeClr")
                .Select(element => (string?)element.Attribute("val")));
        }

        var sheet = WorkbookSheet(workbook);
        Assert.Equal("Actual", CellText(sheet, "B1"));
        Assert.Equal("R&D", CellText(sheet, "A3"));
        Assert.Equal("1.25", Cell(sheet, "B2").Element(S + "v")!.Value);
        Assert.Empty(sheet.Descendants(S + "f"));
        var originalParts = Parts(source);
        var savedParts = Parts(saved);
        var slidePath = slide.Uri.OriginalString.TrimStart('/');
        var slideRelationshipsPath = slidePath.Insert(slidePath.LastIndexOf('/') + 1, "_rels/") + ".rels";
        foreach (var (path, bytes) in originalParts)
            if (path != "[Content_Types].xml" && path != slidePath && path != slideRelationshipsPath)
                Assert.Equal(bytes, savedParts[path]);
        Assert.Equal(3, savedParts.Count - originalParts.Count);
    }

    [Fact]
    public void EditsSavedPointsAndSharedCategoryCachesAndWorkbookLabels()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        var slideId = Assert.Single(Read(source).Slides).SlideId;
        using var inserted = Edit(source, Insert(slideId, "line"));
        var id = ChartShape(inserted).Id;
        using var point = Edit(inserted, new("chartPoint", 0, id, ChartPoint: new(slideId, 1, 0, 2, -3.75)));
        using var label = Edit(point, new("chartLabel", 0, id, ChartLabel: new(slideId, 0, "R&D", " Services ", Point: 1)));
        using var series = Edit(label, new("chartLabel", 0, id, ChartLabel: new(slideId, 1, "Target", "Forecast")));
        using var styled = Edit(series, new("chartSeries", 0, id, ChartSeries: new(slideId, 1, Dashed: true, Markers: false)));

        var shape = ChartShape(styled);
        Assert.Equal(-3.75, shape.Chart!.Series[1].Values[0]);
        Assert.Equal(["2025", " Services "], shape.Chart.Labels);
        Assert.Equal("Forecast", shape.Chart.Series[1].Name);
        Assert.True(shape.Chart.Series[1].Dashed);
        Assert.False(shape.Chart.Series[1].Markers);
        Assert.Equal(ChartShape(inserted).Chart!.Series[1].Color, shape.Chart.Series[1].Color);
        using var document = Open(styled);
        Validate(document);
        var chart = Assert.Single(Assert.Single(SlidesTestDeck.OrderedSlides(document)).ChartParts);
        var xml = Xml(chart);
        Assert.Equal([" Services ", " Services "], xml.Descendants(C + "cat")
            .Select(category => category.Descendants(C + "v").Last().Value));
        Assert.Equal("-3.75", xml.Descendants(C + "val").Last().Descendants(C + "v").First().Value);
        var sheet = WorkbookSheet(Workbook(chart, xml));
        Assert.Equal("-3.75", Cell(sheet, "C2").Element(S + "v")!.Value);
        Assert.Equal(" Services ", CellText(sheet, "A3"));
        Assert.Equal("preserve", (string?)Cell(sheet, "A3").Descendants(S + "t").Single().Attribute(XNamespace.Xml + "space"));
        Assert.Equal("Forecast", CellText(sheet, "C1"));
    }

    [Fact]
    public void MovesDuplicatesAndDeletesAChartWithoutChangingTheCopy()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        var slideId = Assert.Single(Read(source).Slides).SlideId;
        using var inserted = Edit(source, Insert(slideId));
        var id = ChartShape(inserted).Id;
        using var moved = Edit(inserted, new("transform", 0, id, X: 4, Y: 15, Width: 340));
        Assert.Equal((4d, 15d, 340d), (ChartShape(moved).X, ChartShape(moved).Y, ChartShape(moved).Width));
        using var duplicate = Edit(moved, new("slideDuplicate", 0));
        var copySlideId = Read(duplicate).Slides[1].SlideId;
        using var edited = Edit(duplicate, new("chartPoint", 1, id, ChartPoint: new(copySlideId, 0, 0, 1.25, 12)));
        Assert.Equal(1.25, ChartShape(edited).Chart!.Series[0].Values[0]);
        Assert.Equal(12, ChartShape(edited, 1).Chart!.Series[0].Values[0]);

        using var deleted = Edit(edited, new("deleteObject", 0, id));
        Assert.DoesNotContain(Read(deleted).Slides[0].Shapes, shape => shape.Chart is not null);
        Assert.Equal(12, ChartShape(deleted, 1).Chart!.Series[0].Values[0]);
        var retained = Parts(deleted);
        Assert.Equal(3, Parts(edited).Count - retained.Count);
        using var before = Open(edited);
        var originalChart = Assert.Single(SlidesTestDeck.OrderedSlides(before)[0].ChartParts);
        var originalWorkbook = Workbook(originalChart, Xml(originalChart));
        Assert.DoesNotContain(originalChart.Uri.OriginalString.TrimStart('/'), retained.Keys);
        Assert.DoesNotContain(originalWorkbook.Uri.OriginalString.TrimStart('/'), retained.Keys);
        using var after = Open(deleted);
        Validate(after);
        var slides = SlidesTestDeck.OrderedSlides(after);
        Assert.Empty(slides[0].ChartParts);
        SlidesTestDeck.AssertOriginalSlide(slides[0], "Original title");
        var copy = Assert.Single(slides[1].ChartParts);
        Assert.Equal("12", Cell(WorkbookSheet(Workbook(copy, Xml(copy))), "B2").Element(S + "v")!.Value);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RefusesToDeleteAChartWithSharedPartsOrSlideReferences(bool referencedShape)
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        var slideId = Assert.Single(Read(source).Slides).SlideId;
        using var inserted = Edit(source, Insert(slideId));
        var id = ChartShape(inserted).Id;
        using var modified = new MemoryStream();
        modified.Write(inserted.ToArray());
        modified.Position = 0;
        using (var document = PresentationDocument.Open(modified, true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            if (referencedShape)
            {
                var tree = slide.Slide!.CommonSlideData!.ShapeTree!;
                tree.Append(new P.ConnectionShape($$"""
                    <p:cxnSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:nvCxnSpPr><p:cNvPr id="99" name="Connector"/>
                        <p:cNvCxnSpPr><a:stCxn id="{{id}}" idx="0"/></p:cNvCxnSpPr><p:nvPr/>
                      </p:nvCxnSpPr><p:spPr/>
                    </p:cxnSp>
                    """));
                slide.Slide.Save();
            }
            else
            {
                var chart = Assert.Single(slide.ChartParts);
                var chartXml = Xml(chart);
                var dataId = (string)chartXml.Root!.Element(C + "externalData")!.Attribute(R + "id")!;
                var copy = slide.AddNewPart<ChartPart>();
                using (var markup = chart.GetStream())
                    copy.FeedData(markup);
                copy.AddPart(Workbook(chart, chartXml), dataId);
            }
        }
        var bytes = modified.ToArray();
        Assert.False(ChartShape(modified).CanDeleteChart);
        Assert.Throws<InvalidDataException>(() => Edit(modified, new("deleteObject", 0, id)));
        Assert.Equal(bytes, modified.ToArray());
    }

    [Fact]
    public void AcceptsTheMaximumEditableMatrixAndOneCategory()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        var slideId = Assert.Single(Read(source).Slides).SlideId;
        var edit = Insert(slideId);
        var chart = edit.Chart! with
        {
            Categories = Enumerable.Range(1, 50).Select(index => $"Category {index}").ToArray(),
            Series = Enumerable.Range(1, 6).Select(index => new BrowserSlideChartInsertSeries(
                $"Series {index}", Enumerable.Repeat(1e100, 50).ToArray())).ToArray()
        };
        using var max = Edit(source, edit with { Chart = chart });
        var projected = ChartShape(max);
        Assert.Equal(50, projected.Chart!.Labels.Length);
        Assert.Equal(6, projected.Chart.Series.Length);
        Assert.Equal(1e100, projected.Chart.Series[^1].Values[^1]);
        Assert.Equal(6, projected.ChartSeriesIds!.Length);
        Assert.Equal(50, projected.ChartLabelEdits!.CategoryPoints.Length);

        using var one = Edit(source, edit with { Chart = edit.Chart! with
        {
            Categories = ["Only"], Series = [new("Value", [0])]
        } });
        Assert.Equal([0], ChartShape(one).ChartSeriesIds!);
    }

    [Theory]
    [InlineData("missing identity")]
    [InlineData("stale identity")]
    [InlineData("missing payload")]
    [InlineData("mixed edit")]
    [InlineData("unsupported type")]
    [InlineData("blank title")]
    [InlineData("multiline label")]
    [InlineData("Excel escape")]
    [InlineData("long label")]
    [InlineData("null category")]
    [InlineData("too many categories")]
    [InlineData("too many series")]
    [InlineData("pie series")]
    [InlineData("null series")]
    [InlineData("value count")]
    [InlineData("extra precision")]
    [InlineData("subnormal")]
    [InlineData("too large")]
    [InlineData("nonfinite")]
    public void RejectsInvalidChartsWithoutChangingThePackage(string variation)
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        var bytes = source.ToArray();
        var slideId = Assert.Single(Read(source).Slides).SlideId;
        var edit = Insert(slideId);
        var chart = edit.Chart!;
        var invalid = variation switch
        {
            "missing identity" => edit with { SlideId = null },
            "stale identity" => edit with { SlideId = slideId + 1 },
            "missing payload" => edit with { Chart = null },
            "mixed edit" => edit with { X = 10 },
            "unsupported type" => edit with { Chart = chart with { Type = "scatter" } },
            "blank title" => edit with { Chart = chart with { Title = " " } },
            "multiline label" => edit with { Chart = chart with { Categories = ["one", "two\nthree"] } },
            "Excel escape" => edit with { Chart = chart with { Categories = ["one", "_x0041_"] } },
            "long label" => edit with { Chart = chart with { Categories = ["one", new string('A', 121)] } },
            "null category" => edit with { Chart = chart with { Categories = ["one", null] } },
            "too many categories" => edit with { Chart = chart with { Categories = Enumerable.Repeat("label", 51).ToArray() } },
            "too many series" => edit with { Chart = chart with { Series = Enumerable.Repeat(chart.Series![0], 7).ToArray() } },
            "pie series" => edit with { Chart = chart with { Type = "pie" } },
            "null series" => edit with { Chart = chart with { Series = [null] } },
            "value count" => WithValues([1]),
            "extra precision" => WithValues([1, 0.9561234567890123]),
            "subnormal" => WithValues([1, double.Epsilon]),
            "too large" => WithValues([1, Math.BitIncrement(1e100)]),
            _ => WithValues([1, double.NaN])
        };
        Assert.Throws<InvalidDataException>(() => Edit(source, invalid));
        Assert.Equal(bytes, source.ToArray());

        BrowserSlideEdit WithValues(double[] values) => edit with { Chart = chart with { Series = [new("Name", values)] } };
    }

    [Theory]
    [InlineData("""{"type":"bar","title":"Title","categories":["A"],"series":[{"name":"Series","values":["1"]}]}""")]
    [InlineData("""{"type":"bar","title":"Title","categories":["A"],"series":[{"name":"Series","values":[1],"extra":true}]}""")]
    [InlineData("""{"type":"bar","title":"Title","categories":["A"],"series":[{"name":"Series"}]}""")]
    [InlineData("""{"type":"bar","title":"Title","categories":["A"],"series":[],"extra":true}""")]
    [InlineData("""{"type":"bar","categories":["A"],"series":[]}""")]
    public void EnforcesStrictChartJson(string chart)
    {
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserSlideEdit>(
            $$"""{"kind":"insertChart","slide":0,"slideId":256,"chart":{{chart}}}""", JsonSerializerOptions.Web));
    }

    private static BrowserSlideEdit Insert(uint slideId, string type = "column") =>
        new("insertChart", 0, SlideId: slideId, Chart: new(type, "Revenue & expenses", ["2025", "R&D"],
            type == "pie" ? [new("Actual", [1.25, 4])] : [new("Actual", [1.25, 4]), new("Target", [2, 5])]));

    private static BrowserDeck Read(Stream stream)
    {
        stream.Position = 0;
        return BrowserSlides.Read(stream);
    }

    private static BrowserShape ChartShape(Stream stream, int slide = 0) =>
        Assert.Single(Read(stream).Slides[slide].Shapes, shape => shape.Chart is not null);

    private static MemoryStream Edit(Stream stream, BrowserSlideEdit command)
    {
        stream.Position = 0;
        return BrowserSlides.Author(stream, command);
    }

    private static PresentationDocument Open(MemoryStream stream) =>
        PresentationDocument.Open(new MemoryStream(stream.ToArray(), writable: false), false);

    private static void Validate(OpenXmlPackage document)
    {
        var errors = new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document).ToArray();
        Assert.True(errors.Length == 0, string.Join("\n", errors.Select(error => error.Description)));
    }

    private static EmbeddedPackagePart Workbook(ChartPart chart, XDocument xml) =>
        Assert.IsType<EmbeddedPackagePart>(chart.GetPartById((string)xml.Root!.Element(C + "externalData")!.Attribute(R + "id")!));

    private static XDocument WorkbookSheet(EmbeddedPackagePart workbook)
    {
        using var package = new MemoryStream();
        using (var stream = workbook.GetStream())
            stream.CopyTo(package);
        package.Position = 0;
        using var document = SpreadsheetDocument.Open(package, false);
        Validate(document);
        return Xml(Assert.Single(document.WorkbookPart!.WorksheetParts));
    }

    private static XDocument Xml(OpenXmlPart part)
    {
        using var stream = part.GetStream();
        return XDocument.Load(stream);
    }

    private static string CellText(XDocument sheet, string address) => Cell(sheet, address).Descendants(S + "t").Single().Value;

    private static XElement Cell(XDocument sheet, string address) =>
        Assert.Single(sheet.Descendants(S + "c"), cell => (string?)cell.Attribute("r") == address);

    private static Dictionary<string, byte[]> Parts(MemoryStream stream)
    {
        using var zip = new ZipArchive(new MemoryStream(stream.ToArray()));
        return zip.Entries.ToDictionary(entry => entry.FullName, entry =>
        {
            using var input = entry.Open();
            using var output = new MemoryStream();
            input.CopyTo(output);
            return output.ToArray();
        });
    }
}
