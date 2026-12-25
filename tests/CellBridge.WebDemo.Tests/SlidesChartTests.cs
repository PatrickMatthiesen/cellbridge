using System.IO.Compression;
using System.Text;
using System.Text.Json;
using DocumentFormat.OpenXml.Packaging;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesChartTests
{
    private const string ChartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string RelationId = "rIdChart";
    private const int ShapeId = 40;
    private const string SharedAxes = """<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/>""";
    private const string CategoryCache = """
        <c:multiLvlStrRef><c:f>[External.xlsx]Sheet1!$A$2:$A$3</c:f>
          <c:multiLvlStrCache><c:ptCount val="2"/><c:lvl>
            <c:pt idx="0"><c:v>Aug</c:v></c:pt><c:pt idx="1"><c:v>Sep</c:v></c:pt>
          </c:lvl></c:multiLvlStrCache>
        </c:multiLvlStrRef>
        """;

    [Fact]
    public void ProjectsSameAxisLinesFromSavedCachesWithoutChangingThePackage()
    {
        using var source = Deck(Chart(Line("Target", 0), Line("Actual", 1, "0.0%")));
        var original = source.ToArray();
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        Assert.False(slide.HasUnsupportedContent);
        var shape = Assert.Single(slide.Shapes, shape => shape.Chart is not null);
        Assert.Equal(ShapeId, shape.Id);
        Assert.Equal((72d, 144d, 288d, 216d), (shape.X, shape.Y, shape.Width, shape.Height));
        Assert.Empty(shape.Paragraphs);
        Assert.Null(shape.Drawing);
        Assert.Null(shape.GroupTransform);
        Assert.Null(shape.ChartSeriesIds);
        Assert.Equal(new(true, true), shape.ChartTransform);
        var chart = shape.Chart!;
        Assert.Equal("line", chart.Kind);
        Assert.Equal(new BrowserWorkbookChartAnchor(0, 0, 0, 0), chart.Start);
        Assert.Equal(chart.Start, chart.End);
        Assert.Equal(["Aug", "Sep"], chart.Labels);
        Assert.Equal("0%", chart.Format);
        Assert.Equal((.86, 1d, .02), (chart.Minimum, chart.Maximum, chart.MajorUnit));
        Assert.True(chart.UsesSavedData);
        Assert.Null(chart.Sources);
        Assert.Collection(chart.Series, target =>
        {
            Assert.Equal(("Target", "#8DA69B", true, false), (target.Name, target.Color, target.Dashed, target.Markers));
            Assert.Equal(new double?[] { .96, .96 }, target.Values);
            Assert.Null(target.DataFormat);
        }, actual =>
        {
            Assert.Equal(("Actual", "#23604F", false, true), (actual.Name, actual.Color, actual.Dashed, actual.Markers));
            Assert.Equal(new double?[] { .924, .95 }, actual.Values);
            Assert.Equal("0.0%", actual.DataFormat);
        });
        using var json = JsonDocument.Parse(JsonSerializer.Serialize(shape, JsonSerializerOptions.Web));
        var transform = json.RootElement.GetProperty("chartTransform");
        Assert.True(transform.GetProperty("canMove").GetBoolean());
        Assert.True(transform.GetProperty("canResize").GetBoolean());
        Assert.False(json.RootElement.TryGetProperty("groupTransform", out _));
        var projected = json.RootElement.GetProperty("chart");
        var series = projected.GetProperty("series");
        Assert.False(projected.TryGetProperty("categoriesBetweenTicks", out _));
        Assert.False(series[0].TryGetProperty("valueLabels", out _));
        Assert.False(series[1].TryGetProperty("valueLabels", out _));
        Assert.False(series[0].TryGetProperty("dataFormat", out _));
        Assert.Equal("0.0%", series[1].GetProperty("dataFormat").GetString());
        Assert.DoesNotContain("\"chart\"", JsonSerializer.Serialize(shape with { Chart = null }, JsonSerializerOptions.Web));
        Assert.Equal(original, source.ToArray());
        source.Position = 0;
        using var moved = BrowserSlides.Author(source, new("transform", 0, ShapeId, X: 20));
        var movedChart = Assert.Single(Assert.Single(BrowserSlides.Read(moved).Slides).Shapes,
            item => item.Id == ShapeId);
        Assert.Equal((20d, 144d, 288d, 216d), (movedChart.X, movedChart.Y, movedChart.Width, movedChart.Height));
    }

    [Theory]
    [InlineData("noMove='1'", false, true)]
    [InlineData("noResize='true'", true, false)]
    [InlineData("noChangeAspect='1'", true, false)]
    [InlineData("noSelect='true'", false, false)]
    [InlineData("noMove='true' noResize='true'", false, false)]
    [InlineData("noMove='bad'", false, false)]
    [InlineData("noSelect='0' noMove='0' noResize='false' noChangeAspect='false'", true, true)]
    [InlineData("noGrp='1' noDrilldown='1'", true, true)]
    public void AppliesOnlyTheChartFrameTransformsItsLocksPermit(string locks, bool move, bool resize)
    {
        using var source = Deck(Chart(Columns()), drawingProperties: $"<a:graphicFrameLocks {locks}/>");
        var shape = Assert.Single(Assert.Single(BrowserSlides.Read(source).Slides).Shapes, item => item.Id == ShapeId);
        Assert.Equal(move || resize ? new BrowserSlideTransform(move, resize) : null, shape.ChartTransform);
        Assert.Equal(move || resize,
            JsonSerializer.SerializeToElement(shape, JsonSerializerOptions.Web).TryGetProperty("chartTransform", out _));
        AssertEdit(move, new("transform", 0, ShapeId, X: 20, Width: shape.Width, Height: shape.Height));
        AssertEdit(resize, new("transform", 0, ShapeId, X: shape.X, Y: shape.Y, Width: 144, Height: 108));

        void AssertEdit(bool allowed, BrowserSlideEdit edit)
        {
            source.Position = 0;
            if (!allowed)
            {
                Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(source, edit));
                return;
            }

            using var result = BrowserSlides.Author(source, edit);
            var updated = Assert.Single(Assert.Single(BrowserSlides.Read(result).Slides).Shapes, item => item.Id == ShapeId);
            Assert.Equal((edit.X ?? shape.X, edit.Y ?? shape.Y, edit.Width ?? shape.Width, edit.Height ?? shape.Height),
                (updated.X, updated.Y, updated.Width, updated.Height));
        }
    }

    [Theory]
    [InlineData("duplicate locks")]
    [InlineData("slide protection")]
    [InlineData("presentation protection")]
    [InlineData("chart protection")]
    [InlineData("signed package")]
    public void OmitsTransformsForProtectedChartsAndMalformedLocks(string variation)
    {
        var chart = Chart(Columns());
        if (variation == "chart protection")
            chart = chart.Replace("<c:chart>", "<c:protection><c:chartObject val='1'/></c:protection><c:chart>");
        using var source = Deck(chart, variation: variation, drawingProperties: variation == "duplicate locks"
            ? "<a:graphicFrameLocks/><a:graphicFrameLocks/>" : "");
        var shape = Assert.Single(Assert.Single(BrowserSlides.Read(source).Slides).Shapes, item => item.Id == ShapeId);
        Assert.NotNull(shape.Chart);
        Assert.Null(shape.ChartTransform);
        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(source, new("transform", 0, ShapeId, X: 20)));
    }

    [Fact]
    public void ChartFramesRejectOtherObjectActionsAndInvalidTransformRequests()
    {
        using var source = Deck(Chart(Columns()), frameCount: 2);
        var original = source.ToArray();
        BrowserSlideEdit[] edits =
        [
            new("deleteObject", 0, ShapeId),
            new("copyObject", 0, ShapeId),
            new("bringToFront", 0, ShapeId),
            new("rotate", 0, ShapeId, Rotation: 90),
            new("moveObjects", 0, Positions: [new(ShapeId, 20, 30), new(ShapeId + 1, 21, 31)]),
            new("transform", 0, ShapeId),
            new("transform", 0, ShapeId, X: double.NaN),
            new("transform", 0, ShapeId, Width: 0),
            new("transform", 0, ShapeId, X: 20, Text: "Unexpected")
        ];
        foreach (var edit in edits)
        {
            source.Position = 0;
            Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(source, edit));
        }
        Assert.Equal(original, source.ToArray());
    }

    [Fact]
    public void ProjectsValueLabelsFromTheContainingBodyWithSeriesOverrides()
    {
        var target = Line("Target", 0).Replace(SharedAxes, """
            <c:dLbls><c:showVal val="0"/></c:dLbls>
            """ + SharedAxes);
        var actual = Line("Actual", 1, "0%").Replace("</c:ser>", """
            <c:dLbls>
              <c:dLbl><c:idx val="1"/><c:tx><c:strRef><c:f>Sheet1!$C$2</c:f></c:strRef></c:tx></c:dLbl>
              <c:numFmt formatCode="0.0%" sourceLinked="0"/>
              <c:showSerName val="0"/>
            </c:dLbls></c:ser>
            """).Replace(SharedAxes, """
            <c:dLbls>
              <c:numFmt formatCode="0%"/>
              <c:dLblPos val="b"/>
              <c:showVal val="1"/>
              <c:showSerName val="1"/>
            </c:dLbls>
            """ + SharedAxes);
        using var source = Deck(Chart(target, actual).Replace("</c:valAx>", """
            <c:crossBetween val="between"/></c:valAx>
            """));
        var chart = Assert.Single(Assert.Single(BrowserSlides.Read(source).Slides).Shapes,
            shape => shape.Chart is not null).Chart!;
        Assert.True(chart.CategoriesBetweenTicks);
        Assert.Null(chart.Series[0].ValueLabels);
        var labels = Assert.IsType<BrowserWorkbookChartValueLabels>(chart.Series[1].ValueLabels);
        Assert.Equal(("b", "0.0%"), (labels.Position, labels.Format));
        Assert.Equal(new[] { 1 }, labels.ExcludedPoints);
        Assert.Equal("0%", chart.Series[1].DataFormat);
    }

    [Theory]
    [InlineData("<c:showVal val='1'/>", "<c:showVal val='0'/>", false)]
    [InlineData("<c:showVal val='0'/>", "", false)]
    [InlineData("<c:showVal val='0'/>", "<c:showVal/>", true)]
    [InlineData("<c:delete val='1'/>", "<c:showVal/>", false)]
    [InlineData("<c:delete val='1'/>", "<c:delete val='false'/><c:showVal/>", true)]
    [InlineData("<c:showCatName val='true'/>", "<c:showVal val='true'/>", false)]
    [InlineData("<c:showVal val='1'/>", "<c:delete/>", false)]
    [InlineData("", "<c:dLblPos val='l'/><c:showVal/>", false)]
    [InlineData("", "<c:numFmt formatCode='0.00;[Red]0.00'/><c:showVal/>", false)]
    public void InheritsVisibilityAndOmitsUnsupportedValueLabels(string body, string series, bool visible)
    {
        var xml = Line("Actual", 1).Replace("</c:ser>", $"<c:dLbls>{series}</c:dLbls></c:ser>")
            .Replace(SharedAxes, $"<c:dLbls>{body}</c:dLbls>{SharedAxes}");
        using var source = Deck(Chart(xml));
        var chart = Assert.Single(Assert.Single(BrowserSlides.Read(source).Slides).Shapes,
            shape => shape.Chart is not null).Chart!;
        var labels = Assert.Single(chart.Series).ValueLabels;
        if (visible)
            Assert.Equal(new BrowserWorkbookChartValueLabels("t", null, null), labels);
        else
            Assert.Null(labels);
    }

    [Theory]
    [InlineData("General")]
    [InlineData("0.0%;[Red]-0.0%")]
    [InlineData("0.00000%")]
    public void IgnoresUnsupportedDataFormatsWithoutDiscardingTheValues(string format)
    {
        using var source = Deck(Chart(Line("Actual", 1, format)));
        var chart = Assert.Single(Assert.Single(BrowserSlides.Read(source).Slides).Shapes,
            shape => shape.Chart is not null).Chart!;
        Assert.Equal("0%", chart.Format);
        var series = Assert.Single(chart.Series);
        Assert.Null(series.DataFormat);
        Assert.Equal(new double?[] { .924, .95 }, series.Values);
    }

    [Fact]
    public void ProjectsClusteredColumnsWithSingleLevelCategoryCache()
    {
        using var source = Deck(Chart(Columns()));
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        Assert.False(slide.HasUnsupportedContent);
        var chart = Assert.Single(slide.Shapes, shape => shape.Chart is not null).Chart!;
        Assert.Equal("column", chart.Kind);
        Assert.Equal(["Aug", "Sep"], chart.Labels);
        var series = Assert.Single(chart.Series);
        Assert.Equal(("Revenue", "#23604F"), (series.Name, series.Color));
        Assert.Equal(new double?[] { 13.4, 7.5 }, series.Values);
    }

    [Theory]
    [InlineData("")]
    [InlineData("<c:dLblPos val='outEnd'/>")]
    public void ProjectsOutsideEndColumnLabelsWithTheirOwnFormat(string position)
    {
        var columns = Columns().Replace(SharedAxes, $"""
            <c:dLbls><c:numFmt formatCode="0.0"/>{position}<c:showVal val="1"/></c:dLbls>{SharedAxes}
            """);
        using var source = Deck(Chart(columns).Replace("</c:valAx>", """
            <c:crossBetween val="between"/></c:valAx>
            """));
        var chart = Assert.Single(Assert.Single(BrowserSlides.Read(source).Slides).Shapes,
            shape => shape.Chart is not null).Chart!;
        Assert.False(chart.CategoriesBetweenTicks);
        Assert.Equal(new BrowserWorkbookChartValueLabels("outEnd", "0.0", null), Assert.Single(chart.Series).ValueLabels);
    }

    [Theory]
    [InlineData("different axes")]
    [InlineData("secondary axes")]
    [InlineData("mixed bodies")]
    [InlineData("different categories")]
    [InlineData("unsupported grouping")]
    [InlineData("multiple category levels")]
    [InlineData("missing numeric cache")]
    [InlineData("too many points")]
    [InlineData("too many bytes")]
    [InlineData("malformed XML")]
    public void ReportsUnsupportedChartsWithoutPlottingPartialData(string variation)
    {
        var first = Line("Target", 0);
        var second = Line("Actual", 1);
        var chart = variation switch
        {
            "different axes" => Chart(first, second.Replace("""<c:axId val="2"/>""", """<c:axId val="4"/>""")),
            "secondary axes" => Chart(first, second).Replace("</c:plotArea>", """<c:valAx><c:axId val="3"/></c:valAx></c:plotArea>"""),
            "mixed bodies" => Chart(first, Columns()),
            "different categories" => Chart(first, second.Replace(">Sep<", ">Oct<")),
            "unsupported grouping" => Chart(first, second.Replace("<c:lineChart>", """<c:lineChart><c:grouping val="stacked"/>""")),
            "multiple category levels" => Chart(first.Replace("</c:lvl>", "</c:lvl><c:lvl/>"), second),
            "missing numeric cache" => Chart(first, second.Replace("numCache", "unknown")),
            "too many points" => Chart(first, second.Replace("""<c:ptCount val="2"/>""", """<c:ptCount val="129"/>""")),
            "too many bytes" => Chart(first, second) + new string(' ', BrowserWorkbookCharts.MaxDrawingPartBytes),
            _ => "<broken"
        };
        using var source = Deck(chart);
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        Assert.True(slide.HasUnsupportedContent);
        Assert.DoesNotContain(slide.Shapes, shape => shape.Chart is not null);
        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(source, new("transform", 0, ShapeId, X: 20)));
    }

    [Theory]
    [InlineData("external", true)]
    [InlineData("duplicate", true)]
    [InlineData("rotate", true)]
    [InlineData("malformed bounds", true)]
    [InlineData("grouped", true)]
    [InlineData("hidden", false)]
    public void UsesOnlyVisibleUniqueSupportedInternalFrames(string variation, bool unsupported)
    {
        using var source = Deck(Chart(Columns()), frameCount: variation == "duplicate" ? 2 : 1, variation: variation);
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        Assert.Equal(unsupported, slide.HasUnsupportedContent);
        Assert.DoesNotContain(slide.Shapes, shape => shape.Chart is not null);
        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(source, new("transform", 0, ShapeId, X: 20)));
    }

    [Fact]
    public void CountsEachOccurrenceOfASharedPartAgainstTheProjectionLimit()
    {
        using var source = Deck(Chart(Columns()), frameCount: BrowserWorkbookCharts.MaxCharts + 1);
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        Assert.Equal(BrowserWorkbookCharts.MaxCharts, slide.Shapes.Count(shape => shape.Chart is not null));
        Assert.True(slide.HasUnsupportedContent);
        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(source,
            new("transform", 0, ShapeId + BrowserWorkbookCharts.MaxCharts, X: 20)));
    }

    [Fact]
    public void CountsPointsForEveryOccurrenceOfASharedPart()
    {
        var bodies = Enumerable.Range(0, BrowserWorkbookCharts.MaxSeries).Select(index => Line($"Series {index}", index)
            .Replace("""<c:ptCount val="2"/>""", $"""<c:ptCount val="{BrowserWorkbookCharts.MaxPoints}"/>"""))
            .ToArray();
        using var source = Deck(Chart(bodies), frameCount: BrowserWorkbookCharts.MaxCharts);
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        var points = BrowserWorkbookCharts.MaxSeries * BrowserWorkbookCharts.MaxPoints;
        Assert.Equal(BrowserWorkbookCharts.MaxProjectedPoints / points, slide.Shapes.Count(shape => shape.Chart is not null));
        Assert.True(slide.HasUnsupportedContent);
    }

    private static string Chart(params string[] bodies) => $"""
        <c:chartSpace xmlns:c="{ChartNamespace}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                      xmlns:r="{Relationships}">
          <c:chart><c:plotArea>
            {string.Concat(bodies)}
            <c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx>
            <c:valAx><c:axId val="2"/><c:scaling><c:min val="0.86"/><c:max val="1"/></c:scaling>
              <c:numFmt formatCode="0%"/><c:crossAx val="1"/><c:majorUnit val="0.02"/>
            </c:valAx>
          </c:plotArea></c:chart>
          <c:externalData r:id="rIdExternal"/>
        </c:chartSpace>
        """;

    private static string Line(string name, int order, string? format = null)
    {
        var style = order == 0 ? """<a:prstDash val="dash"/>""" : "";
        var color = order == 0 ? "8DA69B" : "23604F";
        var value = order == 0 ? ("0.96", "0.96") : ("0.924", "0.95");
        return $"""
            <c:lineChart>
              <c:ser>
                <c:idx val="{order}"/><c:order val="{order}"/>
                <c:tx><c:v>{name}</c:v></c:tx>
                <c:spPr><a:ln><a:solidFill><a:srgbClr val="{color}"/></a:solidFill>{style}</a:ln></c:spPr>
                <c:cat>{CategoryCache}</c:cat>
                <c:val>{Values(value.Item1, value.Item2, format)}</c:val>
              </c:ser>
              <c:marker val="{order}"/>
              {SharedAxes}
            </c:lineChart>
            """;
    }

    private static string Columns() => $"""
        <c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>
          <c:ser><c:idx val="0"/><c:order val="0"/>
            <c:tx><c:v>Revenue</c:v></c:tx>
            <c:spPr><a:solidFill><a:srgbClr val="23604F"/></a:solidFill></c:spPr>
            <c:cat>{CategoryCache}</c:cat><c:val>{Values("13.4", "7.5")}</c:val>
          </c:ser>
          {SharedAxes}
        </c:barChart>
        """;

    private static string Values(string first, string second, string? format = null) => $"""
        <c:numRef><c:f>[External.xlsx]Sheet1!$B$2:$B$3</c:f>
          <c:numCache>{(format is null ? "" : $"<c:formatCode>{format}</c:formatCode>")}<c:ptCount val="2"/>
            <c:pt idx="0"><c:v>{first}</c:v></c:pt><c:pt idx="1"><c:v>{second}</c:v></c:pt>
          </c:numCache>
        </c:numRef>
        """;

    private static MemoryStream Deck(string chartXml, int frameCount = 1, string? variation = null,
        string drawingProperties = "")
    {
        var source = new MemoryStream();
        source.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            var external = new Uri("https://example.invalid/chart-source.xlsx");
            if (variation == "external")
                slide.AddExternalRelationship(Relationships + "/chart", external, RelationId);
            else
            {
                var chart = slide.AddNewPart<ChartPart>(RelationId);
                chart.AddExternalRelationship(Relationships + "/package", external, "rIdExternal");
                using var xml = new MemoryStream(Encoding.UTF8.GetBytes(chartXml));
                chart.FeedData(xml);
            }

            var root = Assert.IsType<P.Slide>(slide.Slide);
            var tree = Assert.IsType<P.ShapeTree>(root.CommonSlideData?.ShapeTree);
            var group = variation == "grouped" ? tree.AppendChild(new P.GroupShape("""
                <p:grpSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvGrpSpPr><p:cNvPr id="123" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                  <p:grpSpPr><a:xfrm>
                    <a:off x="0" y="0"/><a:ext cx="3657600" cy="2743200"/>
                    <a:chOff x="0" y="0"/><a:chExt cx="3657600" cy="2743200"/>
                  </a:xfrm></p:grpSpPr>
                </p:grpSp>
                """)) : null;
            var hidden = variation == "hidden" ? """hidden="1" """ : "";
            var rotation = variation == "rotate" ? """rot="60000" """ : "";
            var width = variation == "malformed bounds" ? "0" : "3657600";
            for (var index = 0; index < frameCount; index++)
            {
                var id = variation == "duplicate" ? ShapeId : ShapeId + index;
                var frame = new P.GraphicFrame($"""
                    <p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                                    xmlns:c="{ChartNamespace}" xmlns:r="{Relationships}">
                      <p:nvGraphicFramePr><p:cNvPr id="{id}" name="Chart" {hidden}/>
                        <p:cNvGraphicFramePr>{drawingProperties}</p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>
                      <p:xfrm {rotation}><a:off x="914400" y="1828800"/><a:ext cx="{width}" cy="2743200"/></p:xfrm>
                      <a:graphic><a:graphicData uri="{ChartNamespace}"><c:chart r:id="{RelationId}"/></a:graphicData></a:graphic>
                    </p:graphicFrame>
                    """);
                if (group is null)
                    tree.Append(frame);
                else
                    group.Append(frame);
            }
            if (variation == "presentation protection")
                document.PresentationPart!.Presentation!.Append(new P.ModificationVerifier());
            if (variation == "slide protection")
                root.Append(new P.ModificationVerifier());
            root.Save();
        }
        if (variation == "signed package")
        {
            using var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true);
            zip.CreateEntry("_xmlsignatures/origin.sigs");
        }
        source.Position = 0;
        return source;
    }
}
