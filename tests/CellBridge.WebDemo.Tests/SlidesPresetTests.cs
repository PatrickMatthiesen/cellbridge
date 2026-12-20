using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesPresetTests
{
    [Theory]
    [InlineData("rightArrow", 100, 40, "M0 15 L70 15 L70 0 L100 20 L70 40 L70 25 L0 25 Z")]
    [InlineData("leftArrow", 100, 40, "M100 15 L30 15 L30 0 L0 20 L30 40 L30 25 L100 25 Z")]
    [InlineData("upArrow", 40, 100, "M15 100 L15 30 L0 30 L20 0 L40 30 L25 30 L25 100 Z")]
    [InlineData("downArrow", 40, 100, "M15 0 L15 70 L0 70 L20 100 L40 70 L25 70 L25 0 Z")]
    [InlineData("leftRightArrow", 100, 40, "M0 20 L30 0 L30 15 L70 15 L70 0 L100 20 L70 40 L70 25 L30 25 L30 40 Z")]
    [InlineData("upDownArrow", 40, 100, "M20 0 L0 30 L15 30 L15 70 L0 70 L20 100 L40 70 L25 70 L25 30 L40 30 Z")]
    [InlineData("upDownArrow", 100, 40, "M50 0 L0 20 L37.5 20 L37.5 20 L0 20 L50 40 L100 20 L62.5 20 L62.5 20 L100 20 Z")]
    public void ProjectsArrowShaftsAndHeadsInLocalCoordinates(string name, int width, int height, string expected)
    {
        const string guides = """
            <a:gd name="adj2" fmla="val 75000"/><a:gd name="adj1" fmla="val 25000"/>
            """;
        using var stream = Deck(tree => tree.Append(Shape(20, name, guides, width, height)));
        var slide = Assert.Single(BrowserSlides.Read(stream).Slides);
        Assert.False(slide.HasUnsupportedContent);
        var drawing = Drawing(slide);
        Assert.Equal(name, drawing.Geometry);
        Assert.Equal(expected, Assert.Single(drawing.Paths!).Data);
    }

    [Theory]
    [InlineData("roundRect", 25_000, "M10 0 L90 0 A10 10 0 0 1 100 10 L100 30 A10 10 0 0 1 90 40 L10 40 A10 10 0 0 1 0 30 L0 10 A10 10 0 0 1 10 0 Z")]
    [InlineData("roundRect", 150_000, "M20 0 L80 0 A20 20 0 0 1 100 20 L100 20 A20 20 0 0 1 80 40 L20 40 A20 20 0 0 1 0 20 L0 20 A20 20 0 0 1 20 0 Z")]
    [InlineData("roundRect", -20_000, "M0 0 L100 0 L100 40 L0 40 Z")]
    [InlineData("chevron", 75_000, "M0 0 L70 0 L100 20 L70 40 L0 40 L30 20 Z")]
    [InlineData("parallelogram", 50_000, "M0 40 L20 0 L100 0 L80 40 Z")]
    [InlineData("hexagon", 50_000, "M0 20 L20 0 L80 0 L100 20 L80 40 L20 40 Z")]
    [InlineData("triangle", 30_000, "M0 40 L30 0 L100 40 Z")]
    [InlineData("octagon", 25_000, "M0 10 L10 0 L90 0 L100 10 L100 30 L90 40 L10 40 L0 30 Z")]
    [InlineData("plus", 30_000, "M0 12 L12 12 L12 0 L88 0 L88 12 L100 12 L100 28 L88 28 L88 40 L12 40 L12 28 L0 28 Z")]
    public void ProjectsNumericAdjustmentsAndClampsThemToShapeBounds(string name, int value, string expected)
    {
        using var stream = Deck(tree => tree.Append(Shape(20, name, $"""<a:gd name="adj" fmla="val {value}"/>""")));
        var slide = Assert.Single(BrowserSlides.Read(stream).Slides);
        Assert.False(slide.HasUnsupportedContent);
        Assert.Equal(expected, Assert.Single(Drawing(slide).Paths!).Data);
    }

    [Fact]
    public void ProjectsFivePointShapesAndSimpleFlowchartSymbols()
    {
        string[] names = ["pentagon", "star5", "flowChartProcess", "flowChartDecision", "flowChartConnector",
            "flowChartInputOutput", "flowChartTerminator", "flowChartDocument", "flowChartPredefinedProcess",
            "flowChartManualInput", "flowChartPreparation", "flowChartDelay", "flowChartOffpageConnector"];
        using var stream = Deck(tree =>
        {
            for (var index = 0; index < names.Length; index++)
                tree.Append(Shape(20 + index, names[index]));
            tree.Append(Shape(40, "star5", """<a:gd name="adj" fmla="val 0"/>"""));
        });
        var slide = Assert.Single(BrowserSlides.Read(stream).Slides);
        Assert.False(slide.HasUnsupportedContent);
        Assert.Equal(4, Assert.Single(Drawing(slide, 20).Paths!).Data.Count(command => command == 'L'));
        Assert.Equal(9, Assert.Single(Drawing(slide, 21).Paths!).Data.Count(command => command == 'L'));
        Assert.Contains("L50 22.1114 ", Assert.Single(Drawing(slide, 40).Paths!).Data);
        Assert.Equal("rect", Drawing(slide, 22).Geometry);
        Assert.Equal("diamond", Drawing(slide, 23).Geometry);
        Assert.Equal("ellipse", Drawing(slide, 24).Geometry);
        Assert.Equal("M0 40 L20 0 L100 0 L80 40 Z", Assert.Single(Drawing(slide, 25).Paths!).Data);
        Assert.Contains("A16.087963 20 0 0 1", Assert.Single(Drawing(slide, 26).Paths!).Data);
        Assert.Contains("C50 ", Assert.Single(Drawing(slide, 27).Paths!).Data);
        Assert.Collection(Drawing(slide, 28).Paths!,
            frame => Assert.True(frame.Fill && frame.Stroke),
            bars =>
            {
                Assert.False(bars.Fill);
                Assert.True(bars.Stroke);
                Assert.Equal("M12.5 0 L12.5 40 M87.5 0 L87.5 40 ", bars.Data);
            });
        foreach (var id in new[] { 29, 30, 31, 32 })
            Assert.EndsWith("Z", Assert.Single(Drawing(slide, id).Paths!).Data);
    }

    [Theory]
    [InlineData("""<a:gd name="adj1" fmla="val 25000"/><a:gd name="adj2" fmla="+- w 1 2"/>""")]
    [InlineData("""<a:gd name="adj1" fmla="val 25000"/><a:gd name="adj1" fmla="val 75000"/>""")]
    [InlineData("""<a:gd name="adj1" fmla="val 25000"/><a:gd name="unknown" fmla="val 75000"/>""")]
    [InlineData("""<a:gd name="adj1" fmla="val 99999999999999999999999999999999999999999999999999999999999999999999"/>""")]
    public void InvalidAdjustmentFallsBackAndUnknownPresetKeepsItsText(string guides)
    {
        using var stream = Deck(tree => tree.Append(Shape(20, "rightArrow", guides), Shape(21, "pie", label: true)));
        var slide = Assert.Single(BrowserSlides.Read(stream).Slides);
        Assert.True(slide.HasUnsupportedContent);
        Assert.Equal("M0 10 L80 10 L80 0 L100 20 L80 40 L80 30 L0 30 Z", Assert.Single(Drawing(slide).Paths!).Data);
        var unknown = Assert.Single(slide.Shapes, shape => shape.Id == 21);
        Assert.Null(unknown.Drawing);
        Assert.Equal("Preset text", Assert.Single(unknown.Paragraphs).Text);
    }

    [Fact]
    public void ArtworkBudgetLeavesTextAndBasicOutlinesAvailable()
    {
        using var stream = Deck(tree =>
        {
            for (var id = 100; id < 3200; id++)
                tree.Append(Shape(id, "star5"));
            tree.Append(Shape(20, "leftRightArrow", label: true), Shape(21, "roundRect"), Shape(22, "rect"));
        });
        var slide = Assert.Single(BrowserSlides.Read(stream).Slides);
        Assert.True(slide.HasUnsupportedContent);
        Assert.Single(Drawing(slide, 100).Paths!);
        Assert.DoesNotContain(slide.Shapes, shape => shape.Id == 3199);
        var arrow = Assert.Single(slide.Shapes, shape => shape.Id == 20);
        Assert.Null(arrow.Drawing);
        Assert.Equal("Preset text", Assert.Single(arrow.Paragraphs).Text);
        Assert.Equal("roundRect", Drawing(slide, 21).Geometry);
        Assert.Equal("rect", Drawing(slide, 22).Geometry);
    }

    [Fact]
    public void EditingGroupedPresetTextPreservesGeometryPaintAndOrientation()
    {
        const string guides = """<a:gd name="adj1" fmla="val 25000"/><a:gd name="adj2" fmla="val 75000"/>""";
        using var source = Deck(tree =>
        {
            var group = new P.GroupShape("""
                <p:grpSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvGrpSpPr><p:cNvPr id="19" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                  <p:grpSpPr><a:xfrm flipV="1">
                    <a:off x="0" y="0"/><a:ext cx="2540000" cy="508000"/>
                    <a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="508000"/>
                  </a:xfrm></p:grpSpPr>
                </p:grpSp>
                """);
            group.Append(Shape(20, "rightArrow", guides, label: true));
            tree.Append(group);
        });
        var originalSlide = Assert.Single(BrowserSlides.Read(source).Slides);
        Assert.False(originalSlide.HasUnsupportedContent);
        var original = Assert.Single(originalSlide.Shapes, shape => shape.Id == 20);
        var drawing = Drawing(originalSlide);
        Assert.Equal([19u], Assert.IsType<uint[]>(original.GroupPath));
        var matrix = Assert.IsType<BrowserSlideMatrix>(original.GroupMatrix);
        Assert.Equal(0, matrix.A, 8);
        Assert.Equal(1, matrix.B, 8);
        Assert.Equal(-2, matrix.C, 8);
        Assert.Equal(0, matrix.D, 8);
        Assert.Equal(90, drawing.Rotation);
        Assert.True(drawing.FlipHorizontal);
        Assert.Equal("#2468ac", drawing.Fill);
        Assert.Equal("#123456", drawing.Stroke);
        Assert.Equal(2, drawing.StrokeWidth);
        Assert.Equal("dash", drawing.Dash);
        Assert.False(Assert.Single(original.Paragraphs).ReadOnly);

        source.Position = 0;
        using var saved = BrowserSlides.Apply(source, [new(0, 20, 0, "Edited preset text")]);
        var reopened = Assert.Single(BrowserSlides.Read(saved).Slides);
        Assert.False(reopened.HasUnsupportedContent);
        var updated = Assert.Single(reopened.Shapes, shape => shape.Id == 20);
        Assert.Equal("Edited preset text", Assert.Single(updated.Paragraphs).Text);
        Assert.Equal(original.GroupMatrix, updated.GroupMatrix);
        Assert.Equal(drawing.Paths, updated.Drawing!.Paths);

        source.Position = saved.Position = 0;
        using var before = PresentationDocument.Open(source, false);
        using var after = PresentationDocument.Open(saved, false);
        Assert.Empty(new OpenXmlValidator().Validate(after));
        var oldGroup = Assert.Single(Assert.Single(SlidesTestDeck.OrderedSlides(before)).Slide!.Descendants<P.GroupShape>());
        var newGroup = Assert.Single(Assert.Single(SlidesTestDeck.OrderedSlides(after)).Slide!.Descendants<P.GroupShape>());
        Assert.True(XNode.DeepEquals(XElement.Parse(oldGroup.GroupShapeProperties!.OuterXml),
            XElement.Parse(newGroup.GroupShapeProperties!.OuterXml)));
        var oldShapeProperties = Assert.Single(oldGroup.Elements<P.Shape>()).ShapeProperties!;
        var newShapeProperties = Assert.Single(newGroup.Elements<P.Shape>()).ShapeProperties!;
        Assert.True(XNode.DeepEquals(XElement.Parse(oldShapeProperties.OuterXml), XElement.Parse(newShapeProperties.OuterXml)));
    }

    private static BrowserSlideDrawing Drawing(BrowserSlide slide, int id = 20) =>
        Assert.IsType<BrowserSlideDrawing>(Assert.Single(slide.Shapes, shape => shape.Id == id).Drawing);

    private static MemoryStream Deck(Action<P.ShapeTree> edit)
    {
        var stream = new MemoryStream();
        stream.Write(SlidesTestDeck.CreateWithContent());
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!;
            var tree = slide.CommonSlideData!.ShapeTree!;
            Assert.Single(tree.Descendants<A.Field>()).Parent!.Remove();
            edit(tree);
            slide.Save();
        }
        stream.Position = 0;
        return stream;
    }

    private static P.Shape Shape(int id, string name, string guides = "", int width = 100, int height = 40,
        bool label = false) => new($"""
        <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <p:nvSpPr><p:cNvPr id="{id}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr>
            <a:xfrm rot="5400000" flipH="1">
              <a:off x="0" y="0"/><a:ext cx="{width * 12700}" cy="{height * 12700}"/>
            </a:xfrm>
            <a:prstGeom prst="{name}"><a:avLst>{guides}</a:avLst></a:prstGeom>
            <a:solidFill><a:srgbClr val="2468AC"/></a:solidFill>
            <a:ln w="25400"><a:solidFill><a:srgbClr val="123456"/></a:solidFill><a:prstDash val="dash"/></a:ln>
          </p:spPr>
          {(label ? "<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Preset text</a:t></a:r></a:p></p:txBody>" : "")}
        </p:sp>
        """);
}
