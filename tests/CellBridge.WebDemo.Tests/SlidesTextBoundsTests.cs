using DocumentFormat.OpenXml.Packaging;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesTextBoundsTests
{
    private const int ShapeId = 12;
    private const string Namespaces = """
        xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        """;
    private const string ZeroInsets = """lIns="0" tIns="0" rIns="0" bIns="0" """;

    [Fact]
    public void ProjectsCustomTextInShapeCoordinatesAndPreservesItOnSave()
    {
        using var source = CreateDeck(CustomGeometry("""
            <a:avLst><a:gd name="margin" fmla="val 127000"/></a:avLst>
            <a:gdLst>
              <a:gd name="leftEdge" fmla="val wd4"/>
              <a:gd name="topEdge" fmla="+- margin hd4 0"/>
              <a:gd name="rightEdge" fmla="+- r 0 margin"/>
            </a:gdLst>
            <a:rect l="leftEdge" t="topEdge" r="rightEdge" b="1143000"/>
            """, pathLeft: "leftEdge"), """lIns="12700" tIns="25400" rIns="38100" bIns="50800" anchor="ctr" """, grouped: true);

        var (slide, shape) = ReadShape(source);
        Assert.False(slide.HasUnsupportedContent);
        Assert.Equal(new BrowserSlideTextBox(51, 37, 13, 14, "ctr", LeftInset: 1, TopInset: 2, RightInset: 3,
            BottomInset: 4), shape.TextBox);
        Assert.Equal("M50 0 L200 100 ", Assert.Single(shape.Drawing!.Paths!).Data);
        Assert.Equal((420d, 30d, 200d, 100d), (shape.X, shape.Y, shape.Width, shape.Height));
        Assert.Equal(new BrowserSlideMatrix(-2, 0, 0, 3), shape.GroupMatrix);

        source.Position = 0;
        using var saved = BrowserSlides.Apply(source, [new(0, ShapeId, 0, "Edited text")]);
        var (reopened, edited) = ReadShape(saved);
        Assert.False(reopened.HasUnsupportedContent);
        Assert.Equal("Edited text", Assert.Single(edited.Paragraphs).Text);
        Assert.Equal(shape.TextBox, edited.TextBox);
        Assert.Equal(shape.GroupMatrix, edited.GroupMatrix);
        Assert.Equal(ReadGeometryAndBodyProperties(source), ReadGeometryAndBodyProperties(saved));
    }

    [Fact]
    public void AllowsCustomTextRectangleOutsideShapeExtents()
    {
        using var source = CreateDeck(CustomGeometry("""<a:rect l="-127000" t="0" r="w" b="1333500"/>"""), ZeroInsets);
        var (slide, shape) = ReadShape(source);
        Assert.False(slide.HasUnsupportedContent);
        Assert.Equal(new BrowserSlideTextBox(-10, 0, 0, -5, null, LeftInset: 0, TopInset: 0, RightInset: 0,
            BottomInset: 0), shape.TextBox);
    }

    [Theory]
    [InlineData("""<a:rect l="l" t="t" r="r"/>""")]
    [InlineData("""<a:rect l="missing" t="t" r="r" b="b"/>""")]
    [InlineData("""<a:gdLst><a:gd name="cycle" fmla="val cycle"/></a:gdLst><a:rect l="cycle" t="t" r="r" b="b"/>""")]
    [InlineData("""<a:rect l="r" t="t" r="l" b="b"/>""")]
    [InlineData("""<a:rect l="0" t="-40000000" r="r" b="b"/>""")]
    [InlineData("""<a:rect l="l" t="t" r="r" b="b"/><a:rect l="l" t="t" r="r" b="b"/>""")]
    public void InvalidCustomRectangleKeepsTheDrawingAndUsesBodyMargins(string definition)
    {
        using var source = CreateDeck(CustomGeometry(definition), """tIns="12700" anchor="b" """);
        var (slide, shape) = ReadShape(source);
        Assert.True(slide.HasUnsupportedContent);
        Assert.Equal("M50 0 L200 100 ", Assert.Single(shape.Drawing!.Paths!).Data);
        Assert.Equal(new BrowserSlideTextBox(7.2, 1, 7.2, 3.6, "b", LeftInset: 7.2, TopInset: 1, RightInset: 7.2,
            BottomInset: 3.6), shape.TextBox);
        Assert.False(Assert.Single(shape.Paragraphs).ReadOnly);
    }

    [Theory]
    [InlineData(256, false)]
    [InlineData(257, true)]
    public void TextRectangleUsesTheCustomGeometryGuideLimit(int count, bool incomplete)
    {
        var guides = string.Concat(Enumerable.Range(1, count).Select(index =>
            $"""<a:gd name="g{index}" fmla="val {(index == count ? "wd4" : $"g{index + 1}")}"/>"""));
        using var source = CreateDeck(CustomGeometry($"""
            <a:gdLst>{guides}</a:gdLst><a:rect l="g1" t="t" r="r" b="b"/>
            """), ZeroInsets);
        var (slide, shape) = ReadShape(source);
        Assert.Equal(incomplete, slide.HasUnsupportedContent);
        Assert.Equal(new BrowserSlideTextBox(incomplete ? 0 : 50, 0, 0, 0, null, LeftInset: 0, TopInset: 0, RightInset: 0,
            BottomInset: 0), shape.TextBox);
        Assert.Equal("M50 0 L200 100 ", Assert.Single(shape.Drawing!.Paths!).Data);
    }

    [Theory]
    [InlineData("ellipse", 29.2893218813, 14.6446609407, 29.2893218813, 14.6446609407)]
    [InlineData("flowChartConnector", 29.2893218813, 14.6446609407, 29.2893218813, 14.6446609407)]
    [InlineData("diamond", 50, 25, 50, 25)]
    [InlineData("flowChartDecision", 50, 25, 50, 25)]
    [InlineData("roundRect", 4.88159763, 4.88159763, 4.88159763, 4.88159763)]
    [InlineData("triangle", 50, 50, 50, 0)]
    [InlineData("rtTriangle", 16.6666666667, 58.3333333333, 83.3333333333, 8.3333333333)]
    [InlineData("rightArrow", 0, 25, 25, 25)]
    [InlineData("leftArrow", 25, 25, 0, 25)]
    [InlineData("upArrow", 50, 25, 50, 0)]
    [InlineData("downArrow", 50, 0, 50, 25)]
    [InlineData("leftRightArrow", 25, 25, 25, 25)]
    [InlineData("upDownArrow", 50, 25, 50, 25)]
    [InlineData("rect", 0, 0, 0, 0)]
    public void ProjectsPresetTextRectangle(string preset, double left, double top, double right, double bottom)
    {
        using var source = CreateDeck(PresetGeometry(preset), ZeroInsets);
        AssertTextInsets(source, left, top, right, bottom);
    }

    [Fact]
    public void ProjectsAdjustedRoundedCorners()
    {
        using var source = CreateDeck(PresetGeometry("roundRect", """<a:gd name="adj" fmla="val 80000"/>"""), ZeroInsets);
        AssertTextInsets(source, 14.6445, 14.6445, 14.6445, 14.6445);
    }

    [Theory]
    [InlineData("rightArrow", 20000, 80000, 0, 40, 16, 40)]
    [InlineData("upDownArrow", 80000, 80000, 20, 40, 20, 40)]
    [InlineData("leftArrow", 0, 0, 0, 0, 0, 0)]
    [InlineData("leftRightArrow", 100000, 200000, 0, 0, 0, 0)]
    public void ProjectsAdjustedArrowsAndKeepsDegenerateTextAreasEditable(string preset, int shaft, int head,
        double left, double top, double right, double bottom)
    {
        using var source = CreateDeck(PresetGeometry(preset, $"""
            <a:gd name="adj1" fmla="val {shaft}"/>
            <a:gd name="adj2" fmla="val {head}"/>
            """), ZeroInsets);
        AssertTextInsets(source, left, top, right, bottom);
    }

    [Fact]
    public void InvalidPresetAdjustmentsUseTheDefaultTextRectangle()
    {
        using var source = CreateDeck(PresetGeometry("rightArrow", """
            <a:gd name="adj1" fmla="val 20000"/>
            <a:gd name="adj2" fmla="val missing"/>
            """), ZeroInsets);
        var (slide, shape) = ReadShape(source);
        Assert.True(slide.HasUnsupportedContent);
        Assert.Equal(new BrowserSlideTextBox(0, 25, 25, 25, null, LeftInset: 0, TopInset: 0, RightInset: 0,
            BottomInset: 0), shape.TextBox);
    }

    [Fact]
    public void InheritsPlaceholderMarginsAndAnchorAndUsesTheSlideOverride()
    {
        using var source = CreateDeck("", """rIns="38100" """, placeholder: true);
        var (slide, shape) = ReadShape(source);
        Assert.False(slide.HasUnsupportedContent);
        Assert.Equal(new BrowserSlideTextBox(2, 1, 3, 3.6, "b"), shape.TextBox);
        Assert.False(Assert.Single(shape.Paragraphs).ReadOnly);
    }

    private static void AssertTextInsets(Stream source, double left, double top, double right, double bottom)
    {
        var (slide, shape) = ReadShape(source);
        Assert.False(slide.HasUnsupportedContent);
        var textBox = Assert.IsType<BrowserSlideTextBox>(shape.TextBox);
        Assert.Equal(left, textBox.Left, 8);
        Assert.Equal(top, textBox.Top, 8);
        Assert.Equal(right, textBox.Right, 8);
        Assert.Equal(bottom, textBox.Bottom, 8);
    }

    private static string CustomGeometry(string definition, string pathLeft = "wd4") => $"""
        <a:custGeom>{definition}
          <a:pathLst><a:path w="120" h="80">
            <a:moveTo><a:pt x="{pathLeft}" y="t"/></a:moveTo><a:lnTo><a:pt x="r" y="b"/></a:lnTo>
          </a:path></a:pathLst>
        </a:custGeom>
        """;

    private static string PresetGeometry(string name, string adjustments = "") =>
        $"""<a:prstGeom prst="{name}"><a:avLst>{adjustments}</a:avLst></a:prstGeom>""";

    private static (BrowserSlide Slide, BrowserShape Shape) ReadShape(Stream source)
    {
        source.Position = 0;
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        return (slide, Assert.Single(slide.Shapes, shape => shape.Id == ShapeId));
    }

    private static (string Geometry, string BodyProperties) ReadGeometryAndBodyProperties(Stream source)
    {
        source.Position = 0;
        using var document = PresentationDocument.Open(source, false);
        var shape = Assert.Single(Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.Descendants<P.Shape>());
        return (shape.ShapeProperties!.OuterXml, shape.TextBody!.BodyProperties!.OuterXml);
    }

    private static MemoryStream CreateDeck(string geometry, string bodyProperties, bool grouped = false, bool placeholder = false)
    {
        var placeholderElement = placeholder ? """<p:ph type="title" idx="3"/>""" : "";
        var shape = $"""
            <p:sp {Namespaces}>
              <p:nvSpPr><p:cNvPr id="{ShapeId}" name="Shape"/><p:cNvSpPr/><p:nvPr>{placeholderElement}</p:nvPr></p:nvSpPr>
              <p:spPr>
                <a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>
                {geometry}
              </p:spPr>
              <p:txBody><a:bodyPr {bodyProperties}/><a:lstStyle/><a:p><a:r><a:t>Shape</a:t></a:r></a:p></p:txBody>
            </p:sp>
            """;
        var stream = new MemoryStream();
        stream.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, true))
        {
            var part = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            var tree = part.Slide!.CommonSlideData!.ShapeTree!;
            if (grouped)
                tree.Append(new P.GroupShape($"""
                    <p:grpSp {Namespaces}>
                      <p:nvGrpSpPr><p:cNvPr id="11" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                      <p:grpSpPr><a:xfrm flipH="1">
                        <a:off x="254000" y="381000"/><a:ext cx="5080000" cy="3810000"/>
                        <a:chOff x="0" y="0"/><a:chExt cx="2540000" cy="1270000"/>
                      </a:xfrm></p:grpSpPr>
                      {shape}
                    </p:grpSp>
                    """));
            else
                tree.Append(new P.Shape(shape));
            if (placeholder)
                part.SlideLayoutPart!.SlideLayout!.CommonSlideData!.ShapeTree!.Append(new P.Shape($"""
                    <p:sp {Namespaces}>
                      <p:nvSpPr><p:cNvPr id="{ShapeId}" name="Layout title"/><p:cNvSpPr/><p:nvPr>{placeholderElement}</p:nvPr></p:nvSpPr>
                      <p:spPr/>
                      <p:txBody><a:bodyPr lIns="25400" tIns="12700" rIns="25400" anchor="b"/><a:lstStyle/><a:p/></p:txBody>
                    </p:sp>
                    """));
        }
        return stream;
    }
}
