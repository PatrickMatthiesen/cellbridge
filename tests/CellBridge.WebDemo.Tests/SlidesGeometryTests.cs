using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesGeometryTests
{
    private const int ShapeId = 12;

    [Theory]
    [InlineData("val -12", "-12")]
    [InlineData("*/ 5 5 2", "12.5")]
    [InlineData("+- 5 6 3", "8")]
    [InlineData("+/ 3 6 2", "4.5")]
    [InlineData("?: 0 9 2", "2")]
    [InlineData("?: 1 9 2", "9")]
    [InlineData("abs -30", "30")]
    [InlineData("cat2 10 -3 4", "-6")]
    [InlineData("sat2 10 -3 4", "8")]
    [InlineData("cos 20 cd2", "-20")]
    [InlineData("sin 25 3cd4", "-25")]
    [InlineData("tan 10 cd8", "10")]
    [InlineData("max -1 -8", "-1")]
    [InlineData("min -1 -8", "-8")]
    [InlineData("mod 2 3 6", "7")]
    [InlineData("pin 2 1 7", "2")]
    [InlineData("pin 2 6 7", "6")]
    [InlineData("pin 2 9 7", "7")]
    [InlineData("sqrt 25", "5")]
    public void EvaluatesDrawingMlFormulas(string formula, string expected)
    {
        using var source = CreateDeck(GuideList(Guide("result", formula)), Path("0", "result"));
        var (slide, shape) = ReadShape(source);
        Assert.False(slide.HasUnsupportedContent);
        Assert.Equal($"M0 {expected} ", Assert.Single(shape.Drawing!.Paths!).Data);
    }

    [Fact]
    public void ResolvesBuiltInsInEachPathCoordinateSpace()
    {
        using var source = CreateDeck(GuideList(Guide("shortSide", "val ss")),
            Path("shortSide", "shortSide", """w="100" h="50" """) +
            Path("shortSide", "shortSide", """w="40" h="100" """) +
            Path("shortSide", "shortSide", ""));
        var (slide, shape) = ReadShape(source);
        Assert.False(slide.HasUnsupportedContent);
        Assert.Equal(["M100 100 ", "M200 40 ", "M100 100 "], shape.Drawing!.Paths!.Select(path => path.Data));
    }

    [Fact]
    public void ProjectsGuidedCurvesInAGroupAndPreservesGeometryWhenSavingText()
    {
        var guides = """
            <a:avLst><a:gd name="divisor" fmla="val 4"/></a:avLst>
            <a:gdLst>
              <a:gd name="radiusX" fmla="val inset"/>
              <a:gd name="inset" fmla="*/ w 1 divisor"/>
              <a:gd name="sweep" fmla="at2 0 1"/>
            </a:gdLst>
            """;
        var path = """
            <a:path w="100" h="50">
              <a:moveTo><a:pt x="l" y="vc"/></a:moveTo>
              <a:lnTo><a:pt x="inset" y="t"/></a:lnTo>
              <a:quadBezTo><a:pt x="hc" y="t"/><a:pt x="r" y="vc"/></a:quadBezTo>
              <a:cubicBezTo><a:pt x="r" y="b"/><a:pt x="hc" y="b"/><a:pt x="inset" y="b"/></a:cubicBezTo>
              <a:arcTo wR="radiusX" hR="hd4" stAng="3cd4" swAng="sweep"/>
              <a:close/>
            </a:path>
            """;
        using var source = CreateDeck(guides, path, grouped: true);
        var (slide, shape) = ReadShape(source);
        Assert.False(slide.HasUnsupportedContent);
        Assert.Equal([11u], Assert.IsType<uint[]>(shape.GroupPath));
        Assert.Equal(new BrowserSlideMatrix(-2, 0, 0, 2), shape.GroupMatrix);
        Assert.Equal((420d, 30d), (shape.X, shape.Y));
        Assert.Equal(new BrowserSlidePath(
            "M0 50 L50 0 Q100 0 200 50 C200 100 100 100 50 100 A50 25 0 0 1 100 125 Z", true, true),
            Assert.Single(shape.Drawing!.Paths!));

        source.Position = 0;
        using var saved = BrowserSlides.Apply(source, [new(0, ShapeId, 0, "Edited shape")]);
        var (reopened, edited) = ReadShape(saved);
        Assert.False(reopened.HasUnsupportedContent);
        Assert.Equal("Edited shape", Assert.Single(edited.Paragraphs).Text);
        Assert.Equal(shape.GroupPath, edited.GroupPath);
        Assert.Equal(shape.GroupMatrix, edited.GroupMatrix);
        Assert.Equal(shape.Drawing.Paths, edited.Drawing!.Paths);
        Assert.True(XNode.DeepEquals(ReadGeometry(source), ReadGeometry(saved)));
    }

    [Theory]
    [InlineData("unknown 1")]
    [InlineData("val")]
    [InlineData("val 1 2")]
    [InlineData("val missing")]
    [InlineData("val broken")]
    [InlineData("val next")]
    [InlineData("*/ 1 2 0")]
    [InlineData("+/ 0 0 0")]
    [InlineData("sqrt -1")]
    [InlineData("tan 1 cd4")]
    [InlineData("val 1601")]
    public void InvalidGuideDiscardsOnlyThePathThatUsesIt(string formula)
    {
        using var source = CreateDeck(GuideList(Guide("broken", formula) + Guide("next", "val broken") +
            Guide("working", "val wd4")), Path("0", "broken") + Path("working", "20") + Path("0", "1"));
        var (slide, shape) = ReadShape(source);
        Assert.True(slide.HasUnsupportedContent);
        Assert.Equal(["M50 20 ", "M0 1 "], shape.Drawing!.Paths!.Select(path => path.Data));
    }

    [Theory]
    [InlineData(256, false)]
    [InlineData(257, true)]
    public void LimitsGuideCountAndKeepsNumericPaths(int count, bool incomplete)
    {
        var guides = string.Concat(Enumerable.Range(1, count).Select(index =>
            Guide($"g{index}", index == count ? "val 2" : $"val g{index + 1}")));
        using var source = CreateDeck(GuideList(guides), Path("0", "g1") + Path("0", "1"));
        var (slide, shape) = ReadShape(source);
        Assert.Equal(incomplete, slide.HasUnsupportedContent);
        string[] expected = incomplete ? ["M0 1 "] : ["M0 2 ", "M0 1 "];
        Assert.Equal(expected, shape.Drawing!.Paths!.Select(path => path.Data));
    }

    [Fact]
    public void ExcessiveFormulaLengthLeavesTheShapeWithoutAProjectedPath()
    {
        using var source = CreateDeck(GuideList(Guide("result", "val" + new string(' ', 256) + "1")),
            Path("0", "result"));
        var (slide, shape) = ReadShape(source);
        Assert.True(slide.HasUnsupportedContent);
        Assert.Null(shape.Drawing!.Paths);
    }

    private static string Guide(string name, string formula) => $"""<a:gd name="{name}" fmla="{formula}"/>""";

    private static string GuideList(string guides) => $"<a:gdLst>{guides}</a:gdLst>";

    private static string Path(string x, string y, string size = """w="100" h="100" """) =>
        $"""<a:path {size}><a:moveTo><a:pt x="{x}" y="{y}"/></a:moveTo></a:path>""";

    private static (BrowserSlide Slide, BrowserShape Shape) ReadShape(Stream source)
    {
        source.Position = 0;
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        return (slide, Assert.Single(slide.Shapes, shape => shape.Id == ShapeId));
    }

    private static XElement ReadGeometry(Stream source)
    {
        source.Position = 0;
        using var document = PresentationDocument.Open(source, false);
        var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!;
        return XElement.Parse(Assert.Single(slide.Descendants<A.CustomGeometry>()).OuterXml);
    }

    private static MemoryStream CreateDeck(string guides, string paths, bool grouped = false)
    {
        const string namespaces = """
            xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            """;
        var shape = $"""
            <p:sp {namespaces}>
              <p:nvSpPr><p:cNvPr id="{ShapeId}" name="Guided shape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr>
                <a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>
                <a:custGeom>{guides}<a:pathLst>{paths}</a:pathLst></a:custGeom>
              </p:spPr>
              <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Shape</a:t></a:r></a:p></p:txBody>
            </p:sp>
            """;
        using var stream = new MemoryStream();
        stream.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!;
            var tree = slide.CommonSlideData!.ShapeTree!;
            if (grouped)
                tree.Append(new P.GroupShape($"""
                    <p:grpSp {namespaces}>
                      <p:nvGrpSpPr><p:cNvPr id="11" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                      <p:grpSpPr><a:xfrm flipH="1">
                        <a:off x="254000" y="381000"/><a:ext cx="5080000" cy="2540000"/>
                        <a:chOff x="0" y="0"/><a:chExt cx="2540000" cy="1270000"/>
                      </a:xfrm></p:grpSpPr>
                      {shape}
                    </p:grpSp>
                    """));
            else
                tree.Append(new P.Shape(shape));
            slide.Save();
        }
        return new MemoryStream(stream.ToArray());
    }
}
