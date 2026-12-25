using DocumentFormat.OpenXml.Packaging;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesArcTests
{
    private const string Move = """<a:moveTo><a:pt x="60" y="50"/></a:moveTo>""";
    private const string SiblingPath = """
        <a:path w="100" h="100"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="1" y="1"/></a:lnTo></a:path>
        """;

    [Theory]
    [InlineData(0, 5_400_000, "A40 10 0 0 1 80 60 ")]
    [InlineData(0, -5_400_000, "A40 10 0 0 0 80 40 ")]
    [InlineData(0, 10_800_000, "A40 10 0 0 1 40 50 ")]
    [InlineData(0, 16_200_000, "A40 10 0 1 1 80 40 ")]
    [InlineData(0, -16_200_000, "A40 10 0 1 0 80 60 ")]
    [InlineData(0, 21_600_000, "A40 10 0 0 1 40 50 A40 10 0 0 1 120 50 ")]
    [InlineData(0, -21_600_000, "A40 10 0 0 0 40 50 A40 10 0 0 0 120 50 ")]
    [InlineData(2_700_000, 21_600_000, "A40 10 0 0 1 84.222912 32.111456 A40 10 0 0 1 120 50 ")]
    [InlineData(2_700_000, 2_700_000, "A40 10 0 0 1 102.111456 51.055728 ")]
    [InlineData(-2_700_000, 5_400_000, "A40 10 0 0 1 120 67.888544 ")]
    [InlineData(29_700_000, 5_400_000, "A40 10 0 0 1 120 32.111456 ")]
    [InlineData(2_700_000, 0, "")]
    public void ProjectsNumericArcsInPathCoordinates(int start, int sweep, string arc)
    {
        var (slide, paths) = ReadPaths(Move + Arc(start, sweep));
        Assert.False(slide.HasUnsupportedContent);
        Assert.Equal(new BrowserSlidePath($"M120 50 {arc}", false, true), Assert.Single(paths));
    }

    [Fact]
    public void ProjectsArcsWithBuiltInRadiiAndAngles()
    {
        var (slide, paths) = ReadPaths(Move + """<a:arcTo wR="wd5" hR="hd5" stAng="cd4" swAng="cd4"/>""");
        Assert.False(slide.HasUnsupportedContent);
        Assert.Equal("M120 50 A40 20 0 0 1 80 30 ", Assert.Single(paths).Data);
    }

    [Fact]
    public void UsesPreviousEndpointAndRestoresEachSubpathStartOnClose()
    {
        var (slide, paths) = ReadPaths($"""
            <a:moveTo><a:pt x="10" y="10"/></a:moveTo>
            <a:cubicBezTo><a:pt x="15" y="10"/><a:pt x="25" y="20"/><a:pt x="30" y="20"/></a:cubicBezTo>
            {Arc(0, 5_400_000, 10)}
            {Arc(5_400_000, -5_400_000, 10)}
            <a:close/>
            {Arc(0, 5_400_000, 10)}
            <a:moveTo><a:pt x="80" y="60"/></a:moveTo>
            <a:quadBezTo><a:pt x="90" y="70"/><a:pt x="80" y="80"/></a:quadBezTo>
            {Arc(0, 5_400_000, 10)}
            <a:close/>
            {Arc(0, 5_400_000, 10)}
            """);
        Assert.False(slide.HasUnsupportedContent);
        Assert.Equal("M20 10 C30 10 50 20 60 20 A20 10 0 0 1 40 30 A20 10 0 0 0 60 20 ZA20 10 0 0 1 0 20 " +
            "M160 60 Q180 70 160 80 A20 10 0 0 1 140 90 ZA20 10 0 0 1 140 70 ", Assert.Single(paths).Data);
    }

    [Theory]
    [InlineData("unknownRadius", "10", "0", "5400000")]
    [InlineData("20", "10", "unknownAngle", "5400000")]
    [InlineData("20", "10", "0", "swGuide")]
    [InlineData("20", "0", "0", "5400000")]
    [InlineData("-20", "10", "0", "5400000")]
    [InlineData("1601", "10", "0", "5400000")]
    [InlineData("20", "10", "0", "21600001")]
    [InlineData("20", "10", "0", "-2147483648")]
    public void InvalidArcKeepsSupportedSiblingPath(string radiusX, string radiusY, string start, string sweep)
    {
        var (slide, paths) = ReadPaths(Move + $"""<a:arcTo wR="{radiusX}" hR="{radiusY}" stAng="{start}" swAng="{sweep}"/>""",
            SiblingPath);
        Assert.True(slide.HasUnsupportedContent);
        Assert.Equal(new BrowserSlidePath("M0 0 L2 1 ", true, true), Assert.Single(paths));
    }

    [Fact]
    public void ArcWithoutCurrentPointKeepsSupportedSiblingPath()
    {
        var (slide, paths) = ReadPaths(Arc(0, 5_400_000), SiblingPath);
        Assert.True(slide.HasUnsupportedContent);
        Assert.Equal("M0 0 L2 1 ", Assert.Single(paths).Data);
    }

    private static string Arc(int start, int sweep, int radiusX = 20) =>
        FormattableString.Invariant($"""<a:arcTo wR="{radiusX}" hR="10" stAng="{start}" swAng="{sweep}"/>""");

    private static (BrowserSlide Slide, BrowserSlidePath[] Paths) ReadPaths(string commands, string siblingPath = "")
    {
        using var stream = new MemoryStream();
        stream.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, true))
        {
            var source = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!;
            source.CommonSlideData!.ShapeTree!.Append(new P.Shape($"""
                <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvSpPr><p:cNvPr id="12" name="Arc"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                  <p:spPr>
                    <a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>
                    <a:custGeom><a:pathLst>
                      <a:path w="100" h="100" fill="none">{commands}</a:path>
                      {siblingPath}
                    </a:pathLst></a:custGeom>
                  </p:spPr>
                </p:sp>
                """));
            source.Save();
        }

        stream.Position = 0;
        var slide = Assert.Single(BrowserSlides.Read(stream).Slides);
        var shape = Assert.Single(slide.Shapes, shape => shape.Id == 12);
        var drawing = Assert.IsType<BrowserSlideDrawing>(shape.Drawing);
        Assert.Equal("custom", drawing.Geometry);
        return (slide, Assert.IsType<BrowserSlidePath[]>(drawing.Paths));
    }
}
