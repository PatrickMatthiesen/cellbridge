using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesConnectorTests
{
    // Expected paths evaluated from ECMA-376 Part 1 presetShapeDefinitions.xml.
    [Theory]
    [InlineData("bentConnector2", 0, "M0 0 L100 0 L100 40")]
    [InlineData("bentConnector3", 1, "M0 0 L-25 0 L-25 40 L100 40")]
    [InlineData("bentConnector4", 2, "M0 0 L-25 0 L-25 50 L100 50 L100 40")]
    [InlineData("bentConnector5", 3, "M0 0 L-25 0 L-25 50 L75 50 L75 40 L100 40")]
    [InlineData("curvedConnector2", 0, "M0 0 C50 0 100 20 100 40")]
    [InlineData("curvedConnector3", 1, "M0 0 C-12.5 0 -25 10 -25 20 C-25 30 37.5 40 100 40")]
    [InlineData("curvedConnector4", 2, "M0 0 C-12.5 0 -25 12.5 -25 25 C-25 37.5 6.25 50 37.5 50 C68.75 50 100 45 100 40")]
    [InlineData("curvedConnector5", 3, "M0 0 C-12.5 0 -25 12.5 -25 25 C-25 37.5 0 50 25 50 C50 50 75 47.5 75 45 C75 42.5 87.5 40 100 40")]
    public void ProjectsOpenUnfilledConnectorPaths(string preset, int count, string expected)
    {
        int[] values = [-25_000, 125_000, 75_000];
        var guides = string.Concat(values.Take(count).Select((value, index) =>
            $"""<a:gd name="adj{index + 1}" fmla="val {value}"/>""").Reverse());
        using var source = Deck(Connector(preset, guides));
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        Assert.False(slide.HasUnsupportedContent);
        var drawing = Drawing(slide);
        Assert.Equal(preset, drawing.Geometry);
        var path = Assert.Single(drawing.Paths!);
        Assert.Equal(expected, path.Data.TrimEnd());
        Assert.False(path.Fill);
        Assert.True(path.Stroke);
    }

    [Theory]
    [InlineData("bentConnector4", 100, 0, "M0 0 L50 0 L50 0 L100 0 L100 0")]
    [InlineData("bentConnector4", 0, 40, "M0 0 L0 0 L0 20 L0 20 L0 40")]
    [InlineData("curvedConnector2", 100, 0, "M0 0 C50 0 100 0 100 0")]
    [InlineData("curvedConnector2", 0, 40, "M0 0 C0 0 0 20 0 40")]
    public void ProjectsConnectorsWithOneZeroExtent(string preset, int width, int height, string expected)
    {
        using var source = Deck(Connector(preset, width: width, height: height));
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        Assert.False(slide.HasUnsupportedContent);
        Assert.Equal(expected, Assert.Single(Drawing(slide).Paths!).Data.TrimEnd());
    }

    [Theory]
    [InlineData("adj1", "*/ w 1 2")]
    [InlineData("adj1", "val -2147483648")]
    [InlineData("adj2", "val 25000")]
    public void InvalidAdjustmentUsesDefaultConnectorGeometry(string name, string formula)
    {
        using var source = Deck(Connector("bentConnector3", $"""<a:gd name="{name}" fmla="{formula}"/>"""));
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        Assert.True(slide.HasUnsupportedContent);
        Assert.Equal("M0 0 L50 0 L50 40 L100 40", Assert.Single(Drawing(slide).Paths!).Data.TrimEnd());
    }

    [Fact]
    public void ConnectorSurvivesSavingTextElsewhereOnTheSlide()
    {
        using var source = Deck(Connector("curvedConnector5", """<a:gd name="adj3" fmla="val 75000"/>"""));
        var drawing = Drawing(Assert.Single(BrowserSlides.Read(source).Slides));
        Assert.Equal("#123456", drawing.Stroke);
        Assert.Equal(2, drawing.StrokeWidth);
        Assert.Equal("dash", drawing.Dash);
        Assert.Equal("triangle", drawing.Head);
        Assert.Equal("arrow", drawing.Tail);
        Assert.Equal(30, drawing.Rotation);
        Assert.True(drawing.FlipHorizontal);
        Assert.True(drawing.FlipVertical);

        source.Position = 0;
        using var saved = BrowserSlides.Apply(source, [new(0, SlidesTestDeck.TextShapeId, 0, "Updated title")]);
        var reopened = Assert.Single(BrowserSlides.Read(saved).Slides);
        Assert.False(reopened.HasUnsupportedContent);
        Assert.Equal("Updated title", Assert.Single(Assert.Single(reopened.Shapes,
            shape => shape.Id == SlidesTestDeck.TextShapeId).Paragraphs).Text);
        var updated = Drawing(reopened);
        Assert.Equal(drawing with { Paths = null }, updated with { Paths = null });
        Assert.Equal(Assert.Single(drawing.Paths!), Assert.Single(updated.Paths!));

        source.Position = saved.Position = 0;
        using var before = PresentationDocument.Open(source, false);
        using var after = PresentationDocument.Open(saved, false);
        Assert.Empty(new OpenXmlValidator().Validate(after));
        Assert.True(XNode.DeepEquals(ConnectorXml(before), ConnectorXml(after)));
    }

    private static XElement ConnectorXml(PresentationDocument document) =>
        XElement.Parse(Assert.Single(Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!
            .Descendants<P.ConnectionShape>()).OuterXml);

    private static BrowserSlideDrawing Drawing(BrowserSlide slide) =>
        Assert.IsType<BrowserSlideDrawing>(Assert.Single(slide.Shapes, shape => shape.Id == 20).Drawing);

    private static MemoryStream Deck(P.ConnectionShape connector)
    {
        var stream = new MemoryStream();
        stream.Write(SlidesTestDeck.CreateWithContent());
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!;
            var tree = slide.CommonSlideData!.ShapeTree!;
            Assert.Single(tree.Descendants<A.Field>()).Parent!.Remove();
            tree.Append(connector);
            slide.Save();
        }
        stream.Position = 0;
        return stream;
    }

    private static P.ConnectionShape Connector(string preset, string guides = "", int width = 100, int height = 40) => new($"""
        <p:cxnSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <p:nvCxnSpPr><p:cNvPr id="20" name="Connector"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>
          <p:spPr>
            <a:xfrm rot="1800000" flipH="1" flipV="1">
              <a:off x="0" y="0"/><a:ext cx="{width * 12700}" cy="{height * 12700}"/>
            </a:xfrm>
            <a:prstGeom prst="{preset}"><a:avLst>{guides}</a:avLst></a:prstGeom>
            <a:solidFill><a:srgbClr val="2468AC"/></a:solidFill>
            <a:ln w="25400">
              <a:solidFill><a:srgbClr val="123456"/></a:solidFill><a:prstDash val="dash"/>
              <a:headEnd type="triangle"/><a:tailEnd type="arrow"/>
            </a:ln>
          </p:spPr>
        </p:cxnSp>
        """);
}
