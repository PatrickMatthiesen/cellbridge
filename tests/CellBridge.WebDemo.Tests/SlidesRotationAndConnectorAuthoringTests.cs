using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesRotationAndConnectorAuthoringTests
{
    [Theory]
    [InlineData(SlidesTestDeck.TextShapeId, 73.125, 4_387_500)]
    [InlineData(8, 360, 0)]
    public void RotationUpdatesOnlyTheNativeAngleAndRetainsFlips(int id, double angle, int nativeAngle)
    {
        using var source = Deck(tree =>
        {
            foreach (var transform in tree.Descendants<A.Transform2D>())
            {
                transform.Rotation = 1_800_000;
                transform.HorizontalFlip = true;
                transform.VerticalFlip = true;
            }
        });
        var before = Project(source, id);
        Assert.True(before.Drawing!.CanRotate);
        Assert.Equal(30, before.Drawing.Rotation);

        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>(JsonSerializer.Serialize(new
        {
            kind = "rotate", slide = 0, shape = id, rotation = angle
        }), JsonSerializerOptions.Web)!;
        using var saved = Edit(source, edit);
        var after = Project(saved, id);
        Assert.True(after.Drawing!.CanRotate);
        Assert.True(after.Drawing.FlipHorizontal);
        Assert.True(after.Drawing.FlipVertical);
        Assert.Equal(nativeAngle / 60_000d, after.Drawing.Rotation);
        Assert.Equal((before.X, before.Y, before.Width, before.Height), (after.X, after.Y, after.Width, after.Height));

        using var original = Open(source);
        using var updated = Open(saved);
        Assert.Empty(new OpenXmlValidator().Validate(updated));
        var expected = XElement.Parse(Tree(original).OuterXml);
        XNamespace presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var native = Assert.Single(expected.Descendants(presentation + "cNvPr"), element => (int?)element.Attribute("id") == id);
        Assert.Single(native.Parent!.Parent!.Descendants(drawing + "xfrm")).SetAttributeValue("rot", nativeAngle);
        Assert.True(XNode.DeepEquals(expected, XElement.Parse(Tree(updated).OuterXml)));

        using var unchanged = Edit(saved, edit);
        Assert.Equal(saved.ToArray(), unchanged.ToArray());
    }

    [Fact]
    public void RejectsRotationForLockedAndGroupedObjectsAndOmitsTheirCapability()
    {
        using var source = Deck(tree =>
        {
            var shape = Assert.Single(tree.Elements<P.Shape>());
            shape.NonVisualShapeProperties!.NonVisualShapeDrawingProperties!.Append(new A.ShapeLocks { NoRotation = true });
            var picture = Assert.Single(tree.Elements<P.Picture>());
            picture.Remove();
            var group = new P.GroupShape("""
                <p:grpSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvGrpSpPr><p:cNvPr id="9" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                  <p:grpSpPr><a:xfrm>
                    <a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/>
                    <a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="1270000"/>
                  </a:xfrm></p:grpSpPr>
                </p:grpSp>
                """);
            group.Append(picture);
            tree.Append(group);
        });

        foreach (var id in new[] { SlidesTestDeck.TextShapeId, 8 })
        {
            var drawing = Project(source, id).Drawing!;
            Assert.False(drawing.CanRotate);
            Assert.False(JsonSerializer.SerializeToElement(drawing, JsonSerializerOptions.Web).TryGetProperty("canRotate", out _));
            Assert.Throws<InvalidDataException>(() => Edit(source, new("rotate", 0, id, Rotation: 90)));
        }
    }

    [Fact]
    public void RejectsPicturesWithUnsupportedGeometry()
    {
        using var source = Deck(tree =>
            Assert.Single(Assert.Single(tree.Elements<P.Picture>()).Descendants<A.PresetGeometry>()).Preset = A.ShapeTypeValues.Ellipse);
        Assert.False(Project(source, 8).Drawing!.CanRotate);
        Assert.Throws<InvalidDataException>(() => Edit(source, new("rotate", 0, 8, Rotation: 30)));
    }

    [Theory]
    [InlineData(-0.1)]
    [InlineData(360.1)]
    [InlineData(double.NaN)]
    [InlineData(double.PositiveInfinity)]
    public void RejectsInvalidRotation(double angle)
    {
        using var source = Deck();
        Assert.Throws<InvalidDataException>(() => Edit(source, new("rotate", 0, 7, Rotation: angle)));
    }

    [Fact]
    public void RejectsUnrelatedRotationPropertiesAndStringAngles()
    {
        using var source = Deck();
        Assert.Throws<InvalidDataException>(() => Edit(source, new("rotate", 0, 7)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("rotate", 0, 7, X: 0, Rotation: 90)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("transform", 0, 7, X: 0, Rotation: 90)));
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserSlideEdit>(
            """{"kind":"rotate","slide":0,"shape":7,"rotation":"90"}""", JsonSerializerOptions.Web));
    }

    [Theory]
    [InlineData("line", null, null)]
    [InlineData("lineArrow", null, "triangle")]
    [InlineData("lineDoubleArrow", "triangle", "triangle")]
    public void InsertsMovesAndCopiesNativeStraightConnectors(string type, string? head, string? tail)
    {
        using var source = Deck();
        using var inserted = Edit(source, new("insertShape", 0, Type: type, Color: "#0189aB"));
        inserted.Position = 0;
        var connector = BrowserSlides.Read(inserted).Slides[0].Shapes[^1];
        Assert.Empty(connector.Paragraphs);
        var drawing = Assert.IsType<BrowserSlideDrawing>(connector.Drawing);
        Assert.Equal("line", drawing.Geometry);
        Assert.Equal("#0189ab", drawing.Stroke);
        Assert.Equal(2, drawing.StrokeWidth);
        Assert.Null(drawing.Fill);
        Assert.Equal((head, tail), (drawing.Head, drawing.Tail));
        Assert.True(drawing.CanCopyLine);
        Assert.False(drawing.CanRotate);

        using var moved = Edit(inserted, new("transform", 0, connector.Id, X: 24, Y: 48));
        Assert.Equal((24d, 48d), (Project(moved, connector.Id).X, Project(moved, connector.Id).Y));
        using var copied = Edit(moved, new("copyObject", 0, connector.Id));
        copied.Position = 0;
        var copy = BrowserSlides.Read(copied).Slides[0].Shapes[^1];
        Assert.NotEqual(connector.Id, copy.Id);
        Assert.Equal((36d, 60d, connector.Width, connector.Height), (copy.X, copy.Y, copy.Width, copy.Height));
        Assert.Equal(drawing, copy.Drawing);

        using var native = Open(copied);
        Assert.Empty(new OpenXmlValidator().Validate(native));
        var connectors = Tree(native).Elements<P.ConnectionShape>().ToArray();
        Assert.Equal(2, connectors.Length);
        Assert.All(connectors, element => Assert.Equal(A.ShapeTypeValues.StraightConnector1,
            Assert.Single(element.Descendants<A.PresetGeometry>()).Preset!.Value));
    }

    [Fact]
    public void RejectsConnectorTextInvalidColorsAndAttachedConnectorEdits()
    {
        using var source = Deck(tree => tree.Append(new P.ConnectionShape("""
            <p:cxnSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:nvCxnSpPr><p:cNvPr id="10" name="Connector"/>
                <p:cNvCxnSpPr><a:stCxn id="7" idx="0"/></p:cNvCxnSpPr><p:nvPr/>
              </p:nvCxnSpPr>
              <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12700" cy="12700"/></a:xfrm>
                <a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>
              </p:spPr>
            </p:cxnSp>
            """)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("insertShape", 0, Type: "line", Text: "Label")));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("insertShape", 0, Type: "lineArrow", Color: "none")));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("transform", 0, 10, X: 10)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("copyObject", 0, 10)));
    }

    private static MemoryStream Deck(Action<P.ShapeTree>? configure = null)
    {
        var stream = new MemoryStream();
        stream.Write(SlidesTestDeck.CreateWithContent());
        stream.Position = 0;
        if (configure is not null)
        {
            using var document = PresentationDocument.Open(stream, true);
            configure(Tree(document));
        }
        return stream;
    }

    private static BrowserShape Project(MemoryStream stream, int id)
    {
        stream.Position = 0;
        return Assert.Single(BrowserSlides.Read(stream).Slides[0].Shapes, shape => shape.Id == id);
    }

    private static MemoryStream Edit(MemoryStream stream, BrowserSlideEdit edit)
    {
        stream.Position = 0;
        return BrowserSlides.Author(stream, edit);
    }

    private static PresentationDocument Open(MemoryStream stream)
    {
        stream.Position = 0;
        return PresentationDocument.Open(stream, false);
    }

    private static P.ShapeTree Tree(PresentationDocument document) =>
        Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.CommonSlideData!.ShapeTree!;
}
