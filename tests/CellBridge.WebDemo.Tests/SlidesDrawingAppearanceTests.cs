using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesDrawingAppearanceTests
{
    private const int ShapeId = SlidesTestDeck.TextShapeId;
    private const int PictureId = 8;
    private static readonly XNamespace Presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";

    [Fact]
    public void WritesAWholeLinearGradientAndAllowsReplacingItWithSolidColor()
    {
        using var source = Deck();
        var slide = Read(source);
        Assert.True(Project(source, ShapeId).Drawing!.CanEditGradient);
        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>($$$"""
            {"kind":"shapeGradient","slide":0,"slideId":{{{slide.SlideId}}},"shape":{{{ShapeId}}},
             "gradient":{"angle":135.125,"scaled":true,"stops":[{"offset":0,"color":"#332211"},
             {"offset":0.125,"color":"#abcdef80"},{"offset":0.125,"color":"#12345600"},{"offset":1,"color":"#040506"}]}}
            """, JsonSerializerOptions.Web)!;
        using var saved = Edit(source, edit);
        var gradient = Project(saved, ShapeId).Drawing!.Gradient!;
        Assert.Equal(135.125, gradient.Angle);
        Assert.True(gradient.Scaled);
        Assert.Equal(edit.Gradient!.Stops, gradient.Stops);

        var savedTree = NativeTree(saved, validate: true);
        var native = Properties(savedTree, ShapeId).Element(Drawing + "gradFill")!;
        Assert.Equal("8107500", (string?)native.Element(Drawing + "lin")!.Attribute("ang"));
        Assert.Equal("50196", (string?)native.Descendants(Drawing + "alpha").First().Attribute("val"));
        native.Remove();
        Assert.True(XNode.DeepEquals(NativeTree(source), savedTree));

        using var repeated = Edit(saved, edit);
        Assert.Equal(saved.ToArray(), repeated.ToArray());
        using var solid = Edit(saved, new("shapeFill", 0, ShapeId, Color: "#123456"));
        Assert.Null(Project(solid, ShapeId).Drawing!.Gradient);
        Assert.Equal("#123456", Project(solid, ShapeId).Drawing!.Fill);
        Assert.NotNull(Properties(NativeTree(solid, validate: true), ShapeId).Element(Drawing + "solidFill"));
    }

    [Theory]
    [InlineData(ShapeId, "horizontal", "flipH", "flipV")]
    [InlineData(PictureId, "vertical", "flipV", "flipH")]
    public void FlipsShapesAndPicturesByChangingOnlyTheRequestedAxis(int id, string axis, string attribute, string other)
    {
        using var source = Deck(tree =>
        {
            var transform = Assert.Single(tree.Descendants<A.Transform2D>(), item => item.Parent!.Parent is P.Shape == (id == ShapeId));
            transform.Rotation = 1_800_000;
            transform.SetAttribute(new(other, "", "1"));
        });
        var before = Project(source, id);
        Assert.True(before.Drawing!.CanFlip);
        var edit = new BrowserSlideEdit("flip", 0, id, Type: axis, SlideId: Read(source).SlideId);
        using var saved = Edit(source, edit);
        var after = Project(saved, id);
        Assert.True(after.Drawing!.CanFlip);
        Assert.True(after.Drawing.FlipHorizontal);
        Assert.True(after.Drawing.FlipVertical);
        Assert.Equal(30, after.Drawing.Rotation);
        Assert.Equal((before.X, before.Y, before.Width, before.Height), (after.X, after.Y, after.Width, after.Height));

        var savedTree = NativeTree(saved, validate: true);
        var flip = Properties(savedTree, id).Element(Drawing + "xfrm")!.Attribute(attribute);
        Assert.Equal("1", flip?.Value);
        flip!.Remove();
        Assert.True(XNode.DeepEquals(NativeTree(source), savedTree));
        using var restored = Edit(saved, edit);
        Assert.True(XNode.DeepEquals(NativeTree(source), NativeTree(restored, validate: true)));
    }

    [Fact]
    public void EditsGroupedCustomArtworkInPlaceAndKeepsThemeColorAndNativeAlpha()
    {
        using var source = Deck(tree => GroupArtwork(tree));
        var slide = Read(source);
        var before = Project(source, ShapeId);
        Assert.Equal([90u, 91u], Assert.IsType<uint[]>(before.GroupPath));
        Assert.True(before.Drawing!.CanEditGradient);
        Assert.True(before.Drawing.CanFlip);
        var gradient = before.Drawing.Gradient!;
        Assert.Equal([new(0, "#4f81bd"), new(.5, "#00ff0080"), new(1, "#0000ff")], gradient.Stops);

        using var painted = Edit(source, new("shapeGradient", 0, ShapeId, SlideId: slide.SlideId, Gradient: gradient with
        {
            Angle = 210, Scaled = false, Stops = [gradient.Stops[0], gradient.Stops[1] with { Offset = .25 }, gradient.Stops[2]]
        }));
        var expected = NativeTree(source);
        var updatedFill = Properties(expected, ShapeId).Element(Drawing + "gradFill")!;
        updatedFill.Element(Drawing + "lin")!.SetAttributeValue("ang", 12_600_000);
        updatedFill.Element(Drawing + "lin")!.SetAttributeValue("scaled", "0");
        updatedFill.Descendants(Drawing + "gs").ElementAt(1).SetAttributeValue("pos", 25_000);
        Assert.True(XNode.DeepEquals(expected, NativeTree(painted, validate: true)));

        using var flipped = Edit(painted, new("flip", 0, ShapeId, Type: "horizontal", SlideId: slide.SlideId));
        var after = Project(flipped, ShapeId);
        Assert.Equal(before.Drawing.Paths, after.Drawing!.Paths);
        Assert.Equal(before.GroupPath, after.GroupPath);
        Assert.Equal(210, after.Drawing.Gradient!.Angle);
        Assert.Equal(new(.25, "#00ff0080"), after.Drawing.Gradient.Stops[1]);
        Assert.Equal(-before.GroupMatrix!.A, after.GroupMatrix!.A, 8);
        Assert.Equal(-before.GroupMatrix.B, after.GroupMatrix.B, 8);
        Assert.Equal(before.GroupMatrix.C, after.GroupMatrix.C, 8);
        Assert.Equal(before.GroupMatrix.D, after.GroupMatrix.D, 8);
        Properties(expected, ShapeId).Element(Drawing + "xfrm")!.SetAttributeValue("flipH", "1");
        Assert.True(XNode.DeepEquals(expected, NativeTree(flipped, validate: true)));

        using var solid = Edit(flipped, new("shapeFill", 0, ShapeId, Color: "#123456"));
        Assert.Equal("#123456", Project(solid, ShapeId).Drawing!.Fill);
        Assert.Null(Project(solid, ShapeId).Drawing!.Gradient);
    }

    [Theory]
    [InlineData("shape lock")]
    [InlineData("ancestor lock")]
    [InlineData("ambiguous shape")]
    [InlineData("ambiguous group")]
    [InlineData("hidden group")]
    [InlineData("path gradient")]
    public void RejectsIneligibleGroupedArtwork(string reason)
    {
        using var source = Deck(tree => GroupArtwork(tree, reason));
        var slide = Read(source);
        var drawing = slide.Shapes.SingleOrDefault(shape => shape.Id == ShapeId)?.Drawing;
        if (drawing is not null)
        {
            var json = JsonSerializer.SerializeToElement(drawing, JsonSerializerOptions.Web);
            Assert.False(json.TryGetProperty("canEditGradient", out _));
            Assert.False(json.TryGetProperty("canFlip", out _));
        }
        Assert.Throws<InvalidDataException>(() => Edit(source, new("shapeGradient", 0, ShapeId,
            SlideId: slide.SlideId, Gradient: DefaultGradient())));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("flip", 0, ShapeId, Type: "vertical", SlideId: slide.SlideId)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("shapeFill", 0, ShapeId, Color: "#123456")));
    }

    [Fact]
    public void RejectsWrongTargetsAndInvalidGradientOrFlipValues()
    {
        using var source = Deck();
        var id = Read(source).SlideId;
        var edit = new BrowserSlideEdit("shapeGradient", 0, ShapeId, SlideId: id, Gradient: DefaultGradient());
        foreach (var invalid in new[]
        {
            edit with { SlideId = null }, edit with { SlideId = id + 1 }, edit with { Shape = PictureId },
            edit with { Gradient = edit.Gradient! with { Angle = double.NaN } },
            edit with { Gradient = edit.Gradient! with { Angle = 360.001 } },
            edit with { Gradient = edit.Gradient! with { Stops = [new(0, "#112233")] } },
            edit with { Gradient = edit.Gradient! with { Stops = [new(.5, "#112233"), new(.4, "#112233")] } },
            edit with { Gradient = edit.Gradient! with { Stops = [new(0, "#112233"), new(1.1, "#112233")] } },
            edit with { Gradient = edit.Gradient! with { Stops = [new(0, "#112233"), new(1, "#112233zz")] } },
            edit with { Gradient = edit.Gradient! with { Stops = [new(0, "#112233"), null!] } },
            new("flip", 0, ShapeId, Type: "both", SlideId: id),
            new("flip", 0, ShapeId, Type: "horizontal", SlideId: id, X: 0),
            new("flip", 0, ShapeId, Type: "horizontal", SlideId: id, Gradient: DefaultGradient())
        })
            Assert.Throws<InvalidDataException>(() => Edit(source, invalid));
    }

    [Theory]
    [InlineData("""{"angle":0,"stops":[]}""")]
    [InlineData("""{"angle":"0","scaled":true,"stops":[]}""")]
    [InlineData("""{"angle":0,"scaled":false,"stops":[{"offset":"0","color":"#123456"}]}""")]
    [InlineData("""{"angle":0,"scaled":false,"stops":[{"color":"#123456"}]}""")]
    [InlineData("""{"angle":0,"scaled":false,"stops":[{"offset":0}]}""")]
    [InlineData("""{"angle":0,"scaled":false,"stops":[{"offset":0,"color":"#123456","alpha":50}]}""")]
    public void RequiresStrictGradientJson(string json) =>
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserSlideGradient>(json, JsonSerializerOptions.Web));

    private static BrowserSlideGradient DefaultGradient() => new(45, true, [new(0, "#112233"), new(1, "#445566")]);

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

    private static BrowserSlide Read(MemoryStream stream)
    {
        stream.Position = 0;
        return Assert.Single(BrowserSlides.Read(stream).Slides);
    }

    private static BrowserShape Project(MemoryStream stream, int id) => Assert.Single(Read(stream).Shapes, shape => shape.Id == id);

    private static MemoryStream Edit(MemoryStream stream, BrowserSlideEdit edit)
    {
        stream.Position = 0;
        return BrowserSlides.Author(stream, edit);
    }

    private static XElement NativeTree(MemoryStream stream, bool validate = false)
    {
        stream.Position = 0;
        using var document = PresentationDocument.Open(stream, false);
        if (validate)
            Assert.Empty(new OpenXmlValidator().Validate(document));
        return XElement.Parse(Tree(document).OuterXml);
    }

    private static P.ShapeTree Tree(PresentationDocument document) =>
        Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.CommonSlideData!.ShapeTree!;

    private static XElement Properties(XElement tree, int id) =>
        Assert.Single(tree.Descendants(Presentation + "cNvPr"), identity => (int?)identity.Attribute("id") == id)
            .Parent!.Parent!.Element(Presentation + "spPr")!;

    private static void GroupArtwork(P.ShapeTree tree, string? reason = null)
    {
        var shape = Assert.Single(tree.Elements<P.Shape>());
        shape.Remove();
        var gradientMode = reason == "path gradient" ? """<a:path path="circle"/>""" : """<a:lin ang="2700000" scaled="1"/>""";
        shape.ShapeProperties = new P.ShapeProperties($$"""
            <p:spPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:xfrm rot="5400000"><a:off x="190500" y="165100"/><a:ext cx="254000" cy="101600"/></a:xfrm>
              <a:custGeom><a:pathLst>
                <a:path w="100" h="100"><a:moveTo><a:pt x="0" y="0"/></a:moveTo>
                <a:lnTo><a:pt x="100" y="0"/></a:lnTo><a:lnTo><a:pt x="90" y="100"/></a:lnTo><a:close/></a:path>
              </a:pathLst></a:custGeom>
              <a:gradFill rotWithShape="1"><a:gsLst>
                <a:gs pos="0"><a:schemeClr val="accent1"/></a:gs>
                <a:gs pos="50000"><a:srgbClr val="00FF00"><a:alpha val="50000"/></a:srgbClr></a:gs>
                <a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs>
              </a:gsLst>{{gradientMode}}</a:gradFill>
            </p:spPr>
            """);
        var group = new P.GroupShape("""
            <p:grpSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:nvGrpSpPr><p:cNvPr id="90" name="Outer"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
              <p:grpSpPr><a:xfrm rot="5400000" flipH="1">
                <a:off x="1270000" y="1270000"/><a:ext cx="3810000" cy="2540000"/>
                <a:chOff x="127000" y="254000"/><a:chExt cx="1905000" cy="2540000"/>
              </a:xfrm></p:grpSpPr>
              <p:grpSp>
                <p:nvGrpSpPr><p:cNvPr id="91" name="Inner"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                <p:grpSpPr><a:xfrm flipV="1">
                  <a:off x="381000" y="508000"/><a:ext cx="762000" cy="508000"/>
                  <a:chOff x="63500" y="127000"/><a:chExt cx="762000" cy="254000"/>
                </a:xfrm></p:grpSpPr>
              </p:grpSp>
            </p:grpSp>
            """);
        var inner = Assert.Single(group.Elements<P.GroupShape>());
        inner.Append(shape);
        switch (reason)
        {
            case "shape lock":
                shape.NonVisualShapeProperties!.NonVisualShapeDrawingProperties!.ShapeLocks = new A.ShapeLocks { NoRotation = true };
                break;
            case "ancestor lock":
                group.NonVisualGroupShapeProperties!.NonVisualGroupShapeDrawingProperties!.GroupShapeLocks =
                    new A.GroupShapeLocks { NoRotation = true };
                break;
            case "ambiguous shape":
                var sibling = (P.Shape)shape.CloneNode(true);
                sibling.NonVisualShapeProperties!.NonVisualDrawingProperties!.Hidden = true;
                inner.Append(sibling);
                break;
            case "ambiguous group":
                inner.NonVisualGroupShapeProperties!.NonVisualDrawingProperties!.Id = 90;
                break;
            case "hidden group":
                group.NonVisualGroupShapeProperties!.NonVisualDrawingProperties!.Hidden = true;
                break;
        }
        tree.Append(group);
    }
}
