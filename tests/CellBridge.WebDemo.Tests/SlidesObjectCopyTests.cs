using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesObjectCopyTests
{
    [Fact]
    public void CopiesAnEditableTextBoxAndPreservesTheOriginalNativeText()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>(
            """{"kind":"copyObject","slide":0,"shape":7}""", JsonSerializerOptions.Web)!;
        using var copied = Edit(source, edit);
        var shape = Read(copied).Slides[0].Shapes[^1];
        Assert.NotEqual(SlidesTestDeck.TextShapeId, shape.Id);
        Assert.Equal((84d, 84d, 432d, 72d), (shape.X, shape.Y, shape.Width, shape.Height));
        Assert.Equal("Original title", shape.Paragraphs[0].Text);
        Assert.False(shape.Paragraphs[0].ReadOnly);

        copied.Position = 0;
        using var edited = BrowserSlides.Apply(copied, [new(0, shape.Id, 0, "Changed copy")]);
        var shapes = Read(edited).Slides[0].Shapes;
        Assert.Equal("Original title", shapes.Single(item => item.Id == SlidesTestDeck.TextShapeId).Paragraphs[0].Text);
        Assert.Equal("Changed copy", shapes.Single(item => item.Id == shape.Id).Paragraphs[0].Text);

        using var original = Open(source);
        using var document = OpenValidated(edited);
        var originalShape = Assert.Single(Tree(SlidesTestDeck.OrderedSlides(original)[0]).Elements<P.Shape>());
        var nativeShapes = Tree(SlidesTestDeck.OrderedSlides(document)[0]).Elements<P.Shape>().ToArray();
        Assert.True(XNode.DeepEquals(XElement.Parse(originalShape.OuterXml), XElement.Parse(nativeShapes[0].OuterXml)));
        Assert.NotEqual(nativeShapes[0].Descendants<A.Field>().Single().Id!.Value,
            nativeShapes[1].Descendants<A.Field>().Single().Id!.Value);
    }

    [Fact]
    public void ClampsTheDefaultSameSlideOffsetAndMakesTheNewShapeIndependentlyStyleable()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        var deck = Read(source);
        using var inserted = Edit(source, new("insertShape", 0, X: deck.Width - 45, Y: deck.Height - 45, Width: 40,
            Height: 40, Type: "ellipse", Color: "#abcdef"));
        var original = Read(inserted).Slides[0].Shapes[^1];
        using var copied = Edit(inserted, new("copyObject", 0, original.Id, Target: 0));
        var copy = Read(copied).Slides[0].Shapes[^1];
        Assert.Equal((deck.Width - 40, deck.Height - 40, 40d, 40d), (copy.X, copy.Y, copy.Width, copy.Height));
        Assert.Equal("ellipse", copy.Drawing?.Geometry);
        using var filled = Edit(copied, new("shapeFill", 0, copy.Id, Color: "none"));
        using var outlined = Edit(filled, new("shapeOutline", 0, copy.Id, Color: "#123abc"));
        var shapes = Read(outlined).Slides[0].Shapes;
        Assert.Equal("#abcdef", shapes.Single(shape => shape.Id == original.Id).Drawing?.Fill);
        Assert.Null(shapes[^1].Drawing?.Fill);
        Assert.Equal("#123abc", shapes[^1].Drawing?.Stroke);
        using var document = OpenValidated(outlined);
        var properties = Tree(SlidesTestDeck.OrderedSlides(document)[0]).Elements<P.Shape>().Last().ShapeProperties!;
        Assert.Equal(["xfrm", "prstGeom", "noFill", "ln"], properties.ChildElements.Select(child => child.LocalName));
    }

    [Fact]
    public void CopiesANativeTableAcrossSlidesAndEditsTheCopyIndependently()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var twoSlides = Edit(source, new("slideInsert", 0));
        using var table = Edit(twoSlides, new("tableInsert", 0, X: 24, Y: 48, Rows: 2, Columns: 3));
        var id = TableShape(table, 0).Id;
        using var filled = Edit(table, new("tableFill", 0, id, Row: 1, Column: 2, Color: "#abc123"));
        using var labeled = Edit(filled, new("tableText", 0, id, Text: "Sales", Row: 1, Column: 2));
        using var copied = Edit(labeled, new("copyObject", 0, id, X: 50.5, Y: 60, Target: 1));
        var copy = TableShape(copied, 1);
        Assert.NotEqual(id, copy.Id);
        Assert.Equal((50.5, 60d), (copy.X, copy.Y));
        Assert.True(copy.Table!.CanEdit);
        Assert.Equal(TableShape(labeled, 0).Table!.Columns, copy.Table.Columns);
        Assert.Equal("#abc123", copy.Table.Rows[1].Cells[2].Fill);
        Assert.Equal("Sales", copy.Table.Rows[1].Cells[2].Text);
        using var edited = Edit(copied, new("tableText", 1, copy.Id, Text: "Forecast", Row: 1, Column: 2));
        Assert.Equal("Sales", TableShape(edited, 0).Table!.Rows[1].Cells[2].Text);
        Assert.Equal("Forecast", TableShape(edited, 1).Table!.Rows[1].Cells[2].Text);
        using var document = OpenValidated(edited);
        var slides = SlidesTestDeck.OrderedSlides(document);
        Assert.All(slides, slide => Assert.Single(slide.Slide!.Descendants<A.Table>()));
    }

    [Fact]
    public void RepointsAnEmbeddedPictureWithoutOverwritingTheDestinationsImageRelationship()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var twoSlides = Edit(source, new("slideInsert", 0));
        using var withCollision = WithPackage(twoSlides, document =>
        {
            var slides = SlidesTestDeck.OrderedSlides(document);
            var picture = (P.Picture)Assert.Single(Tree(slides[0]).Elements<P.Picture>()).CloneNode(true);
            var embed = Assert.Single(picture.Descendants<A.Blip>()).Embed!.Value!;
            var otherImage = slides[1].AddImagePart(ImagePartType.Png, embed);
            using var png = new MemoryStream(Convert.FromBase64String(SlidesTestDeck.PixelBase64));
            otherImage.FeedData(png);
            picture.NonVisualPictureProperties!.NonVisualDrawingProperties!.Id = 12;
            Tree(slides[1]).Append(picture);
        });
        using var copied = Edit(withCollision, new("copyObject", 0, 8, Target: 1));
        var preview = Read(copied);
        var original = preview.Slides[0].Shapes.Single(shape => shape.Id == 8);
        var copy = preview.Slides[1].Shapes[^1];
        Assert.Equal((original.X, original.Y, original.Width, original.Height), (copy.X, copy.Y, copy.Width, copy.Height));
        Assert.NotNull(copy.Drawing?.Image);
        Assert.NotEqual(copy.Id, original.Id);
        using var document = OpenValidated(copied);
        var slides = SlidesTestDeck.OrderedSlides(document);
        SlidesTestDeck.AssertOriginalSlide(slides[0], "Original title");
        var originalId = Assert.Single(slides[0].Slide!.Descendants<A.Blip>()).Embed!.Value!;
        var embeds = slides[1].Slide!.Descendants<A.Blip>().Select(blip => blip.Embed!.Value!).ToArray();
        Assert.Equal(originalId, embeds[0]);
        Assert.NotEqual(originalId, embeds[1]);
        Assert.NotEqual(slides[0].GetPartById(originalId).Uri, slides[1].GetPartById(embeds[0]).Uri);
        Assert.Equal(slides[0].GetPartById(originalId).Uri, slides[1].GetPartById(embeds[1]).Uri);
    }

    [Fact]
    public void StylesAShapeAndRestoresTheInheritedBackgroundWithoutChangingOtherProperties()
    {
        using var template = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var source = WithPackage(template, document =>
        {
            var slide = SlidesTestDeck.OrderedSlides(document)[0];
            slide.SlideLayoutPart!.SlideLayout!.CommonSlideData!.Background = new P.Background(
                new P.BackgroundProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "123456" })));
            var properties = Assert.Single(Tree(slide).Elements<P.Shape>()).ShapeProperties!;
            properties.Append(new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "000000" }),
                new A.PresetDash { Val = A.PresetLineDashValues.Dash }) { Width = 25_400 }, new A.EffectList());
        });
        const int shapeId = SlidesTestDeck.TextShapeId;
        Assert.Equal("#123456", Read(source).Slides[0].Background);
        using var fill = Edit(source, new("shapeFill", 0, shapeId, Color: "#AbCdEf"));
        using var outline = Edit(fill, new("shapeOutline", 0, shapeId, Color: "none"));
        using var background = Edit(outline, new("background", 0, Color: "#FEDCBA"));
        var slide = Read(background).Slides[0];
        var drawing = slide.Shapes.Single(shape => shape.Id == shapeId).Drawing!;
        Assert.Equal("#abcdef", drawing.Fill);
        Assert.Null(drawing.Stroke);
        Assert.Equal(2, drawing.StrokeWidth);
        Assert.Equal("dash", drawing.Dash);
        Assert.Equal("#fedcba", slide.Background);
        using (var document = OpenValidated(background))
        {
            var native = SlidesTestDeck.OrderedSlides(document)[0].Slide!;
            Assert.IsType<P.Background>(native.CommonSlideData!.FirstChild);
            var properties = Assert.Single(native.Descendants<P.Shape>()).ShapeProperties!;
            Assert.Equal(["xfrm", "prstGeom", "solidFill", "ln", "effectLst"],
                properties.ChildElements.Select(child => child.LocalName));
            Assert.IsType<A.NoFill>(properties.GetFirstChild<A.Outline>()!.FirstChild);
        }

        using var restored = Edit(background, new("background", 0, Color: "none"));
        Assert.Equal("#123456", Read(restored).Slides[0].Background);
        using var unchanged = Edit(outline, new("background", 0, Color: "none"));
        Assert.Equal(outline.ToArray(), unchanged.ToArray());
        using var reopened = OpenValidated(restored);
        Assert.Null(SlidesTestDeck.OrderedSlides(reopened)[0].Slide!.CommonSlideData!.Background);
    }

    [Fact]
    public void RejectsLockedObjectsImportedPlaceholdersAndLinkedPictures()
    {
        using var template = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var source = WithPackage(template, document =>
        {
            var slide = SlidesTestDeck.OrderedSlides(document)[0];
            var shape = Assert.Single(Tree(slide).Elements<P.Shape>());
            shape.NonVisualShapeProperties!.NonVisualShapeDrawingProperties!
                .Append(new A.ShapeLocks { NoTextEdit = true });
            var placeholder = (P.Shape)shape.CloneNode(true);
            placeholder.NonVisualShapeProperties!.NonVisualDrawingProperties!.Id = 9;
            placeholder.NonVisualShapeProperties.NonVisualShapeDrawingProperties!
                .RemoveAllChildren<A.ShapeLocks>();
            placeholder.NonVisualShapeProperties.ApplicationNonVisualDrawingProperties!.Append(new P.PlaceholderShape());
            Tree(slide).Append(placeholder);

            var link = slide.AddExternalRelationship(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                new Uri("https://example.invalid/image.png"), "rIdExternalImage");
            Assert.Single(Tree(slide).Descendants<A.Blip>()).Link = link.Id;
        });
        var bytes = source.ToArray();
        foreach (var id in new[] { 7, 9 })
        {
            Assert.Throws<InvalidDataException>(() => Edit(source, new("copyObject", 0, id)));
            Assert.Throws<InvalidDataException>(() => Edit(source, new("shapeFill", 0, id, Color: "#abcdef")));
        }
        Assert.Throws<InvalidDataException>(() => Edit(source, new("copyObject", 0, 8)));
        Assert.Equal(bytes, source.ToArray());
    }

    [Fact]
    public void RejectsGroupChildrenConnectorsAndTheirAttachedShapes()
    {
        using var template = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var source = WithPackage(template, document =>
        {
            var tree = Tree(SlidesTestDeck.OrderedSlides(document)[0]);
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
            var picture = Assert.Single(tree.Elements<P.Picture>());
            picture.Remove();
            group.Append(picture);
            tree.Append(group, new P.ConnectionShape("""
                <p:cxnSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvCxnSpPr><p:cNvPr id="10" name="Connector"/>
                    <p:cNvCxnSpPr><a:stCxn id="7" idx="0"/></p:cNvCxnSpPr><p:nvPr/>
                  </p:nvCxnSpPr>
                  <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12700" cy="12700"/></a:xfrm>
                    <a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr>
                </p:cxnSp>
                """));
        });
        foreach (var id in new[] { 7, 8, 9, 10 })
            Assert.Throws<InvalidDataException>(() => Edit(source, new("copyObject", 0, id)));
    }

    [Fact]
    public void RejectsInvalidCopyCoordinatesAndMixedStylingArguments()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        Assert.Throws<InvalidDataException>(() => Edit(source, new("copyObject", 0, 7, X: 10)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("copyObject", 0, 7, X: double.NaN, Y: 10)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("copyObject", 0, 7, Target: 1)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("copyObject", 0, 7, Width: 20)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("shapeOutline", 0, 7, Color: "#xyz123")));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("background", 0, 7, Color: "none")));
    }

    private static BrowserShape TableShape(MemoryStream stream, int index) =>
        Assert.Single(Read(stream).Slides[index].Shapes, shape => shape.Table is not null);

    private static BrowserDeck Read(MemoryStream stream)
    {
        stream.Position = 0;
        return BrowserSlides.Read(stream);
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

    private static PresentationDocument OpenValidated(MemoryStream stream)
    {
        var document = Open(stream);
        Assert.Empty(new OpenXmlValidator().Validate(document));
        return document;
    }

    private static MemoryStream WithPackage(MemoryStream input, Action<PresentationDocument> configure)
    {
        var stream = new MemoryStream();
        stream.Write(input.ToArray());
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, true))
            configure(document);
        return stream;
    }

    private static P.ShapeTree Tree(SlidePart part) => part.Slide!.CommonSlideData!.ShapeTree!;
}
