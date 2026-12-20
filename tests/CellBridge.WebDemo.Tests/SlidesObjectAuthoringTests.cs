using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesObjectAuthoringTests
{
    private const string Jpeg = "/9j/2wBDAAEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQH/wAALCAABAAIBAREA/8QAJgABAAAAAAAAAAAAAAAAAAAAABABAAAAAAAAAAAAAAAAAAAAAP/aAAgBAQAAPwA//9k=";

    [Theory]
    [InlineData("textBox", "rect")]
    [InlineData("rect", "rect")]
    [InlineData("roundRect", "roundRect")]
    [InlineData("ellipse", "ellipse")]
    [InlineData("triangle", "triangle")]
    [InlineData("diamond", "diamond")]
    [InlineData("arrow", "rightArrow")]
    public void InsertsNativeShapeWithTextAndFill(string type, string geometry)
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var saved = BrowserSlides.Author(source, new("insertShape", 0, X: 10, Y: 20, Width: 80, Height: 40,
            Type: type, Text: " First \r\nSecond", Color: "#abcdef"));

        var slide = Assert.Single(BrowserSlides.Read(saved).Slides);
        var shape = slide.Shapes[^1];
        Assert.InRange(shape.Id, 1, SlidesTestDeck.TextShapeId - 1);
        Assert.Equal((10, 20, 80, 40), (shape.X, shape.Y, shape.Width, shape.Height));
        Assert.Equal(geometry, shape.Drawing?.Geometry);
        Assert.Equal("#abcdef", shape.Drawing?.Fill);
        Assert.Equal([" First ", "Second"], shape.Paragraphs.Select(paragraph => paragraph.Text));
        Assert.All(shape.Paragraphs, paragraph => Assert.False(paragraph.ReadOnly));

        using var document = Open(saved);
        var authored = Assert.Single(Tree(document).Elements<P.Shape>(),
            element => element.NonVisualShapeProperties?.NonVisualDrawingProperties?.Id?.Value == (uint)shape.Id);
        Assert.Equal(type == "textBox", authored.NonVisualShapeProperties?.NonVisualShapeDrawingProperties?.TextBox?.Value == true);
        Assert.Empty(new OpenXmlValidator().Validate(document));
    }

    [Fact]
    public void TransformsReordersAndDeletesTopLevelObjects()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var added = BrowserSlides.Author(source, new("insertShape", 0, Type: "rect"));
        var id = Assert.Single(BrowserSlides.Read(added).Slides).Shapes[^1].Id;
        using var moved = Edit(added, new("transform", 0, id, X: -7.5, Width: 111.25));
        var projected = Assert.Single(BrowserSlides.Read(moved).Slides).Shapes[^1];
        Assert.Equal((-7.5, 36, 111.25, 96), (projected.X, projected.Y, projected.Width, projected.Height));

        using var back = Edit(moved, new("sendToBack", 0, id));
        AssertOrder(back, id, 7, 8);
        using var forward = Edit(back, new("bringForward", 0, id));
        AssertOrder(forward, 7, id, 8);
        using var front = Edit(forward, new("bringToFront", 0, id));
        AssertOrder(front, 7, 8, id);
        using var backward = Edit(front, new("sendBackward", 0, id));
        AssertOrder(backward, 7, id, 8);
        using var deleted = Edit(backward, new("deleteObject", 0, id));
        AssertOrder(deleted, 7, 8);

        using var document = Open(deleted);
        SlidesTestDeck.AssertOriginalSlide(Assert.Single(SlidesTestDeck.OrderedSlides(document)), "Original title");
        Assert.Empty(new OpenXmlValidator().Validate(document));
        using var originalZip = new ZipArchive(new MemoryStream(source.ToArray()));
        using var editedZip = new ZipArchive(new MemoryStream(deleted.ToArray()));
        Assert.Equal(originalZip.Entries.Select(entry => entry.FullName), editedZip.Entries.Select(entry => entry.FullName));
        var changed = Assert.Single(originalZip.Entries, entry =>
            !Bytes(entry).SequenceEqual(Bytes(editedZip.GetEntry(entry.FullName)!)));
        Assert.Equal(Assert.Single(SlidesTestDeck.OrderedSlides(document)).Uri.OriginalString.TrimStart('/'), changed.FullName);
    }

    [Fact]
    public void InsertsAndMovesAnEmbeddedPictureWithoutChangingTheExistingImage()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var added = BrowserSlides.Author(source, new("insertImage", 0, Data: SlidesTestDeck.PixelBase64, Width: 96));
        var deck = BrowserSlides.Read(added);
        var picture = Assert.Single(deck.Slides).Shapes[^1];
        Assert.Equal((96, 96), (picture.Width, picture.Height));
        Assert.Equal(1, picture.Drawing?.Image);
        Assert.Equal(Enumerable.Repeat($"data:image/png;base64,{SlidesTestDeck.PixelBase64}", 2), deck.Images);
        using var moved = Edit(added, new("transform", 0, picture.Id, Y: 55, Height: 104));
        var projected = Assert.Single(BrowserSlides.Read(moved).Slides).Shapes[^1];
        Assert.Equal((55, 104), (projected.Y, projected.Height));

        using (var document = Open(moved))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            var images = slide.Slide!.Descendants<A.Blip>().Select(blip => blip.Embed!.Value!).ToArray();
            Assert.Equal(2, images.Distinct().Count());
            foreach (var relationship in images)
            {
                var image = Assert.IsType<ImagePart>(slide.GetPartById(relationship));
                using var data = image.GetStream();
                using var copy = new MemoryStream();
                data.CopyTo(copy);
                Assert.Equal(Convert.FromBase64String(SlidesTestDeck.PixelBase64), copy.ToArray());
            }
            Assert.Empty(new OpenXmlValidator().Validate(document));
        }

        using var deleted = Edit(moved, new("deleteObject", 0, picture.Id));
        using var reopened = Open(deleted);
        SlidesTestDeck.AssertOriginalSlide(Assert.Single(SlidesTestDeck.OrderedSlides(reopened)), "Original title");
    }

    [Fact]
    public void InsertsAnEmbeddedJpegWithItsNativeAspectRatio()
    {
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        using var added = BrowserSlides.Author(source, new("insertImage", 0, Data: Jpeg, Height: 50));
        var deck = BrowserSlides.Read(added);
        var picture = Assert.Single(Assert.Single(deck.Slides).Shapes);
        Assert.Equal((100, 50), (picture.Width, picture.Height));
        Assert.Equal($"data:image/jpeg;base64,{Jpeg}", Assert.Single(deck.Images!));
        using var document = Open(added);
        Assert.Empty(new OpenXmlValidator().Validate(document));
    }

    [Fact]
    public void MovesATableWithoutChangingTheGridOrOtherObjects()
    {
        using var source = WithTree(tree => tree.Append(new P.GraphicFrame("""
            <p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:nvGraphicFramePr><p:cNvPr id="9" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
              <p:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/></p:xfrm>
              <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                <a:tbl><a:tblGrid><a:gridCol w="1270000"/></a:tblGrid>
                  <a:tr h="1270000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc></a:tr>
                </a:tbl>
              </a:graphicData></a:graphic>
            </p:graphicFrame>
            """)));
        using var saved = Edit(source, new("transform", 0, 9, X: 15, Y: 20, Width: 100));
        using var original = Open(source);
        using var edited = Open(saved);
        var before = Assert.Single(Tree(original).Descendants<A.Table>());
        var after = Assert.Single(Tree(edited).Descendants<A.Table>());
        Assert.True(XNode.DeepEquals(XElement.Parse(before.OuterXml), XElement.Parse(after.OuterXml)));
        var transform = Assert.Single(Tree(edited).Elements<P.GraphicFrame>()).Transform!;
        Assert.Equal(190_500L, transform.Offset!.X!.Value);
        Assert.Equal(254_000L, transform.Offset.Y!.Value);
        SlidesTestDeck.AssertOriginalSlide(Assert.Single(SlidesTestDeck.OrderedSlides(edited)), "Original title");

        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(source, new("transform", 0, 9, Width: 110)));
    }

    [Fact]
    public void RejectsLocksAndDeletesThatWouldLeaveConnectorReferences()
    {
        using var source = WithTree(tree =>
        {
            var shape = Assert.Single(tree.Elements<P.Shape>());
            shape.NonVisualShapeProperties!.NonVisualShapeDrawingProperties!.Append(new A.ShapeLocks { NoMove = true });
            var picture = Assert.Single(tree.Elements<P.Picture>());
            picture.NonVisualPictureProperties!.NonVisualPictureDrawingProperties!
                .Append(new A.PictureLocks { NoChangeAspect = true });
            tree.Append(new P.ConnectionShape("""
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

        AssertRejected(source, new("transform", 0, 7, X: 100));
        AssertRejected(source, new("bringToFront", 0, 7));
        AssertRejected(source, new("deleteObject", 0, 7));
        AssertRejected(source, new("transform", 0, 8, Width: 100));
        using var proportional = Edit(source, new("transform", 0, 8, Width: 100, Height: 100));
        var picture = Assert.Single(Assert.Single(BrowserSlides.Read(proportional).Slides).Shapes, shape => shape.Id == 8);
        Assert.Equal((100, 100), (picture.Width, picture.Height));
    }

    [Fact]
    public void RejectsJpegWithAShortScanHeader()
    {
        var image = Convert.FromBase64String(Jpeg);
        ReadOnlySpan<byte> scanMarker = [0xFF, 0xDA];
        var scan = image.AsSpan().IndexOf(scanMarker);
        Assert.True(scan >= 0);
        image[scan + 3] = 7;
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());

        var error = Assert.Throws<InvalidDataException>(() =>
            BrowserSlides.Author(source, new("insertImage", 0, Data: Convert.ToBase64String(image))));
        Assert.Equal("Use a base64-encoded PNG or JPEG up to 2 MiB and 16,777,216 pixels.", error.Message);
    }

    [Theory]
    [InlineData(" \t\r\n")]
    [InlineData("\u00A0\u2003\u2028\u3000")]
    public void RejectsBase64ImageWithWhitespace(string whitespace)
    {
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());

        var error = Assert.Throws<InvalidDataException>(() =>
            BrowserSlides.Author(source, new("insertImage", 0, Data: SlidesTestDeck.PixelBase64 + whitespace)));
        Assert.Equal("Use a base64-encoded PNG or JPEG up to 2 MiB and 16,777,216 pixels.", error.Message);
    }

    [Fact]
    public void RejectsInvalidGeometryTextMediaAndTargets()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        AssertRejected(source, new("insertShape", 0, Type: "star"));
        AssertRejected(source, new("insertShape", 0, Type: "rect", Color: "#xx0000"));
        AssertRejected(source, new("insertShape", 0, Type: "textBox", Text: "\u0001"));
        AssertRejected(source, new("insertImage", 0, Data: "bad base64"));
        AssertRejected(source, new("insertImage", 0, Data: "R0lGODlh"));
        AssertRejected(source, new("insertImage", 0, Data: SlidesTestDeck.PixelBase64[..^12]));
        AssertRejected(source, new("transform", 0, 7, Width: double.NaN));
        AssertRejected(source, new("transform", 0, 7, Height: 0));
        AssertRejected(source, new("deleteObject", 0, 99));
        AssertRejected(source, new("deleteObject", 1, 7));
    }

    private static void AssertRejected(MemoryStream source, BrowserSlideEdit edit)
    {
        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(source, edit));
    }

    private static void AssertOrder(MemoryStream source, params int[] shapeIds) =>
        Assert.Equal(shapeIds, Assert.Single(BrowserSlides.Read(source).Slides).Shapes.Select(shape => shape.Id));

    private static MemoryStream Edit(MemoryStream input, BrowserSlideEdit edit)
    {
        input.Position = 0;
        return BrowserSlides.Author(input, edit);
    }

    private static PresentationDocument Open(MemoryStream stream)
    {
        stream.Position = 0;
        return PresentationDocument.Open(stream, false);
    }

    private static MemoryStream WithTree(Action<P.ShapeTree> change)
    {
        var stream = new MemoryStream();
        stream.Write(SlidesTestDeck.CreateWithContent());
        stream.Position = 0;
        using var document = PresentationDocument.Open(stream, true);
        var tree = Tree(document);
        change(tree);
        Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.Save();
        return stream;
    }

    private static P.ShapeTree Tree(PresentationDocument document) =>
        Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.CommonSlideData!.ShapeTree!;

    private static byte[] Bytes(ZipArchiveEntry entry)
    {
        using var input = entry.Open();
        using var output = new MemoryStream();
        input.CopyTo(output);
        return output.ToArray();
    }
}
