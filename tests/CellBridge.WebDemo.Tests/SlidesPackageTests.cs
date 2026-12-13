using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesPackageTests
{
    [Fact]
    public void EditsOneParagraphAndPreservesFieldsAndPictureRelationships()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        var deck = BrowserSlides.Read(source);
        var slide = Assert.Single(deck.Slides);
        Assert.True(slide.HasUnsupportedContent);
        var shape = Assert.Single(slide.Shapes, shape => shape.Id == SlidesTestDeck.TextShapeId);
        Assert.Collection(shape.Paragraphs,
            paragraph =>
            {
                Assert.Equal("Original title", paragraph.Text);
                Assert.False(paragraph.ReadOnly);
            },
            paragraph =>
            {
                Assert.Equal("1", paragraph.Text);
                Assert.True(paragraph.ReadOnly);
            });

        source.Position = 0;
        using var edited = BrowserSlides.Apply(source, [new(0, shape.Id, 0, "Updated title")]);
        using var document = PresentationDocument.Open(edited, isEditable: false);
        AssertValid(document);
        var editedSlide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
        SlidesTestDeck.AssertOriginalSlide(editedSlide, "Updated title");
    }

    [Fact]
    public void SavesEmptySlidePlaceholdersAsRealShapesAndAppendsInPresentationOrder()
    {
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        var blank = Assert.Single(BrowserSlides.Read(source).Slides);
        Assert.Equal(new[] { -1, -2 }, blank.Shapes.Select(shape => shape.Id));
        Assert.Equal(new int?[] { -1, -2 }, blank.Shapes.Select(shape => shape.Role));
        Assert.All(blank.Shapes, shape => Assert.Empty(Assert.Single(shape.Paragraphs).Text));

        source.Position = 0;
        using var edited = BrowserSlides.Apply(source,
        [
            new(0, -1, 0, "Opening"),
            new(0, -2, 0, "Scope"),
            new(1, 0, 0, ""),
            new(1, -1, 0, "Closing"),
            new(1, -2, 0, "Next steps"),
        ]);
        var saved = BrowserSlides.Read(edited);
        Assert.Equal(2, saved.Slides.Length);
        Assert.Equal(blank.SlideId, saved.Slides[0].SlideId);
        Assert.All(saved.Slides, slide =>
        {
            Assert.Equal(new int?[] { -1, -2 }, slide.Shapes.Select(shape => shape.Role));
            Assert.All(slide.Shapes, shape => Assert.True(shape.Id > 0));
        });

        edited.Position = 0;
        using var document = PresentationDocument.Open(edited, isEditable: false);
        AssertValid(document);
        var slideIds = Assert.IsType<P.SlideIdList>(document.PresentationPart?.Presentation?.SlideIdList);
        Assert.Equal(slideIds.Elements<P.SlideId>().Select(slide => slide.Id!.Value),
            saved.Slides.Select(slide => slide.SlideId));
        Assert.Collection(SlidesTestDeck.OrderedSlides(document),
            slide => Assert.Equal(new[] { "Opening", "Scope" }, SlidesTestDeck.TextOf(slide)),
            slide => Assert.Equal(new[] { "Closing", "Next steps" }, SlidesTestDeck.TextOf(slide)));
    }

    [Theory]
    [InlineData("Unrelated text box", true)]
    [InlineData("CellBridge Title", false)]
    public void ProjectsPlaceholderRoleOnlyForNamedTextBoxes(string name, bool textBox)
    {
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        using var edited = BrowserSlides.Apply(source, [new(0, -1, 0, "Opening")]);
        using var withOverlap = new MemoryStream();
        edited.CopyTo(withOverlap);
        withOverlap.Position = 0;
        const uint otherId = 42;
        using (var document = PresentationDocument.Open(withOverlap, isEditable: true))
        {
            var slide = Assert.IsType<P.Slide>(Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide);
            var tree = Assert.IsType<P.ShapeTree>(slide.CommonSlideData?.ShapeTree);
            var other = (P.Shape)Assert.Single(tree.Elements<P.Shape>()).CloneNode(deep: true);
            var properties = other.NonVisualShapeProperties!;
            properties.NonVisualDrawingProperties!.Id = otherId;
            properties.NonVisualDrawingProperties.Name = name;
            properties.NonVisualShapeDrawingProperties!.TextBox = textBox;
            tree.Append(other);
            slide.Save();
        }

        withOverlap.Position = 0;
        var shapes = Assert.Single(BrowserSlides.Read(withOverlap).Slides).Shapes;
        var title = Assert.Single(shapes, shape => shape.Role == -1);
        var overlap = Assert.Single(shapes, shape => shape.Id == otherId);
        Assert.True(title.Id > 0);
        Assert.Equal((title.X, title.Y, title.Width, title.Height), (overlap.X, overlap.Y, overlap.Width, overlap.Height));
        Assert.Null(overlap.Role);
    }

    private static void AssertValid(PresentationDocument document)
    {
        var errors = new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document).ToArray();
        Assert.True(errors.Length == 0, string.Join("\n", errors.Select(error => error.Description)));
    }
}

internal static class SlidesTestDeck
{
    internal const int TextShapeId = 7;
    private const string FieldId = "{413CD42E-A233-4328-AD0E-B35B6480FDAB}";
    private static readonly byte[] Pixel = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGMwTpsJAAICATNWh+JUAAAAAElFTkSuQmCC");

    internal static byte[] CreateWithContent()
    {
        using var stream = new MemoryStream();
        stream.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, isEditable: true))
        {
            var slidePart = Assert.Single(OrderedSlides(document));
            var slide = Assert.IsType<P.Slide>(slidePart.Slide);
            var tree = Assert.IsType<P.ShapeTree>(slide.CommonSlideData?.ShapeTree);
            tree.Append(new P.Shape($"""
                <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvSpPr><p:cNvPr id="{TextShapeId}" name="Title"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                  <p:spPr>
                    <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                  </p:spPr>
                  <p:txBody>
                    <a:bodyPr/><a:lstStyle/>
                    <a:p><a:r><a:rPr b="1"/><a:t>Original title</a:t></a:r></a:p>
                    <a:p><a:fld id="{FieldId}" type="slidenum"><a:t>1</a:t></a:fld></a:p>
                  </p:txBody>
                </p:sp>
                """));
            const string imageRelationship = "rIdTestImage";
            var image = slidePart.AddImagePart(ImagePartType.Png, imageRelationship);
            using var png = new MemoryStream(Pixel, writable: false);
            image.FeedData(png);
            tree.Append(new P.Picture($"""
                <p:pic xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:nvPicPr><p:cNvPr id="8" name="Preserved image"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
                  <p:blipFill><a:blip r:embed="{imageRelationship}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
                  <p:spPr>
                    <a:xfrm><a:off x="914400" y="2743200"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                  </p:spPr>
                </p:pic>
                """));
            slide.Save();
        }
        return stream.ToArray();
    }

    internal static SlidePart[] OrderedSlides(PresentationDocument document)
    {
        var presentation = Assert.IsType<PresentationPart>(document.PresentationPart);
        var list = Assert.IsType<P.SlideIdList>(presentation.Presentation?.SlideIdList);
        return list.Elements<P.SlideId>()
            .Select(id => Assert.IsType<SlidePart>(presentation.GetPartById(id.RelationshipId!.Value!)))
            .ToArray();
    }

    internal static IEnumerable<string> TextOf(SlidePart slide) =>
        Assert.IsType<P.Slide>(slide.Slide).Descendants<A.Text>().Select(text => text.Text);

    internal static void AssertOriginalSlide(SlidePart slidePart, string expectedTitle)
    {
        var slide = Assert.IsType<P.Slide>(slidePart.Slide);
        var shape = Assert.Single(slide.Descendants<P.Shape>());
        Assert.Equal((uint)TextShapeId, shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Id?.Value);
        var run = Assert.Single(shape.Descendants<A.Run>());
        Assert.Equal(expectedTitle, run.Text?.Text);
        Assert.True(run.RunProperties?.Bold?.Value);
        var field = Assert.Single(shape.Descendants<A.Field>());
        Assert.Equal(FieldId, field.Id?.Value);
        Assert.Equal("slidenum", field.Type?.Value);
        Assert.Equal("1", field.Text?.Text);

        var picture = Assert.Single(slide.Descendants<P.Picture>());
        Assert.Equal("Preserved image", picture.NonVisualPictureProperties?.NonVisualDrawingProperties?.Name?.Value);
        var blip = Assert.Single(picture.Descendants<A.Blip>());
        var image = Assert.IsType<ImagePart>(slidePart.GetPartById(blip.Embed!.Value!));
        using var png = image.GetStream();
        using var contents = new MemoryStream();
        png.CopyTo(contents);
        Assert.Equal(Pixel, contents.ToArray());
    }
}
