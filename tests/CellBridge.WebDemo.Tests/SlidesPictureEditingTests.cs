using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesPictureEditingTests
{
    private const int PictureId = 8;
    private const string Jpeg = "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAgGBgcGBQgHBwcJCQgKDBQNDAsLDBkSEw8UHRofHh0aHBwgJC4nICIsIxwcKDcpLDAxNDQ0Hyc5PTgyPC4zNDL/wAALCAABAAIBAREA/8QAFAABAAAAAAAAAAAAAAAAAAAAAf/EABQQAQAAAAAAAAAAAAAAAAAAAAD/2gAIAQEAAD8AH//Z";
    private static readonly BrowserSlideCrop Crop = new(0.125, -0.02, 0.21, 0.03);
    private static readonly XNamespace Presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";

    [Fact]
    public void EditsNativePictureAndRemovesItsUnsharedOldPart()
    {
        using var source = new MemoryStream();
        source.Write(SlidesTestDeck.CreateWithContent());
        ChangeXml(source, "ppt/slides/slide1.xml", root =>
            Assert.Single(root.Descendants(Presentation + "cNvPicPr"))
                .Add(new XElement(Drawing + "picLocks", new XAttribute("noChangeAspect", "1"))));
        var original = Picture(Read(source), 0);
        Assert.True(original.Drawing!.CanEditPicture);
        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>(
            """{"kind":"pictureCrop","slide":0,"shape":8,"crop":{"left":0.125,"top":-0.02,"right":0.21,"bottom":0.03}}""",
            JsonSerializerOptions.Web)!;
        using var cropped = Edit(source, edit);
        Assert.Equal(Crop, Picture(Read(cropped), 0).Drawing!.Crop);

        const string alt = "Studio sign <north> & entrance";
        using var described = Edit(cropped, new("pictureAlt", 0, PictureId, Text: alt));
        using var replaced = Edit(described, new("replaceImage", 0, PictureId, Data: Jpeg));
        var deck = Read(replaced);
        var edited = Picture(deck, 0);
        Assert.Equal((original.Id, original.X, original.Y, original.Width, original.Height),
            (edited.Id, edited.X, edited.Y, edited.Width, edited.Height));
        Assert.True(edited.Drawing!.CanEditPicture);
        Assert.Equal(Crop, edited.Drawing.Crop);
        Assert.Equal(alt, edited.Drawing.AltText);
        Assert.Equal(Convert.FromBase64String(Jpeg), Assert.Single(deck.Pictures!).Bytes);

        using (var document = OpenValidated(replaced))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            var native = Assert.Single(slide.Slide!.Descendants<P.Picture>());
            Assert.Equal(alt, native.NonVisualPictureProperties!.NonVisualDrawingProperties!.Description!.Value);
            Assert.Equal("Preserved image", native.NonVisualPictureProperties.NonVisualDrawingProperties.Name!.Value);
            Assert.Equal("1", Assert.Single(native.Descendants<A.PictureLocks>()).GetAttribute("noChangeAspect", "").Value);
            Assert.Equal(["blip", "srcRect", "stretch"], native.BlipFill!.ChildElements.Select(child => child.LocalName));
            var crop = native.BlipFill.GetFirstChild<A.SourceRectangle>()!;
            Assert.Equal(["12500", "-2000", "21000", "3000"],
                new[] { "l", "t", "r", "b" }.Select(side => crop.GetAttribute(side, "").Value));
            var image = Assert.Single(slide.ImageParts);
            Assert.Same(image, NativeImage(slide, PictureId));
        }

        replaced.Position = 0;
        using (var zip = new ZipArchive(replaced, ZipArchiveMode.Read, leaveOpen: true))
        {
            Assert.DoesNotContain(zip.Entries, entry => entry.FullName.EndsWith(".png", StringComparison.OrdinalIgnoreCase));
            Assert.Single(zip.Entries, entry => entry.FullName.EndsWith(".jpeg", StringComparison.OrdinalIgnoreCase));
        }

        using var reset = Edit(replaced, new("pictureCrop", 0, PictureId, Crop: new(0, 0, 0, 0)));
        using var cleared = Edit(reset, new("pictureAlt", 0, PictureId, Text: ""));
        using var reopened = OpenValidated(cleared);
        var clearedNative = Assert.Single(Assert.Single(SlidesTestDeck.OrderedSlides(reopened)).Slide!.Descendants<P.Picture>());
        Assert.Null(clearedNative.BlipFill!.GetFirstChild<A.SourceRectangle>());
        Assert.Null(clearedNative.NonVisualPictureProperties!.NonVisualDrawingProperties!.Description);
    }

    [Fact]
    public void EditingAPicturePreservesItsWebLink()
    {
        const string url = "https://example.org/studio";
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var linked = Edit(source, new("setHyperlink", 0, PictureId, Text: url));
        Assert.True(Picture(Read(linked), 0).Drawing!.CanEditPicture);
        using var cropped = Edit(linked, new("pictureCrop", 0, PictureId, Crop: Crop));
        using var described = Edit(cropped, new("pictureAlt", 0, PictureId, Text: "Studio"));
        using var replaced = Edit(described, new("replaceImage", 0, PictureId, Data: Jpeg));
        var saved = Picture(Read(replaced), 0);
        Assert.Equal(url, saved.Link);
        Assert.Equal(Crop, saved.Drawing!.Crop);
        Assert.Equal("Studio", saved.Drawing.AltText);
        using var validated = OpenValidated(replaced);
    }

    [Fact]
    public void ANewImageMustFitAlongsideTheOtherPicturesInThePreview()
    {
        using var source = new MemoryStream();
        source.Write(SlidesTestDeck.CreateWithContent());
        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            var companion = (P.Picture)Assert.Single(slide.Slide!.Descendants<P.Picture>()).CloneNode(true);
            companion.NonVisualPictureProperties!.NonVisualDrawingProperties!.Id = 9;
            var image = slide.AddImagePart(ImagePartType.Bmp);
            // Only part lengths are used for budgeting. Leave room for exactly the original PNG.
            using var content = new MemoryStream(new byte[8 * 1024 * 1024 - Convert.FromBase64String(SlidesTestDeck.PixelBase64).Length]);
            image.FeedData(content);
            companion.BlipFill!.Blip!.Embed = slide.GetIdOfPart(image);
            slide.Slide.CommonSlideData!.ShapeTree!.Append(companion);
        }

        using var sameSize = Edit(source, new("replaceImage", 0, PictureId, Data: SlidesTestDeck.PixelBase64));
        Assert.Equal(2, Read(sameSize).Pictures!.Length);
        foreach (var command in new BrowserSlideEdit[] {
            new("replaceImage", 0, PictureId, Data: Jpeg), new("insertImage", 0, Data: SlidesTestDeck.PixelBase64) })
            Assert.Contains("8 MiB", Assert.Throws<InvalidDataException>(() => Edit(source, command)).Message);
    }

    [Fact]
    public void PreservesOtherPicturesWithTheSameRelationshipOrImagePart()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var twoSlides = Edit(source, new("slideInsert", 0));
        using var across = Edit(twoSlides, new("copyObject", 0, PictureId, Target: 1));
        using var shared = Edit(across, new("copyObject", 0, PictureId));
        var deck = Read(shared);
        var sharedId = deck.Slides[0].Shapes.Last().Id;
        var otherSlideId = deck.Slides[1].Shapes.Last().Id;
        using var first = Edit(shared, new("replaceImage", 0, PictureId, Data: Jpeg));

        using (var saved = OpenValidated(first))
        {
            var slides = SlidesTestDeck.OrderedSlides(saved);
            AssertImage(NativeImage(slides[0], PictureId), "image/jpeg", Jpeg);
            var stillShared = NativeImage(slides[0], sharedId);
            AssertImage(stillShared, "image/png", SlidesTestDeck.PixelBase64);
            Assert.Equal(stillShared.Uri, NativeImage(slides[1], otherSlideId).Uri);
        }

        using var second = Edit(first, new("replaceImage", 0, sharedId, Data: Jpeg));
        using (var saved = OpenValidated(second))
        {
            var slides = SlidesTestDeck.OrderedSlides(saved);
            AssertImage(NativeImage(slides[0], sharedId), "image/jpeg", Jpeg);
            AssertImage(NativeImage(slides[1], otherSlideId), "image/png", SlidesTestDeck.PixelBase64);
            Assert.Equal(2, slides[0].ImageParts.Count());
        }

        using var third = Edit(second, new("replaceImage", 1, otherSlideId, Data: Jpeg));
        using var final = OpenValidated(third);
        Assert.All(SlidesTestDeck.OrderedSlides(final).SelectMany(slide => slide.ImageParts),
            image => AssertImage(image, "image/jpeg", Jpeg));
        third.Position = 0;
        using var zip = new ZipArchive(third, ZipArchiveMode.Read, leaveOpen: true);
        Assert.DoesNotContain(zip.Entries, entry => entry.FullName.EndsWith(".png", StringComparison.OrdinalIgnoreCase));
    }

    [Theory]
    [InlineData("hidden")]
    [InlineData("duplicate")]
    [InlineData("grouped")]
    [InlineData("locked")]
    [InlineData("linked")]
    [InlineData("unknown")]
    [InlineData("ambiguous-crop")]
    [InlineData("protected")]
    public void RefusesAllEditsForAnIneligiblePicture(string reason)
    {
        using var source = new MemoryStream();
        source.Write(SlidesTestDeck.CreateWithContent());
        source.Position = 0;
        if (reason == "protected")
        {
            ChangeXml(source, "ppt/presentation.xml",
                root => root.Add(new XElement(Presentation + "modifyVerifier")));
        }
        else
        {
            ChangeXml(source, "ppt/slides/slide1.xml", root =>
            {
                var picture = Assert.Single(root.Descendants(Presentation + "pic"));
                var nonVisual = picture.Element(Presentation + "nvPicPr")!;
                var blip = Assert.Single(picture.Descendants(Drawing + "blip"));
                switch (reason)
                {
                    case "hidden":
                        nonVisual.Element(Presentation + "cNvPr")!.SetAttributeValue("hidden", "1");
                        break;
                    case "duplicate":
                        picture.AddAfterSelf(new XElement(picture));
                        break;
                    case "grouped":
                        var group = XElement.Parse("""
                            <p:grpSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                                     xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                              <p:nvGrpSpPr><p:cNvPr id="9" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                              <p:grpSpPr><a:xfrm>
                                <a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/>
                                <a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="1270000"/>
                              </a:xfrm></p:grpSpPr>
                            </p:grpSp>
                            """);
                        picture.AddAfterSelf(group);
                        picture.Remove();
                        group.Add(picture);
                        break;
                    case "locked":
                        nonVisual.Element(Presentation + "cNvPicPr")!
                            .Add(new XElement(Drawing + "picLocks", new XAttribute("noCrop", "1")));
                        break;
                    case "linked":
                        XNamespace relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                        blip.SetAttributeValue(relationships + "link", "rIdExternalImage");
                        break;
                    case "unknown":
                        blip.Add(new XElement(Drawing + "extLst", new XElement(Drawing + "ext",
                            new XAttribute("uri", "{00000000-0000-0000-0000-000000000001}"),
                            new XElement(XName.Get("unknown", "urn:fixture")))));
                        break;
                    case "ambiguous-crop":
                        blip.AddAfterSelf(new XElement(Drawing + "srcRect"), new XElement(Drawing + "srcRect"));
                        break;
                }
            });
        }
        if (reason == "linked")
        {
            ChangeXml(source, "ppt/slides/_rels/slide1.xml.rels", root => root.Add(new XElement(
                root.Name.Namespace + "Relationship", new XAttribute("Id", "rIdExternalImage"),
                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"),
                new XAttribute("Target", "https://example.invalid/image.png"), new XAttribute("TargetMode", "External"))));
        }

        var projected = JsonSerializer.SerializeToElement(Read(source), JsonSerializerOptions.Web);
        Assert.DoesNotContain("canEditPicture", projected.GetRawText(), StringComparison.Ordinal);
        var original = source.ToArray();
        Assert.Throws<InvalidDataException>(() => Edit(source, new("pictureCrop", 0, PictureId, Crop: Crop)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("pictureAlt", 0, PictureId, Text: "Alt")));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("replaceImage", 0, PictureId, Data: Jpeg)));
        Assert.Equal(original, source.ToArray());
    }

    [Theory]
    [InlineData("""{"left":0,"top":0,"right":0}""")]
    [InlineData("""{"left":"0","top":0,"right":0,"bottom":0}""")]
    [InlineData("""{"left":0,"top":0,"right":0,"bottom":0,"unexpected":false}""")]
    public void RequiresAllFourNumericCropSides(string crop)
    {
        var json = $$"""
            {"kind":"pictureCrop","slide":0,"shape":8,"crop":{{crop}} }
            """;
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserSlideEdit>(json, JsonSerializerOptions.Web));
    }

    [Fact]
    public void RefusesMissingMixedUnboundedOrMalformedPictureValues()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        var original = source.ToArray();
        BrowserSlideEdit[] edits =
        [
            new("pictureCrop", 0, PictureId),
            new("pictureCrop", 0, PictureId, Crop: new(0.999996, 0, 0, 0)),
            new("pictureCrop", 0, PictureId, Crop: new(1, 0, -0.5, 0)),
            new("pictureCrop", 0, PictureId, Crop: new(0, double.NaN, 0, 0)),
            new("pictureCrop", 0, PictureId, Crop: new(0, 0, -1.01, 0)),
            new("pictureCrop", 0, PictureId, Crop: Crop, Text: "Mixed"),
            new("pictureAlt", 0, PictureId),
            new("pictureAlt", 0, PictureId, Text: new string('a', 1_001)),
            new("pictureAlt", 0, PictureId, Text: "\u0001"),
            new("pictureAlt", 0, PictureId, Text: "", X: 0),
            new("pictureAlt", 0, PictureId, Text: "Alt") { ExtraProperties = new() { ["extra"] = default } },
            new("replaceImage", 0, PictureId),
            new("replaceImage", 0, PictureId, Data: SlidesTestDeck.PixelBase64[..^12]),
            new("replaceImage", 0, PictureId, Data: Jpeg, Text: ""),
        ];
        foreach (var edit in edits)
            Assert.Throws<InvalidDataException>(() => Edit(source, edit));
        Assert.Equal(original, source.ToArray());
    }

    private static BrowserShape Picture(BrowserDeck deck, int slide, int id = PictureId) =>
        Assert.Single(deck.Slides[slide].Shapes, shape => shape.Id == id && shape.Drawing?.Image is not null);

    private static ImagePart NativeImage(SlidePart slide, int id)
    {
        var picture = Assert.Single(slide.Slide!.Descendants<P.Picture>(), picture =>
            picture.NonVisualPictureProperties!.NonVisualDrawingProperties!.Id!.Value == (uint)id);
        var embed = Assert.Single(picture.Descendants<A.Blip>()).Embed!.Value!;
        return Assert.IsType<ImagePart>(slide.GetPartById(embed));
    }

    private static void AssertImage(ImagePart image, string type, string data)
    {
        Assert.Equal(type, image.ContentType);
        using var stream = image.GetStream(FileMode.Open, FileAccess.Read);
        using var bytes = new MemoryStream();
        stream.CopyTo(bytes);
        Assert.Equal(Convert.FromBase64String(data), bytes.ToArray());
    }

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

    private static PresentationDocument OpenValidated(MemoryStream stream)
    {
        var document = PresentationDocument.Open(new MemoryStream(stream.ToArray()), isEditable: false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
        return document;
    }

    private static void ChangeXml(MemoryStream stream, string name, Action<XElement> change)
    {
        stream.Position = 0;
        using var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true);
        var entry = zip.GetEntry(name)!;
        XDocument document;
        using (var input = entry.Open())
            document = XDocument.Load(input);
        change(document.Root!);
        entry.Delete();
        using var output = zip.CreateEntry(name).Open();
        document.Save(output);
    }
}
