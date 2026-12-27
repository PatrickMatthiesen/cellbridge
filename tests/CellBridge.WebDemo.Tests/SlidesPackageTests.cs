using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesPackageTests
{
    private const string PresentationRelationships = "ppt/_rels/presentation.xml.rels";
    private const string Manifest = "[Content_Types].xml";

    [Fact]
    public void EditsOneParagraphAndPreservesFieldsAndPictureRelationships()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        var deck = BrowserSlides.Read(source);
        var slide = Assert.Single(deck.Slides);
        Assert.True(slide.HasUnsupportedContent);
        var shape = Assert.Single(slide.Shapes, shape => shape.Id == SlidesTestDeck.TextShapeId);
        var picture = Assert.Single(slide.Shapes, shape => shape.Id == 8);
        Assert.Empty(picture.Paragraphs);
        Assert.Equal(0, picture.Drawing?.Image);
        Assert.Equal(Convert.FromBase64String(SlidesTestDeck.PixelBase64), Assert.Single(deck.Pictures!).Bytes);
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
        var savedSlide = Assert.Single(BrowserSlides.Read(edited).Slides);
        Assert.Equal("Updated title", Assert.Single(savedSlide.Shapes, item => item.Id == shape.Id).Paragraphs[0].Text);
        edited.Position = 0;
        using var document = PresentationDocument.Open(edited, isEditable: false);
        AssertValid(document);
        var editedSlide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
        SlidesTestDeck.AssertOriginalSlide(editedSlide, "Updated title");
    }

    [Theory]
    [InlineData(false, true)]
    [InlineData(true, true)]
    [InlineData(true, false)]
    public void ReadsEscapedPresentationPropertiesAndRespectsTheirProtection(bool strict, bool locked)
    {
        const string transitional = "http://schemas.openxmlformats.org/";
        const string strictPrefix = "http://purl.oclc.org/ooxml/";
        using var source = new MemoryStream();
        source.Write(SlidesTestDeck.CreateWithContent());
        using (var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true))
        {
            if (strict)
            {
                var xmlParts = zip.Entries.Where(entry => entry.FullName.EndsWith(".xml", StringComparison.Ordinal) ||
                    entry.FullName.EndsWith(".rels", StringComparison.Ordinal)).Select(entry => entry.FullName).ToArray();
                foreach (var path in xmlParts)
                {
                    string xml;
                    using (var reader = new StreamReader(zip.GetEntry(path)!.Open()))
                        xml = reader.ReadToEnd();
                    var converted = xml.Replace(transitional + "presentationml/2006/", strictPrefix + "presentationml/")
                        .Replace(transitional + "drawingml/2006/", strictPrefix + "drawingml/")
                        .Replace(transitional + "officeDocument/2006/relationships", strictPrefix + "officeDocument/relationships");
                    if (converted != xml)
                        WritePart(zip, path, converted);
                }
            }

            var relations = ReadPart(zip, PresentationRelationships);
            relations.Root!.Elements().Single(element => ((string)element.Attribute("Type")!).EndsWith("/presProps", StringComparison.Ordinal))
                .SetAttributeValue("Target", "../settings/show%20properties.xml");
            WritePart(zip, PresentationRelationships, relations.ToString());
            var manifest = ReadPart(zip, Manifest);
            manifest.Root!.Elements().Single(element => (string?)element.Attribute("PartName") == "/ppt/presProps.xml")
                .SetAttributeValue("PartName", "/settings/show%20properties.xml");
            WritePart(zip, Manifest, manifest.ToString());
            zip.GetEntry("ppt/presProps.xml")!.Delete();
            var ns = strict ? strictPrefix + "presentationml/main" : transitional + "presentationml/2006/main";
            var restriction = locked ? "<p:modifyVerifier/>" : "";
            WritePart(zip, "settings/show%20properties.xml", $"""
                <p:presentationPr xmlns:p="{ns}">{restriction}</p:presentationPr>
                """);
        }

        source.Position = 0;
        var deck = BrowserSlides.Read(source);
        Assert.Equal(locked, deck.ReadOnly);
        var slide = Assert.Single(deck.Slides);
        var title = Assert.Single(slide.Shapes, shape => shape.Id == SlidesTestDeck.TextShapeId);
        Assert.Equal("Original title", title.Paragraphs[0].Text);
        source.Position = 0;
        BrowserSlideChange change = new(0, title.Id, 0, "Updated title");
        if (locked)
            Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(source, [change]));
        else
        {
            using var saved = BrowserSlides.Apply(source, [change]);
            var reopened = Assert.Single(BrowserSlides.Read(saved).Slides);
            Assert.Equal("Updated title", Assert.Single(reopened.Shapes, shape => shape.Id == title.Id).Paragraphs[0].Text);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RejectsWrongSlideRelationshipIdOrContentType(bool wrongId)
    {
        using var source = new MemoryStream();
        source.Write(SlidesTestDeck.CreateWithContent());
        using (var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true))
        {
            var path = wrongId ? PresentationRelationships : Manifest;
            var xml = ReadPart(zip, path);
            if (wrongId)
                xml.Root!.Elements().Single(element => ((string)element.Attribute("Type")!).EndsWith("/slide", StringComparison.Ordinal))
                    .SetAttributeValue("Id", "missingFromSlideList");
            else
                xml.Root!.Elements().Single(element => (string?)element.Attribute("PartName") == "/ppt/slides/slide1.xml")
                    .SetAttributeValue("ContentType", "application/xml");
            WritePart(zip, path, xml.ToString());
        }

        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Read(source));
    }

    private static XDocument ReadPart(ZipArchive zip, string path)
    {
        using var stream = zip.GetEntry(path)!.Open();
        return XDocument.Load(stream);
    }

    private static void WritePart(ZipArchive zip, string path, string xml)
    {
        zip.GetEntry(path)?.Delete();
        using var writer = new StreamWriter(zip.CreateEntry(path).Open());
        writer.Write(xml);
    }

    [Fact]
    public void DirectSaveEnforcesTheAggregateTextLimitAfterEditing()
    {
        using var source = new MemoryStream();
        source.Write(SlidesTestDeck.CreateWithContent());
        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var body = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.Descendants<P.TextBody>().Single();
            var text = new string('a', 32_767);
            for (var index = 0; index < 64; index++)
                body.Append(new A.Paragraph(new A.Run(new A.Text(text))));
        }

        source.Position = 0;
        using var atLimit = BrowserSlides.Apply(source, [new(0, SlidesTestDeck.TextShapeId, 0, new string('b', 63))]);
        Assert.Single(BrowserSlides.Read(atLimit).Slides);

        source.Position = 0;
        var error = Assert.Throws<InvalidDataException>(() =>
            BrowserSlides.Apply(source, [new(0, SlidesTestDeck.TextShapeId, 0, new string('b', 64))]));
        Assert.Equal("The presentation exceeds the browser's text limit.", error.Message);
    }

    [Theory]
    [InlineData("shapes", "The presentation exceeds the browser's shape limit.")]
    [InlineData("paragraphs", "The presentation exceeds the browser's text limit.")]
    [InlineData("paragraph length", "The presentation exceeds the browser's paragraph size limit.")]
    public void DirectSaveChecksLimitsOutsideTheEditedParagraph(string limit, string message)
    {
        using var source = new MemoryStream();
        source.Write(SlidesTestDeck.CreateWithContent());
        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var tree = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.CommonSlideData!.ShapeTree!;
            var body = tree.Descendants<P.TextBody>().Single();
            switch (limit)
            {
                case "shapes":
                    for (var index = 0; index < 19_999; index++)
                        tree.Append(new P.GraphicFrame());
                    break;
                case "paragraphs":
                    for (var index = 0; index < 19_999; index++)
                        body.Append(new A.Paragraph());
                    break;
                case "paragraph length":
                    body.Append(new A.Paragraph(new A.Run(new A.Text(new string('a', 32_768)))));
                    break;
            }
        }

        source.Position = 0;
        var error = Assert.Throws<InvalidDataException>(() =>
            BrowserSlides.Apply(source, [new(0, SlidesTestDeck.TextShapeId, 0, "Updated title")]));
        Assert.Equal(message, error.Message);
    }

    [Fact]
    public void DirectSaveRejectsAnInvalidThemePart()
    {
        using var source = new MemoryStream();
        source.Write(SlidesTestDeck.CreateWithContent());
        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            var theme = slide.SlideLayoutPart!.SlideMasterPart!.ThemePart!;
            using var invalid = new MemoryStream("<unexpected/>"u8.ToArray());
            theme.FeedData(invalid);
        }

        source.Position = 0;
        var error = Assert.Throws<InvalidDataException>(() =>
            BrowserSlides.Apply(source, [new(0, SlidesTestDeck.TextShapeId, 0, "Updated title")]));
        Assert.Equal("The presentation part has an unexpected XML root.", error.Message);
    }

    [Fact]
    public void ProjectsSolidBackgroundAndDecorativeShapesInPackageOrder()
    {
        using var sample = new MemoryStream();
        sample.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
        sample.Position = 0;
        using (var document = PresentationDocument.Open(sample, isEditable: true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!;
            var common = slide.CommonSlideData!;
            common.Background = new P.Background(new P.BackgroundProperties(
                new A.SolidFill(new A.RgbColorModelHex { Val = "142955" })));
            common.ShapeTree!.Append(new P.Shape("""
                <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvSpPr><p:cNvPr id="2" name="Marker"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                  <p:spPr>
                    <a:xfrm><a:off x="12700" y="25400"/><a:ext cx="38100" cy="50800"/></a:xfrm>
                    <a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>
                    <a:solidFill><a:srgbClr val="AABBCC"><a:alpha val="50000"/></a:srgbClr></a:solidFill>
                    <a:ln><a:noFill/></a:ln>
                  </p:spPr>
                  <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody>
                </p:sp>
                """), new P.ConnectionShape("""
                <p:cxnSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvCxnSpPr><p:cNvPr id="3" name="Rule"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>
                  <p:spPr>
                    <a:xfrm><a:off x="12700" y="25400"/><a:ext cx="38100" cy="0"/></a:xfrm>
                    <a:prstGeom prst="line"><a:avLst/></a:prstGeom>
                    <a:ln w="25400">
                      <a:solidFill><a:srgbClr val="112233"/></a:solidFill>
                      <a:custDash><a:ds d="300000" sp="200000"/></a:custDash>
                    </a:ln>
                  </p:spPr>
                </p:cxnSp>
                """));
            slide.Save();
        }

        sample.Position = 0;
        var projected = Assert.Single(BrowserSlides.Read(sample).Slides);
        Assert.False(projected.HasUnsupportedContent);
        Assert.Equal("#142955", projected.Background);
        Assert.Collection(projected.Shapes,
            marker =>
            {
                Assert.Equal(2, marker.Id);
                Assert.Equal((1, 2, 3, 4), (marker.X, marker.Y, marker.Width, marker.Height));
                Assert.Equal("ellipse", marker.Drawing?.Geometry);
                Assert.Equal("#aabbcc80", marker.Drawing?.Fill);
                Assert.Empty(marker.Paragraphs);
            },
            rule =>
            {
                Assert.Equal(3, rule.Id);
                Assert.Equal(0, rule.Height);
                Assert.Equal("line", rule.Drawing?.Geometry);
                Assert.Equal("#112233", rule.Drawing?.Stroke);
                Assert.Equal(2, rule.Drawing?.StrokeWidth);
                Assert.Equal(new double[] { 3, 2 }, rule.Drawing?.CustomDash);
                Assert.Empty(rule.Paragraphs);
            });
        sample.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(sample, [new(0, 2, 0, "Injected text")]));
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
    internal const string PixelBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGMwTpsJAAICATNWh+JUAAAAAElFTkSuQmCC";
    private static readonly byte[] Pixel = Convert.FromBase64String(PixelBase64);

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
