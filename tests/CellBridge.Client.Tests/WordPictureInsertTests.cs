using System.Buffers.Binary;
using System.IO.Packaging;
using System.Text;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DrawingProperties = DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties;
using PictureProperties = DocumentFormat.OpenXml.Drawing.Pictures.NonVisualDrawingProperties;

namespace CellBridge.Client.Tests;

public sealed class WordPictureInsertTests
{
    private const string Png = "iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAAAAADRSSBWAAAAC0lEQVR42mOsZwAAAQQAgZPs07IAAAAASUVORK5CYII=";
    private const string Jpeg = "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAgGBgcGBQgHBwcJCQgKDBQNDAsLDBkSEw8UHRofHh0aHBwgJC4nICIsIxwcKDcpLDAxNDQ0Hyc5PTgyPC4zNDL/wAALCAABAAIBAREA/8QAFAABAAAAAAAAAAAAAAAAAAAAAf/EABQQAQAAAAAAAAAAAAAAAAAAAAD/2gAIAQEAAD8AH//Z";
    private const string First = "<w:p><w:r><w:t>First</w:t></w:r></w:p>";
    private const string Second = "<w:p><w:r><w:t>Second</w:t></w:r></w:p>";
    private static readonly WordPictureInsert Picture = new(0, Png, "A <lake> & hills", 120.5, 65.25);

    [Theory]
    [InlineData(Png, "image/png")]
    [InlineData(Jpeg, "image/jpeg")]
    public void ReopensAnInsertedPictureBetweenBlocksAndCanEditIt(string data, string contentType)
    {
        using var input = CreatePackage();
        using var output = WordEditingPackage.InsertPicture(input, Picture with { Data = data });
        Assert.Equal(0, output.Position);
        var view = WordEditingPackage.ReadView(output);
        Assert.Equal("First", Assert.Single(view.Paragraphs[0].Runs).Text);
        Assert.Equal("Second", Assert.Single(view.Paragraphs[2].Runs).Text);
        var picture = Assert.IsType<WordPictureLayout>(view.Layout.Blocks[1].Picture);
        Assert.Equal(new WordPictureLayout($"data:{contentType};base64,{data}", 120.5, 65.25, Picture.Alt, "left", true,
            "Picture 1", true), picture);

        output.Position = 0;
        using var resized = WordEditingPackage.EditObject(output, new(1, Width: 50, Alt: "Updated"));
        Assert.Equal(picture with { Width = 50, Alt = "Updated" }, WordEditingPackage.ReadView(resized).Layout.Blocks[1].Picture);
        resized.Position = 0;
        using var package = WordprocessingDocument.Open(resized, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(package).Select(error => error.Description));
        var main = package.MainDocumentPart!;
        Assert.IsType<SectionProperties>(main.Document!.Body!.LastChild);
        var part = Assert.Single(main.ImageParts);
        Assert.Equal(contentType, part.ContentType);
        using var partStream = part.GetStream();
        using var media = new MemoryStream();
        partStream.CopyTo(media);
        Assert.Equal(Convert.FromBase64String(data), media.ToArray());
    }

    [Fact]
    public void AppendsBeforeSectionPropertiesAndKeepsExistingMediaAndRelationshipIds()
    {
        using var input = CreatePackage();
        var link = new Uri("https://example.invalid/link");
        using (var original = WordprocessingDocument.Open(input, true))
            original.MainDocumentPart!.AddHyperlinkRelationship(link, true, "rIdBrowserPicture");
        input.Position = 0;
        using var first = WordEditingPackage.InsertPicture(input, Picture);
        using var final = WordEditingPackage.InsertPicture(first, Picture with { Source = -1, Alt = "Appended" });

        var view = WordEditingPackage.ReadView(final);
        Assert.Equal(Picture.Alt, view.Layout.Blocks[1].Picture!.Alt);
        Assert.Equal("Second", Assert.Single(view.Paragraphs[2].Runs).Text);
        Assert.Equal("Appended", view.Layout.Blocks[3].Picture!.Alt);

        final.Position = 0;
        using var package = WordprocessingDocument.Open(final, false);
        var main = package.MainDocumentPart!;
        Assert.Equal(link, Assert.Single(main.HyperlinkRelationships, rel => rel.Id == "rIdBrowserPicture").Uri);
        Assert.Equal(2, main.ImageParts.Select(part => part.Uri).Distinct().Count());
        Assert.IsType<SectionProperties>(main.Document!.Body!.LastChild);
        var ids = main.Document.Descendants<DrawingProperties>().Select(properties => properties.Id!.Value)
            .Concat(main.Document.Descendants<PictureProperties>().Select(properties => properties.Id!.Value));
        Assert.Equal(4, ids.Distinct().Count());
    }

    [Fact]
    public void AppendsToAnEmptyBody()
    {
        using var input = CreatePackage(body: "");
        using var output = WordEditingPackage.InsertPicture(input, Picture with { Source = -1 });
        Assert.True(Assert.Single(WordEditingPackage.ReadView(output).Layout.Blocks).Picture!.CanEdit);
    }

    [Fact]
    public void UsesTheStrictNamespacesAndTheMainPartsLocation()
    {
        const string strictWord = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        const string strictRelationships = "http://purl.oclc.org/ooxml/officeDocument/relationships";
        using var input = new MemoryStream();
        using (var opc = Package.Open(input, FileMode.Create, FileAccess.ReadWrite))
        {
            var uri = new Uri("/custom/body.xml", UriKind.Relative);
            var part = opc.CreatePart(uri, "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml");
            opc.CreateRelationship(uri, TargetMode.Internal, strictRelationships + "/officeDocument");
            using var xml = part.GetStream(FileMode.Create);
            xml.Write(Encoding.UTF8.GetBytes($"<w:document xmlns:w='{strictWord}'><w:body>{First}<w:sectPr/></w:body></w:document>"));
        }
        input.Position = 0;
        using var output = WordEditingPackage.InsertPicture(input, Picture);
        Assert.True(WordEditingPackage.ReadView(output).Layout.Blocks[1].Picture!.CanEdit);
        output.Position = 0;
        using var reopened = Package.Open(output, FileMode.Open, FileAccess.Read);
        var body = reopened.GetPart(new Uri("/custom/body.xml", UriKind.Relative));
        var relationship = Assert.Single(body.GetRelationshipsByType(strictRelationships + "/image"));
        var image = PackUriHelper.ResolvePartUri(body.Uri, relationship.TargetUri);
        Assert.StartsWith("/custom/media/", image.OriginalString);
        Assert.Equal("image/png", reopened.GetPart(image).ContentType);
    }

    [Fact]
    public void ReservesDrawingIdsUsedByAPictureInTheHeader()
    {
        using var input = CreatePackage(body: "");
        using var inserted = WordEditingPackage.InsertPicture(input, Picture with { Source = -1 });
        using var withHeader = new MemoryStream();
        inserted.CopyTo(withHeader);
        withHeader.Position = 0;
        using (var package = WordprocessingDocument.Open(withHeader, true))
        {
            var main = package.MainDocumentPart!;
            var body = main.Document!.Body!;
            var header = main.AddNewPart<HeaderPart>();
            var image = Assert.Single(main.ImageParts);
            header.AddPart(image, main.GetIdOfPart(image));
            var paragraph = (Paragraph)Assert.Single(body.Elements<Paragraph>()).CloneNode(true);
            paragraph.Descendants<DrawingProperties>().Single().Id = 3;
            paragraph.Descendants<PictureProperties>().Single().Id = 4;
            header.Header = new Header(paragraph);
            body.GetFirstChild<SectionProperties>()!.PrependChild(new HeaderReference
            {
                Id = main.GetIdOfPart(header),
                Type = HeaderFooterValues.Default
            });
        }
        withHeader.Position = 0;
        using var output = WordEditingPackage.InsertPicture(withHeader, Picture with { Source = -1 });
        using var reopened = WordprocessingDocument.Open(output, false);
        var word = reopened.MainDocumentPart!;
        var headerStory = Assert.Single(word.HeaderParts).Header!;
        Assert.Equal(3u, Assert.Single(headerStory.Descendants<DrawingProperties>()).Id!.Value);
        Assert.Equal(4u, Assert.Single(headerStory.Descendants<PictureProperties>()).Id!.Value);
        Assert.Equal([1u, 5u], word.Document!.Descendants<DrawingProperties>().Select(properties => properties.Id!.Value));
        Assert.Equal([2u, 6u], word.Document.Descendants<PictureProperties>().Select(properties => properties.Id!.Value));
    }

    [Theory]
    [InlineData(-2)]
    [InlineData(2)]
    public void RejectsUnknownSource(int source)
    {
        using var input = CreatePackage();
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.InsertPicture(input, Picture with { Source = source }));
    }

    [Theory]
    [InlineData("data:image/png;base64," + Png)]
    [InlineData(Png + " \t\r\n")]
    [InlineData(Png + "\u00A0\u2003\u2028\u3000")]
    [InlineData("not base64")]
    [InlineData("aGVsbG8=")]
    [InlineData("iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAAAAADRSSBW")]
    public void RejectsInvalidPictureData(string data)
    {
        using var input = CreatePackage();
        var error = Assert.Throws<InvalidDataException>(() => WordEditingPackage.InsertPicture(input, Picture with { Data = data }));
        Assert.Equal("Use base64 PNG or JPEG picture data within the browser's image limits.", error.Message);
    }

    [Fact]
    public void RejectsPicturesOverTheByteOrPixelLimit()
    {
        var image = Convert.FromBase64String(Png);
        BinaryPrimitives.WriteUInt32BigEndian(image.AsSpan(16), 8193);
        using var largeRaster = CreatePackage();
        Assert.Throws<InvalidDataException>(() =>
            WordEditingPackage.InsertPicture(largeRaster, Picture with { Data = Convert.ToBase64String(image) }));
        using var largePayload = CreatePackage();
        var data = Convert.ToBase64String(new byte[4 * 1024 * 1024 + 1]);
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.InsertPicture(largePayload, Picture with { Data = data }));
    }

    [Theory]
    [InlineData(0, 10, "")]
    [InlineData(1, 1441, "")]
    [InlineData(double.NaN, 1, "")]
    [InlineData(1, 1, "\u0001")]
    public void RejectsInvalidDimensionsOrAlternativeText(double width, double height, string alt)
    {
        using var input = CreatePackage();
        Assert.Throws<InvalidDataException>(() =>
            WordEditingPackage.InsertPicture(input, Picture with { Width = width, Height = height, Alt = alt }));
    }

    [Theory]
    [InlineData("<w:documentProtection w:edit='readOnly' w:enforcement='1'/>", false, "protected or signed")]
    [InlineData("", true, "protected or signed")]
    [InlineData("<w:trackRevisions/>", false, "Track Changes")]
    public void RejectsLockedOrTrackedDocuments(string settings, bool signed, string reason)
    {
        using var input = CreatePackage(settings: settings, signed: signed);
        Assert.Contains(reason, Assert.Throws<InvalidDataException>(() => WordEditingPackage.InsertPicture(input, Picture)).Message);
    }

    [Theory]
    [InlineData("<w:bookmarkStart w:id='2' w:name='crossBlock'/>", "<w:bookmarkEnd w:id='2'/>")]
    [InlineData("<w:permStart w:id='2' w:edGrp='everyone'/>", "<w:permEnd w:id='2'/>")]
    [InlineData("<w:pPr><w:rPr><w:del w:id='2' w:author='Author'/></w:rPr></w:pPr>", "")]
    public void RejectsInsertionAcrossRangesAndRevisedParagraphMarks(string start, string end)
    {
        using var input = CreatePackage(body: $"<w:p>{start}</w:p><w:p>{end}</w:p>");
        Assert.Contains("position", Assert.Throws<InvalidDataException>(() => WordEditingPackage.InsertPicture(input, Picture)).Message);
    }

    [Fact]
    public void RejectsInsertionWhenTheNewPictureWouldExceedTheDisplayCount()
    {
        using var input = CreatePackage(body: "");
        using var inserted = WordEditingPackage.InsertPicture(input, Picture with { Source = -1 });
        using var crowded = new MemoryStream();
        inserted.CopyTo(crowded);
        crowded.Position = 0;
        using (var package = WordprocessingDocument.Open(crowded, true))
        {
            var body = package.MainDocumentPart!.Document!.Body!;
            var original = Assert.Single(body.Elements<Paragraph>());
            for (var index = 1; index < 128; index++)
            {
                var paragraph = (Paragraph)original.CloneNode(true);
                paragraph.Descendants<DrawingProperties>().Single().Id = (uint)(index * 2 + 1);
                paragraph.Descendants<PictureProperties>().Single().Id = (uint)(index * 2 + 2);
                body.InsertBefore(paragraph, body.LastChild);
            }
        }
        crowded.Position = 0;
        Assert.Contains("display limits",
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.InsertPicture(crowded, Picture with { Source = -1 })).Message);
    }

    private static MemoryStream CreatePackage(string body = First + Second, string settings = "", bool signed = false)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            using var xml = new MemoryStream(Encoding.UTF8.GetBytes($"""
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>{body}<w:sectPr/></w:body>
                </w:document>
                """));
            main.FeedData(xml);
            if (settings.Length != 0)
            {
                using var settingsXml = new MemoryStream(Encoding.UTF8.GetBytes($"""
                    <w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{settings}</w:settings>
                    """));
                main.AddNewPart<DocumentSettingsPart>().FeedData(settingsXml);
            }
        }
        if (signed)
        {
            using var package = Package.Open(stream, FileMode.Open, FileAccess.ReadWrite);
            var origin = new Uri("/_xmlsignatures/origin.sigs", UriKind.Relative);
            package.CreatePart(origin, "application/vnd.openxmlformats-package.digital-signature-origin");
            package.CreateRelationship(origin, TargetMode.Internal,
                "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin");
        }
        stream.Position = 0;
        return stream;
    }
}
