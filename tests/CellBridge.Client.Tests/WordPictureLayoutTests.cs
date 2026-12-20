using System.Buffers.Binary;
using System.Text;
using System.Text.Json;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Tests;

public sealed class WordPictureLayoutTests
{
    private static readonly byte[] Png = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAAAAADRSSBWAAAAC0lEQVR42mOsZwAAAQQAgZPs07IAAAAASUVORK5CYII=");
    private static readonly byte[] Jpeg = Convert.FromBase64String(
        "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAgGBgcGBQgHBwcJCQgKDBQNDAsLDBkSEw8UHRofHh0aHBwgJC4nICIsIxwcKDcpLDAxNDQ0Hyc5PTgyPC4zNDL/wAALCAABAAIBAREA/8QAFAABAAAAAAAAAAAAAAAAAAAAAf/EABQQAQAAAAAAAAAAAAAAAAAAAAD/2gAIAQEAAD8AH//Z");

    [Theory]
    [InlineData(true, "image/png")]
    [InlineData(false, "image/jpeg")]
    public void ReadsStandaloneRasterWithPointDimensionsAndAltText(bool png, string mime)
    {
        var image = png ? Png : Jpeg;
        using var input = Package(Paragraph(Drawing()), image, png ? ImagePartType.Png : ImagePartType.Jpeg);

        var view = WordEditingPackage.ReadView(input);
        var picture = Assert.IsType<WordPictureLayout>(Assert.Single(view.Layout.Blocks).Picture);
        Assert.Equal($"data:{mime};base64," + Convert.ToBase64String(image), picture.DataUrl);
        Assert.Equal(144, picture.Width);
        Assert.Equal(72, picture.Height);
        Assert.Equal("A lake", picture.Alt);
        Assert.Equal("center", picture.Align);
        Assert.True(Assert.Single(view.Paragraphs).ReadOnly);
    }

    [Fact]
    public void ReadsAStandalonePictureFromAReadOnlyTableCell()
    {
        var cell = $"""
            <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>
              <w:p><w:r><w:t>Caption</w:t></w:r></w:p>
              {Paragraph(Drawing())}
            </w:tc></w:tr></w:tbl>
            """;
        using var input = Package(cell, Png, ImagePartType.Png);

        var view = WordEditingPackage.ReadView(input);
        var block = Assert.Single(view.Layout.Blocks);
        var table = Assert.IsType<WordTableLayout>(block.Table);
        var paragraphs = Assert.Single(Assert.Single(table.Rows).Cells).Paragraphs;
        Assert.Equal("Caption", Assert.Single(paragraphs[0].Runs).Text);
        Assert.Equal("A lake", paragraphs[1].Picture?.Alt);
        Assert.True(Assert.Single(view.Paragraphs).ReadOnly);
    }

    [Fact]
    public void LeavesUnsupportedAndHiddenPicturesInTheReadOnlyFallback()
    {
        var drawing = Drawing();
        var body = string.Concat(
            Paragraph(Drawing(id: "missing")),
            Paragraph(Drawing(id: "remote")),
            Paragraph(drawing.Replace("r:embed", "r:link", StringComparison.Ordinal)),
            Paragraph(drawing.Replace("wp:inline", "wp:anchor", StringComparison.Ordinal)),
            Paragraph(drawing.Replace("<wp:docPr ", "<wp:docPr hidden=\"1\" ", StringComparison.Ordinal)),
            Paragraph(drawing.Replace("1828800", "99999999", StringComparison.Ordinal)),
            $"<w:p><w:r><w:rPr><w:vanish/></w:rPr>{drawing}</w:r></w:p>",
            $"<w:p><w:del w:id=\"2\" w:author=\"A\"><w:r>{drawing}</w:r></w:del></w:p>",
            $"<w:p><w:r><w:t>Caption</w:t>{drawing}</w:r></w:p>",
            "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r></w:p>",
            Paragraph(drawing),
            "<w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>");
        using var input = Package(body, Png, ImagePartType.Png);

        var view = WordEditingPackage.ReadView(input);
        Assert.All(view.Layout.Blocks, block => Assert.Null(block.Picture));
        Assert.All(view.Paragraphs, paragraph => Assert.True(paragraph.ReadOnly));
    }

    [Fact]
    public void SkipsMismatchedAndOversizeRasterData()
    {
        using var mismatch = Package(Paragraph(Drawing()), Png, ImagePartType.Jpeg);
        Assert.Null(Assert.Single(WordEditingPackage.ReadView(mismatch).Layout.Blocks).Picture);
        AssertCannotEdit(mismatch);

        using var oversized = Package(Paragraph(Drawing()), WithPngComment(4 * 1024 * 1024), ImagePartType.Png);
        Assert.Null(Assert.Single(WordEditingPackage.ReadView(oversized).Layout.Blocks).Picture);
        AssertCannotEdit(oversized);

        var hugeDimensions = (byte[])Png.Clone();
        BinaryPrimitives.WriteUInt32BigEndian(hugeDimensions.AsSpan(16), 8193);
        using var oversizedRaster = Package(Paragraph(Drawing()), hugeDimensions, ImagePartType.Png);
        Assert.Null(Assert.Single(WordEditingPackage.ReadView(oversizedRaster).Layout.Blocks).Picture);
        AssertCannotEdit(oversizedRaster);

        static void AssertCannotEdit(MemoryStream input)
        {
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, Alt: "New")));
        }
    }

    [Fact]
    public void SkipsAndRejectsJpegWithAShortScanHeader()
    {
        var image = (byte[])Jpeg.Clone();
        ReadOnlySpan<byte> scanMarker = [0xFF, 0xDA];
        var scan = image.AsSpan().IndexOf(scanMarker);
        Assert.True(scan >= 0);
        BinaryPrimitives.WriteUInt16BigEndian(image.AsSpan(scan + 2), 7);
        using var input = Package(Paragraph(Drawing()), image, ImagePartType.Jpeg);

        Assert.Null(Assert.Single(WordEditingPackage.ReadView(input).Layout.Blocks).Picture);

        input.Position = 0;
        var edit = new WordPictureInsert(-1, Convert.ToBase64String(image), "", 32, 32);
        var error = Assert.Throws<InvalidDataException>(() => WordEditingPackage.InsertPicture(input, edit));
        Assert.Equal("Use base64 PNG or JPEG picture data within the browser's image limits.", error.Message);
    }

    [Fact]
    public void CountsJsonEscapesInRepeatedPicturesAgainstTheSerializedPictureBudget()
    {
        var image = WithPngComment(256 * 1024, 0xBE);
        using var input = Package(string.Concat(Enumerable.Repeat(Paragraph(Drawing()), 40)),
            image, ImagePartType.Png);

        var blocks = WordEditingPackage.ReadView(input).Layout.Blocks;
        var picture = Assert.IsType<WordPictureLayout>(blocks[0].Picture);
        const string prefix = "data:image/png;base64,";
        Assert.StartsWith(prefix, picture.DataUrl);
        Assert.Contains('+', picture.DataUrl);
        var json = JsonSerializer.SerializeToUtf8Bytes(picture, JsonSerializerOptions.Web);
        var roundTrip = Assert.IsType<WordPictureLayout>(
            JsonSerializer.Deserialize<WordPictureLayout>(json, JsonSerializerOptions.Web));
        Assert.Equal(image, Convert.FromBase64String(roundTrip.DataUrl[prefix.Length..]));

        Assert.Null(blocks[^1].Picture);
        var pictureCount = blocks.Count(block => block.Picture is not null);
        Assert.InRange(pictureCount * json.Length, 1, 8 * 1024 * 1024);
        Assert.True(blocks[pictureCount - 1].Picture!.CanEdit);
        Assert.Null(blocks[pictureCount].Picture);
        input.Position = 0;
        using var edited = WordEditingPackage.EditObject(input, new(pictureCount - 1, Alt: "New"));
        Assert.Equal("New", WordEditingPackage.ReadView(edited).Layout.Blocks[pictureCount - 1].Picture!.Alt);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(pictureCount, Alt: "New")));
    }

    private static string Paragraph(string drawing) =>
        $"""<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r/><w:r>{drawing}</w:r></w:p>""";

    private static string Drawing(string id = "rIdRaster") => $$"""
        <w:drawing><wp:inline>
          <wp:extent cx="1828800" cy="914400"/>
          <wp:docPr id="1" name="Photo" descr="A lake"/>
          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic>
              <pic:nvPicPr><pic:cNvPr id="0" name="photo"/><pic:cNvPicPr/></pic:nvPicPr>
              <pic:blipFill><a:blip r:embed="{{id}}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
              <pic:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
            </pic:pic>
          </a:graphicData></a:graphic>
        </wp:inline></w:drawing>
        """;

    private static MemoryStream Package(string body, byte[] image, PartTypeInfo type)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            using var xml = new MemoryStream(Encoding.UTF8.GetBytes($$"""
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                    xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                    xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
                    xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <w:body>{{body}}</w:body>
                </w:document>
                """));
            main.FeedData(xml);
            using var imageStream = new MemoryStream(image);
            main.AddImagePart(type, "rIdRaster").FeedData(imageStream);
            main.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                new Uri("https://example.invalid/photo.png"), "remote");
        }
        stream.Position = 0;
        return stream;
    }

    private static byte[] WithPngComment(int length, byte fill = (byte)'a')
    {
        const int ihdrEnd = 33;
        var result = new byte[Png.Length + length + 12];
        Png.AsSpan(0, ihdrEnd).CopyTo(result);
        var chunk = result.AsSpan(ihdrEnd, length + 12);
        BinaryPrimitives.WriteInt32BigEndian(chunk, length);
        "tEXtComment\0"u8.CopyTo(chunk[4..]);
        chunk[16..^4].Fill(fill);
        uint crc = uint.MaxValue;
        foreach (var value in chunk[4..^4])
        {
            crc ^= value;
            for (var bit = 0; bit < 8; bit++)
                crc = (crc >> 1) ^ ((crc & 1) == 0 ? 0u : 0xEDB88320u);
        }
        BinaryPrimitives.WriteUInt32BigEndian(chunk[^4..], ~crc);
        Png.AsSpan(ihdrEnd).CopyTo(result.AsSpan(ihdrEnd + chunk.Length));
        return result;
    }
}
