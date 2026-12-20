using System.Buffers.Binary;
using System.Net;
using System.Net.Http.Json;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserImageResponseTests
{
    private const string DigestHeader = "X-CellBridge-Image-Digest";

    [Theory]
    [InlineData(true, false)]
    [InlineData(true, true)]
    [InlineData(false, false)]
    public async Task OnlyAnOptedInSaveWithMatchingImagesReturnsTheSmallerResponse(bool word, bool nested)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync("owner");
        var editor = word ? "word" : "slides";
        var extension = word ? "docx" : "pptx";
        var package = word ? WordPackage(nested) : SlidesPackage();
        var document = await fixture.Service.CreateAsync($"/shared/Pictures.{extension}", package,
            new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true));
        Assert.NotNull(document);
        var path = $"/api/{editor}/{document.ResourceId:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var digest = initial.GetProperty("imageDigest").GetString();
        Assert.Matches("^[A-F0-9]{64}$", digest!);
        var urls = ImageUrls(initial, word, nested);
        Assert.Equal(word ? 2 : 1, urls.Length);
        Assert.All(urls, url => Assert.StartsWith("data:image/png;base64,", url));
        if (word) Assert.NotEqual(urls[0], urls[1]);

        using var shortResponse = await PostAsync(owner, path, initial, word, "First save", digest);
        var (saved, shortSize) = await ReadAsync(shortResponse);
        Assert.True(saved.GetProperty("imagesReused").GetBoolean());
        Assert.Equal(digest, saved.GetProperty("imageDigest").GetString());
        Assert.NotEqual(Version(initial), Version(saved));
        Assert.Equal(initial.GetProperty("mergeScope").GetString(), saved.GetProperty("mergeScope").GetString());
        if (word)
            Assert.All(ImageUrls(saved, word, nested), url => Assert.Equal("", url));
        else
            Assert.False(saved.GetProperty("deck").TryGetProperty("images", out _));

        using var stale = await PostAsync(owner, path, initial, word, "Stale edit", digest);
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);

        using var getWithDigest = new HttpRequestMessage(HttpMethod.Get, path);
        getWithDigest.Headers.Add(DigestHeader, digest);
        using var opened = await owner.SendAsync(getWithDigest);
        var (reopened, _) = await ReadAsync(opened);
        AssertFull(reopened);
        Assert.Equal(Version(saved), Version(reopened));

        using var ordinaryResponse = await PostAsync(owner, path, reopened, word, "Second save");
        var (ordinary, fullSize) = await ReadAsync(ordinaryResponse);
        AssertFull(ordinary);
        Assert.True(fullSize > 1024 * 1024);
        Assert.True(shortSize < fullSize / 100);

        using var mismatch = await PostAsync(owner, path, ordinary, word, "Third save", new string('0', 64));
        var (full, _) = await ReadAsync(mismatch);
        AssertFull(full);

        void AssertFull(JsonElement data)
        {
            Assert.False(data.GetProperty("imagesReused").GetBoolean());
            Assert.Equal(digest, data.GetProperty("imageDigest").GetString());
            Assert.Equal(urls, ImageUrls(data, word, nested));
        }
    }

    private static string? Version(JsonElement view) => view.GetProperty("version").GetString();

    private static string?[] ImageUrls(JsonElement view, bool word, bool nested)
    {
        if (!word) return view.GetProperty("deck").GetProperty("images").EnumerateArray()
            .Select(image => image.GetString()).ToArray();

        var blocks = view.GetProperty("layout").GetProperty("blocks");
        var picture = blocks[1].GetProperty("picture");
        var table = blocks[2].GetProperty("table");
        var cell = table.GetProperty("rows")[0].GetProperty("cells")[0];
        if (nested)
            cell = cell.GetProperty("nestedTables")[0].GetProperty("table").GetProperty("rows")[0].GetProperty("cells")[0];
        var cellPicture = cell.GetProperty("paragraphs")[0].GetProperty("picture");
        return [picture.GetProperty("dataUrl").GetString(), cellPicture.GetProperty("dataUrl").GetString()];
    }

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, string path, JsonElement view,
        bool word, string text, string? digest = null)
    {
        object body;
        if (word)
        {
            var paragraphs = JsonNode.Parse(view.GetProperty("paragraphs").GetRawText())!.AsArray();
            paragraphs[0]!["runs"]![0]!["text"] = text;
            body = new { version = Version(view), paragraphs };
        }
        else
        {
            body = new
            {
                version = Version(view),
                changes = new[] { new { slide = 0, shape = SlidesTestDeck.TextShapeId, paragraph = 0, text } }
            };
        }

        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(body) };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, view.GetProperty("csrfToken").GetString());
        if (digest is not null) request.Headers.Add(DigestHeader, digest);
        return await client.SendAsync(request);
    }

    private static async Task<(JsonElement View, int Bytes)> ReadAsync(HttpResponseMessage response)
    {
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var bytes = await response.Content.ReadAsByteArrayAsync();
        return (JsonSerializer.Deserialize<JsonElement>(bytes), bytes.Length);
    }

    private static byte[] SlidesPackage()
    {
        using var stream = new MemoryStream();
        stream.Write(SlidesTestDeck.CreateWithContent());
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, isEditable: true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            using var png = new MemoryStream(LargePng((byte)'a'));
            Assert.Single(slide.ImageParts).FeedData(png);
        }
        return stream.ToArray();
    }

    private static byte[] WordPackage(bool nested)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            var picture = Picture(2, "rIdSecond");
            if (nested)
                picture = $"""
                    <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>
                      {picture}
                    </w:tc></w:tr></w:tbl>
                    <w:p/>
                    """;
            using var xml = new MemoryStream(Encoding.UTF8.GetBytes($$"""
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                    xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                    xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
                    xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <w:body>
                    <w:p><w:r><w:t>Initial text</w:t></w:r></w:p>
                    {{Picture(1, "rIdFirst")}}
                    <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>
                      {{picture}}
                    </w:tc></w:tr></w:tbl>
                  </w:body>
                </w:document>
                """));
            main.FeedData(xml);
            using var first = new MemoryStream(LargePng((byte)'a'));
            using var second = new MemoryStream(LargePng((byte)'b'));
            main.AddImagePart(ImagePartType.Png, "rIdFirst").FeedData(first);
            main.AddImagePart(ImagePartType.Png, "rIdSecond").FeedData(second);
        }
        return stream.ToArray();
    }

    private static string Picture(int id, string relationship) => $"""
        <w:p><w:r><w:drawing><wp:inline>
          <wp:extent cx="1828800" cy="914400"/>
          <wp:docPr id="{id}" name="Photo {id}"/>
          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>
            <pic:nvPicPr><pic:cNvPr id="{id}" name="Photo {id}"/><pic:cNvPicPr/></pic:nvPicPr>
            <pic:blipFill><a:blip r:embed="{relationship}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
            <pic:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
          </pic:pic></a:graphicData></a:graphic>
        </wp:inline></w:drawing></w:r></w:p>
        """;

    private static byte[] LargePng(byte fill)
    {
        var pixel = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAAAAADRSSBWAAAAC0lEQVR42mOsZwAAAQQAgZPs07IAAAAASUVORK5CYII=");
        const int ihdrEnd = 33;
        const int commentLength = 1024 * 1024;
        var result = new byte[pixel.Length + commentLength + 12];
        pixel.AsSpan(0, ihdrEnd).CopyTo(result);
        var chunk = result.AsSpan(ihdrEnd, commentLength + 12);
        BinaryPrimitives.WriteInt32BigEndian(chunk, commentLength);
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
        pixel.AsSpan(ihdrEnd).CopyTo(result.AsSpan(ihdrEnd + chunk.Length));
        return result;
    }
}
