using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserSaveProjectionTests
{
    private const string Owner = "save-projection-owner";
    private static readonly CellBridgeActor Actor = new(new(Owner, Owner, Owner), CanCreate: true);

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WordParagraphSaveMatchesColdProjection(bool insertParagraph)
    {
        using var source = WordReviewDocument.Create("""
            <w:p><w:r><w:t>Draft</w:t></w:r></w:p>
            <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Keep this</w:t></w:r></w:p>
            """);
        var paragraphs = BrowserWord.ReadView(source).Paragraphs;
        paragraphs[0] = paragraphs[0] with { Runs = [paragraphs[0].Runs[0] with { Text = "Updated\r\ntext" }] };
        if (insertParagraph)
            paragraphs = [paragraphs[0], new(null, "normal", "left", [new("New paragraph")]), paragraphs[1]];

        source.Position = 0;
        var (package, read) = BrowserWord.PrepareParagraphSave(source, paragraphs);
        using var savedPackage = package;
        Assert.Equal(!insertParagraph, read is not null);
        var saved = read is null ? BrowserWord.ReadView(savedPackage) : read(null);
        using var reopened = new MemoryStream(savedPackage.ToArray());
        var cold = BrowserWord.ReadView(reopened);
        Assert.True(JsonElement.DeepEquals(JsonSerializer.SerializeToElement(cold), JsonSerializer.SerializeToElement(saved)));
        Assert.Equal("Updated\ntext", WordReviewDocument.VisibleText(saved.Paragraphs[0]));
        Assert.True(Assert.Single(saved.Paragraphs[^1].Runs).Bold);
    }

    [Fact]
    public async Task WordPictureSaveReturnsTheValidatedLayoutAndScope()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Picture.docx", "docx");
        var path = $"/api/word/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        using var response = await PostAsync(owner, path, initial, new
        {
            version = Version(initial),
            pictureInsert = new { source = -1, data = SlidesTestDeck.PixelBase64,
                alt = "Inserted picture", width = 72, height = 72 },
        });
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var saved = await response.Content.ReadFromJsonAsync<JsonElement>();
        var cold = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.Contains("Inserted picture", saved.GetProperty("layout").GetRawText());
        Assert.True(saved.TryGetProperty("history", out _));
        Assert.Equal(Version(saved), Version(cold));
        Assert.True(JsonElement.DeepEquals(saved.GetProperty("layout"), cold.GetProperty("layout")));
        Assert.True(JsonElement.DeepEquals(saved.GetProperty("mergeScope"), cold.GetProperty("mergeScope")));
        Assert.True(JsonElement.DeepEquals(saved.GetProperty("imageDigest"), cold.GetProperty("imageDigest")));
    }

    [Fact]
    public async Task SlidesTextSaveValidatesTheResultingDeckBeforeCommit()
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

        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var documentHead = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync("/shared/Limit.pptx", source.ToArray(), Actor));
        var path = $"/api/slides/{documentHead.ResourceId:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        using var accepted = await ChangeTitleAsync(initial, 63);
        Assert.Equal(HttpStatusCode.OK, accepted.StatusCode);
        var saved = await accepted.Content.ReadFromJsonAsync<JsonElement>();
        using var rejected = await ChangeTitleAsync(saved, 64);
        Assert.Equal(HttpStatusCode.UnprocessableEntity, rejected.StatusCode);

        var cold = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.NotEqual(Version(initial), Version(saved));
        Assert.Equal(Version(saved), Version(cold));
        Assert.True(JsonElement.DeepEquals(saved.GetProperty("mergeScope"), cold.GetProperty("mergeScope")));
        Assert.True(JsonElement.DeepEquals(saved.GetProperty("deck"), cold.GetProperty("deck")));

        Task<HttpResponseMessage> ChangeTitleAsync(JsonElement view, int length) =>
            PostAsync(owner, path, view, new
            {
                version = Version(view),
                changes = new[] { new { slide = 0, shape = SlidesTestDeck.TextShapeId, paragraph = 0, text = new string('b', length) } },
            });
    }

    private static string? Version(JsonElement view) => view.GetProperty("version").GetString();

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, string path, JsonElement view, object body)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(body) };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, view.GetProperty("csrfToken").GetString());
        return await client.SendAsync(request);
    }
}
