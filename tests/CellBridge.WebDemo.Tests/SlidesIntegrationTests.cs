using System.Net;
using System.Net.Http.Json;
using System.Text.RegularExpressions;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesIntegrationTests
{
    private const string DocumentName = "Review.pptx";
    private const string Owner = "owner";
    private const string Reader = "reader";

    [Fact]
    public async Task LibraryLinksToTheAuthenticatedSlidesEditor()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, DocumentName, "pptx");

        var library = await owner.GetStringAsync("/library");
        var link = Regex.Match(library, """<a\b[^>]*\shref="([^"]+)"[^>]*>\s*Edit in browser\s*</a>""");
        Assert.True(link.Success, "The library did not render an Edit in browser link.");
        var editorPath = WebUtility.HtmlDecode(link.Groups[1].Value);
        Assert.Equal($"/slides/{id:D}", editorPath);

        using var page = await owner.GetAsync(editorPath);
        Assert.Equal(HttpStatusCode.OK, page.StatusCode);
        Assert.Equal("text/html", page.Content.Headers.ContentType?.MediaType);
        Assert.Contains($"data-api-url=\"{ApiPath(id)}\"", await page.Content.ReadAsStringAsync());

        using var anonymous = fixture.CreateClient();
        using var challenge = await anonymous.GetAsync(editorPath);
        Assert.Equal(HttpStatusCode.Redirect, challenge.StatusCode);
        Assert.Equal($"/Account/Login?ReturnUrl={Uri.EscapeDataString(editorPath)}", challenge.Headers.Location?.PathAndQuery);
    }

    [Fact]
    public async Task SaveAndAppendUpdateTheDownloadAndRejectAStaleVersion()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var seeded = await fixture.Service.CreateAsync($"/shared/{DocumentName}",
            SlidesTestDeck.CreateWithContent(), new CellBridgeActor(new(Owner, Owner, Owner), CanCreate: true));
        Assert.NotNull(seeded);
        var id = seeded.ResourceId;
        var initial = await ReadSlidesAsync(owner, id);
        Assert.Equal(DocumentName, initial.Name);
        Assert.True(initial.CanEdit);
        Assert.False(string.IsNullOrWhiteSpace(initial.Version));
        Assert.False(string.IsNullOrWhiteSpace(initial.CsrfToken));

        var originalSlide = Assert.Single(initial.Deck.Slides);
        var originalShape = Assert.Single(originalSlide.Shapes, shape => shape.Id == SlidesTestDeck.TextShapeId);
        Assert.Equal("Original title", originalShape.Paragraphs[0].Text);
        using var rejected = await SaveAsync(owner, id, initial, initial.CsrfToken,
            new(0, originalShape.Id, 0, "Partial edit"),
            new(0, originalShape.Id, 1, "Rejected field edit"));
        Assert.Equal(HttpStatusCode.UnprocessableEntity, rejected.StatusCode);
        var afterRejection = await ReadSlidesAsync(owner, id);
        Assert.Equal(initial.Version, afterRejection.Version);
        var unchanged = Assert.Single(Assert.Single(afterRejection.Deck.Slides).Shapes, shape => shape.Id == originalShape.Id);
        Assert.Equal("Original title", unchanged.Paragraphs[0].Text);

        using var edit = await SaveAsync(owner, id, initial, initial.CsrfToken,
            new(0, originalShape.Id, 0, "Review agenda"),
            new(1, 0, 0, ""),
            new(1, -1, 0, "Follow-up"));
        var updated = await ReadResponseAsync(edit);
        Assert.NotEqual(initial.Version, updated.Version);
        Assert.Collection(updated.Deck.Slides,
            slide => Assert.Equal("Review agenda",
                Assert.Single(slide.Shapes, shape => shape.Id == originalShape.Id).Paragraphs[0].Text),
            slide => Assert.Contains(slide.Shapes, shape => shape.Id > 0 &&
                shape.Paragraphs.Any(paragraph => paragraph.Text == "Follow-up")));

        using var stale = await SaveAsync(owner, id, initial, initial.CsrfToken,
            new BrowserSlideChange(0, originalShape.Id, 0, "Stale edit"));
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        Assert.Equal(updated.Version, (await ReadSlidesAsync(owner, id)).Version);

        using var download = await owner.GetAsync($"/shared/{DocumentName}?download=true");
        Assert.Equal(HttpStatusCode.OK, download.StatusCode);
        Assert.Equal("attachment", download.Content.Headers.ContentDisposition?.DispositionType);
        using var stream = new MemoryStream(await download.Content.ReadAsByteArrayAsync());
        using var presentation = PresentationDocument.Open(stream, isEditable: false);
        Assert.Collection(SlidesTestDeck.OrderedSlides(presentation),
            slide => SlidesTestDeck.AssertOriginalSlide(slide, "Review agenda"),
            slide => Assert.Equal("Follow-up", Assert.Single(SlidesTestDeck.TextOf(slide))));
    }

    [Fact]
    public async Task SaveRequiresAuthenticationWriteAccessAndAntiforgery()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, DocumentName, "pptx");
        var head = Assert.Single(await fixture.Service.Provider.Documents.ListAsync(0, 100));
        var ownerActor = new CellBridgeActor(new(Owner, Owner, Owner));
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(id,
            head.LifecycleGeneration, head.AuthorityGeneration, ownerActor, new(Reader, Reader, Reader), DocumentAccess.Read));

        var ownerView = await ReadSlidesAsync(owner, id);
        var change = new BrowserSlideChange(0, -1, 0, "Rejected title");
        using var anonymous = fixture.CreateClient();
        using var challenge = await SaveAsync(anonymous, id, ownerView, ownerView.CsrfToken, change);
        Assert.Equal(HttpStatusCode.Redirect, challenge.StatusCode);

        using var reader = await fixture.SignInAsync(Reader, canCreate: false);
        var readerView = await ReadSlidesAsync(reader, id);
        Assert.False(readerView.CanEdit);
        using var forbidden = await SaveAsync(reader, id, readerView, readerView.CsrfToken, change);
        Assert.Equal(HttpStatusCode.Forbidden, forbidden.StatusCode);

        using var missing = await SaveAsync(owner, id, ownerView, null, change);
        Assert.Equal(HttpStatusCode.BadRequest, missing.StatusCode);
        using var invalid = await SaveAsync(owner, id, ownerView, "invalid", change);
        Assert.Equal(HttpStatusCode.BadRequest, invalid.StatusCode);
        var reopened = await ReadSlidesAsync(owner, id);
        Assert.Equal(ownerView.Version, reopened.Version);
        Assert.All(Assert.Single(reopened.Deck.Slides).Shapes, shape =>
            Assert.All(shape.Paragraphs, paragraph => Assert.Empty(paragraph.Text)));
    }

    private static string ApiPath(Guid id) => $"/api/slides/{id:D}";

    private static async Task<SlidesView> ReadSlidesAsync(HttpClient client, Guid id)
    {
        using var response = await client.GetAsync(ApiPath(id));
        return await ReadResponseAsync(response);
    }

    private static async Task<SlidesView> ReadResponseAsync(HttpResponseMessage response)
    {
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        return Assert.IsType<SlidesView>(await response.Content.ReadFromJsonAsync<SlidesView>());
    }

    private static async Task<HttpResponseMessage> SaveAsync(HttpClient client, Guid id, SlidesView presentation,
        string? token, params BrowserSlideChange[] changes)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, ApiPath(id))
        {
            Content = JsonContent.Create(new { version = presentation.Version, changes }),
        };
        if (token is not null)
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, token);
        return await client.SendAsync(request);
    }

    private sealed record SlidesView(string Name, string Version, string CsrfToken, bool CanEdit, BrowserDeck Deck);
}
