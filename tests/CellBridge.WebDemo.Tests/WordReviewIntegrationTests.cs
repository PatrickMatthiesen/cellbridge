using System.Net;
using System.Net.Http.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using static CellBridge.WebDemo.Tests.WordReviewDocument;

namespace CellBridge.WebDemo.Tests;

public sealed class WordReviewIntegrationTests
{
    private const string Owner = "review-owner";
    private const string Reader = "review-reader";

    [Fact]
    public async Task ReviewSavesUseTheAuthenticatedAuthorAndRejectAStaleVersion()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var original = Create("""
            <w:p><w:r><w:t>Old value</w:t></w:r></w:p>
            <w:p><w:r><w:t>Comment target</w:t></w:r></w:p>
            """);
        var (id, download) = await SeedAsync(fixture, original);
        var before = await ReadAsync(owner, id);
        Assert.True(before.CanEdit);
        Assert.True(before.CanReview);
        Assert.Empty(before.Revisions);
        Assert.Empty(before.Comments);

        using var suggestion = await PostAsync(owner, id, before, before.CsrfToken, new
        {
            kind = "suggest", source = 0, text = "New value", author = "Spoofed author",
        });
        var suggested = await ReadResponseAsync(suggestion);
        Assert.NotEqual(before.Version, suggested.Version);
        Assert.Equal("New value", VisibleText(suggested.Paragraphs[0]));
        Assert.Equal(2, suggested.Revisions.Length);
        Assert.All(suggested.Revisions, revision => Assert.Equal(Owner, revision.Author));

        var comment = new { kind = "comment", source = 1, text = "Check value", start = 0, length = 7, author = "Spoofed author" };
        using var stale = await PostAsync(owner, id, before, before.CsrfToken, comment);
        await AssertErrorAsync(stale, HttpStatusCode.Conflict);
        var afterConflict = await ReadAsync(owner, id);
        Assert.Equal(suggested.Version, afterConflict.Version);
        Assert.Empty(afterConflict.Comments);

        using var newComment = await PostAsync(owner, id, afterConflict, afterConflict.CsrfToken, comment);
        var commented = await ReadResponseAsync(newComment);
        Assert.NotEqual(afterConflict.Version, commented.Version);
        var savedComment = Assert.Single(commented.Comments);
        Assert.Equal(Owner, savedComment.Author);
        Assert.Equal("Check value", savedComment.Text);

        var reopened = await ReadAsync(owner, id);
        Assert.Equal(commented.Version, reopened.Version);
        Assert.Equal(suggested.Revisions, reopened.Revisions);
        Assert.Equal(savedComment, Assert.Single(reopened.Comments));

        using var bytes = new MemoryStream(await owner.GetByteArrayAsync(download));
        using var document = WordprocessingDocument.Open(bytes, false);
        var firstParagraph = ReadBody(document).Elements<Paragraph>().First();
        Assert.Equal(Owner, Assert.Single(firstParagraph.Descendants<InsertedRun>()).Author?.Value);
        Assert.Equal(Owner, Assert.Single(firstParagraph.Descendants<DeletedRun>()).Author?.Value);
        var storedComment = Assert.Single(ReadComments(document).Elements<Comment>());
        Assert.Equal(Owner, storedComment.Author?.Value);
        Assert.Equal(savedComment.Id, storedComment.Id?.Value);
    }

    [Fact]
    public async Task SavesAParagraphRangeAtomicallyAndReopensItsRevisions()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var original = Create("""
            <w:p><w:r><w:t>Start first</w:t></w:r></w:p>
            <w:p><w:r><w:t>second end</w:t></w:r></w:p>
            """);
        var (id, _) = await SeedAsync(fixture, original);
        var before = await ReadAsync(owner, id);
        var change = new { kind = "suggest", source = 0, start = 6, endSource = 1, end = 6, replacementParagraphs = new[] { "new" } };
        using var response = await PostAsync(owner, id, before, before.CsrfToken, change);
        var saved = await ReadResponseAsync(response);
        Assert.NotEqual(before.Version, saved.Version);
        Assert.Equal(4, saved.Revisions.Length);
        Assert.All(saved.Revisions, revision => Assert.Equal(Owner, revision.Author));
        using var stale = await PostAsync(owner, id, before, before.CsrfToken, change);
        await AssertErrorAsync(stale, HttpStatusCode.Conflict);
        var reopened = await ReadAsync(owner, id);
        Assert.Equal(saved.Version, reopened.Version);
        Assert.Equal(saved.Revisions, reopened.Revisions);

        while (reopened.Revisions.FirstOrDefault() is { } target)
        {
            using var decision = await PostAsync(owner, id, reopened, reopened.CsrfToken,
                new { kind = "accept", target.Source, target.Id, target.Start, target.Length });
            reopened = await ReadResponseAsync(decision);
        }
        Assert.Equal("Start new end", VisibleText(Assert.Single((await ReadAsync(owner, id)).Paragraphs)));
    }

    [Fact]
    public async Task ReviewSavesRequireWriteAccessAndAntiforgery()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var input = Create("""
            <w:p><w:ins w:id="1" w:author="Desktop Editor"><w:r><w:t>Proposed text</w:t></w:r></w:ins></w:p>
            """);
        var (id, download) = await SeedAsync(fixture, input);
        var head = Assert.Single(await fixture.Service.Provider.Documents.ListAsync(0, 100));
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(id,
            head.LifecycleGeneration, head.AuthorityGeneration, Actor(Owner), new(Reader, Reader, Reader), DocumentAccess.Read));

        using var reader = await fixture.SignInAsync(Reader, canCreate: false);
        var readerView = await ReadAsync(reader, id);
        Assert.False(readerView.CanEdit);
        Assert.False(readerView.CanReview);
        var revision = Assert.Single(readerView.Revisions);
        Assert.Equal("Proposed text", revision.Text);
        var action = new { kind = "accept", source = revision.Source, id = revision.Id };

        using var forbidden = await PostAsync(reader, id, readerView, readerView.CsrfToken, action);
        await AssertErrorAsync(forbidden, HttpStatusCode.Forbidden);
        var ownerView = await ReadAsync(owner, id);
        Assert.True(Assert.Single(ownerView.Revisions).CanReview);
        using var missing = await PostAsync(owner, id, ownerView, null, action);
        await AssertErrorAsync(missing, HttpStatusCode.BadRequest);
        using var invalid = await PostAsync(owner, id, ownerView, "invalid", action);
        await AssertErrorAsync(invalid, HttpStatusCode.BadRequest);
        using var otherUsersToken = await PostAsync(owner, id, ownerView, readerView.CsrfToken, action);
        await AssertErrorAsync(otherUsersToken, HttpStatusCode.BadRequest);

        Assert.Equal(ownerView.Version, (await ReadAsync(owner, id)).Version);
        Assert.Equal(input.ToArray(), await owner.GetByteArrayAsync(download));

        using var accepted = await PostAsync(owner, id, ownerView, ownerView.CsrfToken, action);
        var saved = await ReadResponseAsync(accepted);
        Assert.NotEqual(ownerView.Version, saved.Version);
        Assert.Empty(saved.Revisions);
        Assert.Equal("Proposed text", VisibleText(Assert.Single(saved.Paragraphs)));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ReviewSavesRejectPackagesWithSignatureOriginsOrEnforcedProtection(bool hasSignatureOrigin)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        const string protection = """<w:documentProtection w:edit="readOnly" w:enforcement="1"/>""";
        using var input = Create("""
            <w:p><w:ins w:id="1" w:author="Desktop Editor"><w:r><w:t>Proposed text</w:t></w:r></w:ins></w:p>
            """, hasSignatureOrigin ? null : protection, hasSignatureOrigin);
        var (id, download) = await SeedAsync(fixture, input);

        var before = await ReadAsync(owner, id);
        Assert.False(before.CanEdit);
        Assert.False(before.CanReview);
        var revision = Assert.Single(before.Revisions);
        Assert.False(revision.CanReview);
        using var rejected = await PostAsync(owner, id, before, before.CsrfToken,
            new { kind = "accept", source = revision.Source, id = revision.Id });
        await AssertErrorAsync(rejected, HttpStatusCode.UnprocessableEntity);
        Assert.Equal(before.Version, (await ReadAsync(owner, id)).Version);
        Assert.Equal(input.ToArray(), await owner.GetByteArrayAsync(download));
    }

    private static async Task<(Guid Id, string Download)> SeedAsync(BrowserEditorFixture fixture, MemoryStream source)
    {
        const string path = "/shared/Review.docx";
        var document = await fixture.Service.CreateAsync(path, source.ToArray(), Actor(Owner) with { CanCreate = true });
        Assert.NotNull(document);
        return (document.ResourceId, $"{path}?download=true");
    }

    private static async Task<ReviewView> ReadResponseAsync(HttpResponseMessage response)
    {
        var body = await response.Content.ReadAsStringAsync();
        Assert.True(response.StatusCode == HttpStatusCode.OK, $"Expected OK, received {response.StatusCode}: {body}");
        return Assert.IsType<ReviewView>(await response.Content.ReadFromJsonAsync<ReviewView>());
    }

    private static async Task<ReviewView> ReadAsync(HttpClient client, Guid id)
    {
        using var response = await client.GetAsync(ApiPath(id));
        return await ReadResponseAsync(response);
    }

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, Guid id, ReviewView view, string? token, object review)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, ApiPath(id))
        {
            Content = JsonContent.Create(new { version = view.Version, review }),
        };
        if (token is not null)
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, token);
        return await client.SendAsync(request);
    }

    private static async Task AssertErrorAsync(HttpResponseMessage response, HttpStatusCode expectedStatus)
    {
        var body = await response.Content.ReadAsStringAsync();
        Assert.True(response.StatusCode == expectedStatus, $"Expected {expectedStatus}, received {response.StatusCode}: {body}");
        Assert.False(string.IsNullOrWhiteSpace((await response.Content.ReadFromJsonAsync<ReviewError>())?.Error));
    }

    private static string ApiPath(Guid id) => $"/api/word/{id:D}";

    private static CellBridgeActor Actor(string subject) => new(new(subject, subject, subject));

    private sealed record ReviewView(string Version, bool CanEdit, bool CanReview, string CsrfToken, BrowserParagraph[] Paragraphs,
        BrowserRevision[] Revisions, BrowserComment[] Comments);

    private sealed record ReviewError(string Error);
}
