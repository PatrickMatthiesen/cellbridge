using System.Net;
using System.Net.Http.Json;
using System.Text.RegularExpressions;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace CellBridge.WebDemo.Tests;

public sealed class WordIntegrationTests
{
    private const string DocumentName = "Notes.docx";
    private const string Owner = "owner";
    private const string Reader = "reader";

    [Fact]
    public async Task LibraryLinksToTheAuthenticatedWordEditor()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await CreateDocumentAsync(owner);

        var library = await owner.GetStringAsync("/library");
        var link = Regex.Match(library, """<a\b[^>]*\shref="([^"]+)"[^>]*>\s*Edit in browser\s*</a>""");
        Assert.True(link.Success, "The library did not render an Edit in browser link.");
        var editorPath = WebUtility.HtmlDecode(link.Groups[1].Value);
        Assert.Equal($"/word/{id:D}", editorPath);

        using var editor = await owner.GetAsync(editorPath);
        Assert.Equal(HttpStatusCode.OK, editor.StatusCode);
        Assert.Equal("text/html", editor.Content.Headers.ContentType?.MediaType);
        Assert.Contains($"data-document-id=\"{id:D}\"", await editor.Content.ReadAsStringAsync());

        using var anonymous = fixture.CreateClient();
        using var challenge = await anonymous.GetAsync(editorPath);
        Assert.Equal(HttpStatusCode.Redirect, challenge.StatusCode);
        Assert.Equal($"/Account/Login?ReturnUrl={Uri.EscapeDataString(editorPath)}", challenge.Headers.Location?.PathAndQuery);
    }

    [Fact]
    public async Task TwoBrowserSavesPersistFormattedParagraphsAndRejectAStaleVersion()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await CreateDocumentAsync(owner);

        var blank = await ReadWordAsync(owner, id);
        Assert.Equal(DocumentName, blank.Name);
        Assert.True(blank.CanEdit);
        Assert.False(string.IsNullOrWhiteSpace(blank.Version));
        Assert.False(string.IsNullOrWhiteSpace(blank.CsrfToken));
        var firstParagraph = Assert.Single(blank.Paragraphs);
        Assert.Equal(0, firstParagraph.Source);
        Assert.Equal("normal", firstParagraph.Style);
        Assert.Equal("left", firstParagraph.Align);
        Assert.False(firstParagraph.ReadOnly);
        Assert.All(firstParagraph.Runs, run => Assert.Empty(run.Text));

        WordRun[] headingRuns = [new("Agenda ", Bold: true), new("draft", Italic: true, Underline: true, Strike: true)];
        var heading = firstParagraph with { Style = "heading1", Align = "center", Runs = headingRuns };
        var quote = new WordParagraph(null, "quote", "justify", [new("First discussion")], false);
        using var firstSave = await SaveAsync(owner, id, blank, blank.CsrfToken, heading, quote);
        var first = await ReadResponseAsync(firstSave);
        Assert.NotEqual(blank.Version, first.Version);
        Assert.Collection(first.Paragraphs,
            paragraph => AssertParagraph(paragraph, heading),
            paragraph => AssertParagraph(paragraph, quote with { Source = 1 }));

        var reopened = await ReadWordAsync(owner, id);
        Assert.Equal(first.Version, reopened.Version);
        Assert.Equal("First discussion", Assert.Single(reopened.Paragraphs[1].Runs).Text);
        var secondQuote = reopened.Paragraphs[1] with { Runs = [new("Follow-up discussion")] };
        using var secondSave = await SaveAsync(owner, id, reopened, reopened.CsrfToken, reopened.Paragraphs[0], secondQuote);
        var second = await ReadResponseAsync(secondSave);
        Assert.NotEqual(first.Version, second.Version);
        Assert.Collection(second.Paragraphs,
            paragraph => AssertParagraph(paragraph, heading),
            paragraph => AssertParagraph(paragraph, secondQuote));

        using var stale = await SaveAsync(owner, id, reopened, reopened.CsrfToken, reopened.Paragraphs);
        await AssertErrorAsync(stale, HttpStatusCode.Conflict);
        Assert.Equal(second.Version, (await ReadWordAsync(owner, id)).Version);

        var body = await DownloadBodyAsync(owner, download);
        Assert.Collection(body.Elements<Paragraph>(),
            paragraph =>
            {
                Assert.Equal("Heading1", paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value);
                Assert.Equal(JustificationValues.Center, paragraph.ParagraphProperties?.Justification?.Val?.Value);
                Assert.Collection(paragraph.Elements<Run>(),
                    run =>
                    {
                        Assert.Equal("Agenda ", run.InnerText);
                        Assert.True(run.RunProperties?.Bold is { } bold && bold.Val?.Value != false);
                    },
                    run =>
                    {
                        Assert.Equal("draft", run.InnerText);
                        Assert.True(run.RunProperties?.Italic is { } italic && italic.Val?.Value != false);
                        Assert.Equal(UnderlineValues.Single, run.RunProperties?.Underline?.Val?.Value);
                        Assert.True(run.RunProperties?.Strike is { } strike && strike.Val?.Value != false);
                    });
            },
            paragraph =>
            {
                Assert.Equal("Follow-up discussion", paragraph.InnerText);
                Assert.Equal("Quote", paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value);
                Assert.Equal(JustificationValues.Both, paragraph.ParagraphProperties?.Justification?.Val?.Value);
            });
        Assert.IsType<SectionProperties>(body.LastChild);
    }

    [Fact]
    public async Task BrowserSaveRequiresWriteAccessAndAnAntiforgeryToken()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await CreateDocumentAsync(owner);
        var head = Assert.Single(await fixture.Service.Provider.Documents.ListAsync(0, 100));
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(id,
            head.LifecycleGeneration, head.AuthorityGeneration, Actor(Owner), new(Reader, Reader, Reader), DocumentAccess.Read));

        using var reader = await fixture.SignInAsync(Reader, canCreate: false);
        var readerView = await ReadWordAsync(reader, id);
        Assert.False(readerView.CanEdit);
        var edit = Assert.Single(readerView.Paragraphs) with { Runs = [new("Rejected text")] };
        using var forbidden = await SaveAsync(reader, id, readerView, readerView.CsrfToken, edit);
        await AssertErrorAsync(forbidden, HttpStatusCode.Forbidden);

        var ownerView = await ReadWordAsync(owner, id);
        using var missingToken = await SaveAsync(owner, id, ownerView, null, edit);
        await AssertErrorAsync(missingToken, HttpStatusCode.BadRequest);
        using var invalidToken = await SaveAsync(owner, id, ownerView, "invalid", edit);
        await AssertErrorAsync(invalidToken, HttpStatusCode.BadRequest);

        Assert.Equal(ownerView.Version, (await ReadWordAsync(owner, id)).Version);
        Assert.Empty((await DownloadBodyAsync(owner, download)).InnerText);
    }

    [Fact]
    public async Task BrowserSaveRejectsAnExistingHostLockAndSucceedsAfterRelease()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await CreateDocumentAsync(owner);
        var blank = await ReadWordAsync(owner, id);
        var edit = Assert.Single(blank.Paragraphs) with { Runs = [new("Save after release")] };
        var locks = new SharedDocumentLocks(fixture.Service);
        const string existingLock = "existing editor lock";
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, existingLock, Actor(Owner))).Success);

        using var locked = await SaveAsync(owner, id, blank, blank.CsrfToken, edit);
        await AssertErrorAsync(locked, HttpStatusCode.Locked);
        Assert.Equal(blank.Version, (await ReadWordAsync(owner, id)).Version);
        Assert.Empty((await DownloadBodyAsync(owner, download)).InnerText);

        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Release, existingLock, Actor(Owner))).Success);
        using var saved = await SaveAsync(owner, id, blank, blank.CsrfToken, edit);
        AssertParagraph(Assert.Single((await ReadResponseAsync(saved)).Paragraphs), edit);
        Assert.Equal("Save after release", (await DownloadBodyAsync(owner, download)).InnerText);
    }

    private static Task<(Guid Id, string Download)> CreateDocumentAsync(HttpClient client) =>
        BrowserEditorFixture.CreateDocumentAsync(client, DocumentName, "docx");

    private static string ApiPath(Guid id) => $"/api/word/{id:D}";

    private static CellBridgeActor Actor(string subject) => new(new(subject, subject, subject));

    private static async Task<WordView> ReadWordAsync(HttpClient client, Guid id)
    {
        using var response = await client.GetAsync(ApiPath(id));
        return await ReadResponseAsync(response);
    }

    private static async Task<WordView> ReadResponseAsync(HttpResponseMessage response)
    {
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        return Assert.IsType<WordView>(await response.Content.ReadFromJsonAsync<WordView>());
    }

    private static async Task AssertErrorAsync(HttpResponseMessage response, HttpStatusCode expectedStatus)
    {
        Assert.Equal(expectedStatus, response.StatusCode);
        var error = Assert.IsType<WordError>(await response.Content.ReadFromJsonAsync<WordError>());
        Assert.False(string.IsNullOrWhiteSpace(error.Error));
    }

    private static async Task<HttpResponseMessage> SaveAsync(HttpClient client, Guid id, WordView document,
        string? token, params WordParagraph[] paragraphs)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, ApiPath(id))
        {
            Content = JsonContent.Create(new { version = document.Version, paragraphs }),
        };
        if (token is not null)
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, token);
        return await client.SendAsync(request);
    }

    private static void AssertParagraph(WordParagraph actual, WordParagraph expected)
    {
        Assert.Equal(expected.Source, actual.Source);
        Assert.Equal(expected.Style, actual.Style);
        Assert.Equal(expected.Align, actual.Align);
        Assert.Equal(expected.ReadOnly, actual.ReadOnly);
        Assert.Equal(expected.Runs, actual.Runs);
    }

    private static async Task<Body> DownloadBodyAsync(HttpClient client, string path)
    {
        using var response = await client.GetAsync(path);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal("attachment", response.Content.Headers.ContentDisposition?.DispositionType);
        using var stream = new MemoryStream(await response.Content.ReadAsByteArrayAsync());
        using var document = WordprocessingDocument.Open(stream, isEditable: false);
        var body = Assert.IsType<Body>(document.MainDocumentPart?.Document?.Body);
        return (Body)body.CloneNode(deep: true);
    }

    private sealed record WordView(string Name, string Version, bool CanEdit, WordParagraph[] Paragraphs, string CsrfToken);
    private sealed record WordParagraph(int? Source, string Style, string Align, WordRun[] Runs, bool ReadOnly);
    private sealed record WordRun(string Text, bool Bold = false, bool Italic = false, bool Underline = false, bool Strike = false);
    private sealed record WordError(string Error);
}
