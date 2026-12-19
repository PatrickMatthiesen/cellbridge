using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Client;
using CellBridge.Client.Excel;
using CellBridge.Client.Word;
using CellBridge.FssHttp;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserCoauthorTests
{
    private const string DocumentName = "Coauthor.docx";
    private const string Owner = "owner";
    private const string Browser = "browser-writer";
    private const string Office = "office-writer";
    private const string Origin = "https://localhost";
    private const DocumentAccess ReadWrite = DocumentAccess.Read | DocumentAccess.Write;

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task RepeatedBrowserSavesPreserveTheOfficeWriterWithoutStartingATransition(bool enableOfficeRealTime)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync(enableOfficeRealTime: enableOfficeRealTime);
        using var owner = await fixture.SignInAsync(Owner);
        using var browser = await fixture.SignInAsync(Browser, canCreate: false);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, DocumentName, "docx");
        await SetAccessAsync(fixture, id, Browser, ReadWrite);
        await SetAccessAsync(fixture, id, Office, ReadWrite);
        var initial = await ReadControlAsync(fixture, id);
        var saveCount = CoordinationState.MaxCoauthorSessionParticipants + 2;
        const string officeText = "Paragraph from Office";

        await using (var session = await OpenOfficeAsync(fixture, download, enableRealTime: true))
        {
            await AssertOnlyOfficeWriterAsync(fixture, id, session.ClientId);
            var word = new WordDocumentSession(session);
            var view = await ReadWordAsync(browser, id);

            for (var save = 1; save <= saveCount; save++)
            {
                using var response = await SaveAsync(browser, id, view, $"Browser save {save}");
                var accepted = await ReadWordAsync(response);
                Assert.NotEqual(view.Version, accepted.Version);
                Assert.Equal($"Browser save {save}", ParagraphText(accepted.Paragraphs[0]));
                view = accepted;
                await AssertOnlyOfficeWriterAsync(fixture, id, session.ClientId);
                if (enableOfficeRealTime)
                    await AssertPersistedContentHintAsync(session);

                if (save == saveCount / 2)
                {
                    await word.SyncAsync();
                    Assert.Equal($"Browser save {save}", Assert.Single(word.ReadParagraphs()).Text);
                    var officeSave = await word.ApplyAsync(new WordAppendParagraph(officeText), word.Revision);
                    Assert.Equal(OfficeWriteStatus.Success, officeSave.Status);

                    using var stale = await SaveAsync(browser, id, view, "Stale after Office save");
                    Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
                    view = await ReadWordAsync(browser, id);
                    Assert.Equal(officeText, ParagraphText(view.Paragraphs[1]));
                }
            }

            var finalText = $"Browser save {saveCount}";
            Assert.Equal(new[] { finalText, officeText }, view.Paragraphs.Select(ParagraphText));
            var synced = await session.SyncAsync();
            var downloaded = await DownloadAsync(owner, download);
            Assert.Equal(downloaded, synced.Package);
            Assert.Equal(new[] { finalText, officeText }, ReadParagraphs(downloaded));
            await AssertOnlyOfficeWriterAsync(fixture, id, session.ClientId);
            Assert.Equal(initial.Head.ContentVersion + (uint)saveCount + 1,
                (await ReadControlAsync(fixture, id)).Head.ContentVersion);
        }

        var closed = await ReadControlAsync(fixture, id);
        Assert.Empty(closed.Editors);
        Assert.Empty(closed.Coordination.SchemaOwners);
        Assert.Empty(closed.Coordination.CoauthorClients);
    }

    [Theory]
    [InlineData("xlsx", "workbooks")]
    [InlineData("pptx", "slides")]
    public async Task BrowserSavesOtherOfficeFormatsWithExistingVersionAndAntiforgeryChecks(string type, string route)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"Coauthor.{type}", type);
        await SetAccessAsync(fixture, id, Office, ReadWrite);
        await using var session = await OpenOfficeAsync(fixture, download);
        var path = $"/api/{route}/{id:D}";
        var view = Assert.IsType<EditView>(await owner.GetFromJsonAsync<EditView>(path));
        const string text = "Browser edit with Office open";
        object changes = type == "xlsx"
            ? new[] { new { sheet = "Sheet1", address = "A1", value = text } }
            : new[] { new { slide = 0, shape = -1, paragraph = 0, text } };
        var edit = new { version = view.Version, changes };

        using var missingToken = await PostAsync(owner, path, edit, null);
        Assert.Equal(HttpStatusCode.BadRequest, missingToken.StatusCode);

        using var saved = await PostAsync(owner, path, edit, view.CsrfToken);
        Assert.Equal(HttpStatusCode.OK, saved.StatusCode);
        var accepted = Assert.IsType<EditView>(await saved.Content.ReadFromJsonAsync<EditView>());
        Assert.NotEqual(view.Version, accepted.Version);

        using var stale = await PostAsync(owner, path, edit, view.CsrfToken);
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        Assert.Equal(accepted.Version, (await owner.GetFromJsonAsync<EditView>(path))?.Version);
        var downloaded = await DownloadAsync(owner, download);
        Assert.Equal(downloaded, (await session.SyncAsync()).Package);
        await AssertOnlyOfficeWriterAsync(fixture, id, session.ClientId);

        if (type == "xlsx")
        {
            var sheet = Assert.Single(ExcelWorkbook.ListSheets(downloaded));
            Assert.Equal(text, Assert.Single(ExcelWorkbook.ReadRange(downloaded, sheet.SheetId, "A1")).Value.RawValue);
        }
        else
        {
            using var file = PresentationDocument.Open(new MemoryStream(downloaded), isEditable: false);
            Assert.Contains(text, SlidesTestDeck.TextOf(Assert.Single(SlidesTestDeck.OrderedSlides(file))));
        }
    }

    [Fact]
    public async Task ConcurrentBrowserSavesFromTheSameVersionPublishExactlyOneEdit()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var browser = await fixture.SignInAsync(Browser, canCreate: false);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, DocumentName, "docx");
        await SetAccessAsync(fixture, id, Browser, ReadWrite);
        await SetAccessAsync(fixture, id, Office, ReadWrite);
        await using var session = await OpenOfficeAsync(fixture, download);

        var initial = await ReadControlAsync(fixture, id);
        var ownerView = await ReadWordAsync(owner, id);
        var browserView = await ReadWordAsync(browser, id);
        Assert.Equal(ownerView.Version, browserView.Version);

        const string ownerText = "Owner edit";
        const string browserText = "Browser edit";
        var start = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var first = SaveAfterStartAsync(owner, ownerView, ownerText);
        var second = SaveAfterStartAsync(browser, browserView, browserText);
        start.SetResult();
        await Task.WhenAll(first, second);
        using var ownerSave = await first;
        using var browserSave = await second;
        var saves = new[] { (Response: ownerSave, Text: ownerText), (Response: browserSave, Text: browserText) };
        var winner = Assert.Single(saves, save => save.Response.StatusCode == HttpStatusCode.OK);
        Assert.Single(saves, save => save.Response.StatusCode == HttpStatusCode.Conflict);

        var accepted = await ReadWordAsync(winner.Response);
        Assert.NotEqual(ownerView.Version, accepted.Version);
        Assert.Equal(winner.Text, ParagraphText(Assert.Single(accepted.Paragraphs)));
        Assert.Equal(accepted.Version, (await ReadWordAsync(owner, id)).Version);
        Assert.Equal(initial.Head.ContentVersion + 1, (await ReadControlAsync(fixture, id)).Head.ContentVersion);
        var downloaded = await DownloadAsync(owner, download);
        Assert.Equal(winner.Text, Assert.Single(ReadParagraphs(downloaded)));
        Assert.Equal(downloaded, (await session.SyncAsync()).Package);
        await AssertOnlyOfficeWriterAsync(fixture, id, session.ClientId);

        async Task<HttpResponseMessage> SaveAfterStartAsync(HttpClient client, WordView view, string text)
        {
            await start.Task;
            return await SaveAsync(client, id, view, text);
        }
    }

    [Fact]
    public async Task BrowserSaveRejectsAnOfficeExclusiveLockAndCanRetryAfterRelease()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, DocumentName, "docx");
        await SetAccessAsync(fixture, id, Office, ReadWrite);
        var initial = await DownloadAsync(owner, download);
        var view = await ReadWordAsync(owner, id);
        var transport = OfficeTransport(fixture);
        var lockId = Guid.NewGuid().ToString("D");
        var clientId = Guid.NewGuid().ToString("D");
        const string text = "Save after exclusive lock release";

        await SetLockAsync("GetLock");
        try
        {
            using var locked = await SaveAsync(owner, id, view, text);
            Assert.Equal(HttpStatusCode.Locked, locked.StatusCode);
            Assert.Equal(view.Version, (await ReadWordAsync(owner, id)).Version);
            Assert.Equal(initial, await DownloadAsync(owner, download));
        }
        finally
        {
            await SetLockAsync("ReleaseLock");
        }

        using var saved = await SaveAsync(owner, id, view, text);
        var accepted = await ReadWordAsync(saved);
        Assert.NotEqual(view.Version, accepted.Version);
        Assert.Equal(text, Assert.Single(ReadParagraphs(await DownloadAsync(owner, download))));

        async Task SetLockAsync(string operation)
        {
            var result = await transport.ExecuteAsync(new()
            {
                Requests =
                {
                    new FssHttpRequest
                    {
                        Url = DocumentUri(download).AbsoluteUri,
                        UseResourceId = true,
                        ResourceId = id.ToString("D"),
                        RequestToken = 1,
                        SubRequests =
                        {
                            new FssHttpSubRequest
                            {
                                Type = SubRequestType.ExclusiveLock,
                                SubRequestToken = 1,
                                SubRequestDataAttributes =
                                {
                                    ["ExclusiveLockRequestType"] = operation,
                                    ["ExclusiveLockID"] = lockId,
                                    ["ClientID"] = clientId,
                                    ["Timeout"] = "3600",
                                },
                            },
                        },
                    },
                },
            });
            Assert.Equal("Success", Assert.Single(Assert.Single(result.Response.Responses).SubResponses).ErrorCode);
        }
    }

    [Fact]
    public async Task RevokedBrowserWriterCannotSaveAnAlreadyOpenedVersion()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var browser = await fixture.SignInAsync(Browser, canCreate: false);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, DocumentName, "docx");
        await SetAccessAsync(fixture, id, Browser, ReadWrite);
        await SetAccessAsync(fixture, id, Office, ReadWrite);
        await using var session = await OpenOfficeAsync(fixture, download);

        var initial = await ReadWordAsync(browser, id);
        using var saved = await SaveAsync(browser, id, initial, "Allowed edit");
        var view = await ReadWordAsync(saved);
        var before = await DownloadAsync(owner, download);
        Assert.True(view.CanEdit);
        await SetAccessAsync(fixture, id, Browser, DocumentAccess.Read);

        using var denied = await SaveAsync(browser, id, view, "Denied edit");
        Assert.Equal(HttpStatusCode.Forbidden, denied.StatusCode);
        var readOnly = await ReadWordAsync(browser, id);
        Assert.False(readOnly.CanEdit);
        Assert.Equal(view.Version, readOnly.Version);
        Assert.Equal(before, await DownloadAsync(owner, download));
        Assert.Equal(before, (await session.SyncAsync()).Package);
        await AssertOnlyOfficeWriterAsync(fixture, id, session.ClientId);
    }

    private static Uri DocumentUri(string download) => new(Origin + download.Split('?')[0]);

    private static InProcessCellBridgeTransport OfficeTransport(BrowserEditorFixture fixture) =>
        new(new CellBridgeRequestProcessor(fixture.Service), Origin, Actor(Office));

    private static Task<CellBridgeDocumentSession> OpenOfficeAsync(BrowserEditorFixture fixture, string download,
        bool enableRealTime = false) =>
        CellBridgeDocumentSession.OpenAsync(fixture.CreateTransport(Actor(Office)), DocumentUri(download), new()
        {
            Mode = CellBridgeDocumentSessionMode.EagerWriter,
            EnableRealTime = enableRealTime,
            AutomaticallyRenewParticipation = false,
        });

    private static CellBridgeActor Actor(string subject) => new(new(subject, subject, subject));

    private static async Task SetAccessAsync(BrowserEditorFixture fixture, Guid id, string subject, DocumentAccess access)
    {
        var head = (await ReadControlAsync(fixture, id)).Head;
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(id,
            head.LifecycleGeneration, head.AuthorityGeneration, Actor(Owner), Actor(subject).Identity, access));
    }

    private static async Task<DocumentControlRead> ReadControlAsync(BrowserEditorFixture fixture, Guid id) =>
        Assert.IsType<DocumentControlRead>(await fixture.Service.Provider.Documents.ReadControlAsync(id));

    private static async Task AssertOnlyOfficeWriterAsync(BrowserEditorFixture fixture, Guid id, Guid clientId)
    {
        var control = await ReadControlAsync(fixture, id);
        var editor = Assert.Single(control.Editors);
        Assert.Equal(Office, editor.Owner?.Subject);
        Assert.Equal(clientId, editor.ClientId);
        Assert.True(editor.AsEditor);
        var schemaOwner = Assert.Single(control.Coordination.SchemaOwners);
        Assert.Equal(Office, schemaOwner.OwnerSubject);
        Assert.Equal(clientId, Guid.Parse(schemaOwner.Client!));
        Assert.Equal(clientId, Guid.Parse(Assert.Single(control.Coordination.CoauthorClients)));
        Assert.False(control.Coordination.CoauthorTransitionPending);
        Assert.Null(control.Coordination.HostLock);
    }

    private static async Task AssertPersistedContentHintAsync(CellBridgeDocumentSession session)
    {
        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(5));
        await foreach (var notification in session.ReadNotificationsAsync(deadline.Token))
        {
            using var message = JsonDocument.Parse(notification);
            if (message.RootElement.GetProperty("M").GetString() != "updateNotification") continue;
            var arguments = message.RootElement.GetProperty("A");
            if (arguments[0].GetInt32() != 14) continue;

            using var payload = JsonDocument.Parse(arguments[1].GetString()!);
            Assert.Equal("PersistedContentUpdate",
                Assert.Single(payload.RootElement.GetProperty("etts").EnumerateArray()).GetString());
            return;
        }

        Assert.Fail("RTC closed before the persisted content hint arrived.");
    }

    private static async Task<WordView> ReadWordAsync(HttpClient client, Guid id)
    {
        using var response = await client.GetAsync($"/api/word/{id:D}");
        return await ReadWordAsync(response);
    }

    private static async Task<WordView> ReadWordAsync(HttpResponseMessage response)
    {
        Assert.True(response.StatusCode == HttpStatusCode.OK,
            $"Expected a successful Word response. Received {(int)response.StatusCode}: {await response.Content.ReadAsStringAsync()}");
        return Assert.IsType<WordView>(await response.Content.ReadFromJsonAsync<WordView>());
    }

    private static Task<HttpResponseMessage> SaveAsync(HttpClient client, Guid id, WordView view, string text)
    {
        var paragraphs = view.Paragraphs.ToArray();
        paragraphs[0] = paragraphs[0] with { Runs = [new WordRun(text)] };
        return PostAsync(client, $"/api/word/{id:D}", new { version = view.Version, paragraphs }, view.CsrfToken);
    }

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, string path, object edit, string? csrfToken)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path)
        {
            Content = JsonContent.Create(edit),
        };
        if (csrfToken is not null)
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, csrfToken);
        return await client.SendAsync(request);
    }

    private static async Task<byte[]> DownloadAsync(HttpClient client, string path)
    {
        using var response = await client.GetAsync(path);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal("attachment", response.Content.Headers.ContentDisposition?.DispositionType);
        return await response.Content.ReadAsByteArrayAsync();
    }

    private static string[] ReadParagraphs(byte[] package)
    {
        using var document = WordprocessingDocument.Open(new MemoryStream(package), isEditable: false);
        var body = Assert.IsType<Body>(document.MainDocumentPart?.Document?.Body);
        return body.Elements<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray();
    }

    private static string ParagraphText(WordParagraph paragraph) => string.Concat(paragraph.Runs.Select(run => run.Text));

    private sealed record EditView(string Version, string CsrfToken);
    private sealed record WordView(string Version, bool CanEdit, string CsrfToken, WordParagraph[] Paragraphs);
    private sealed record WordParagraph(int? Source, string Style, string Align, WordRun[] Runs, bool ReadOnly);
    private sealed record WordRun(string Text, bool Bold = false, bool Italic = false, bool Underline = false, bool Strike = false);
}
