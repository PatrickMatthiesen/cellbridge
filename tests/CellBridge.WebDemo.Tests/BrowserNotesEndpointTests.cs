using System.Net;
using System.Net.Http.Json;
using System.Text;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Editors.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.WebDemo;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserNotesEndpointTests
{
    private static readonly CellBridgeActor Owner = new(new("notes-owner", "notes-owner", "Notes Owner"), CanCreate: true);
    private static readonly SubjectIdentity Commenter = new("notes-commenter", "notes-commenter", "Notes Commenter");
    private static readonly SubjectIdentity Reader = new("notes-reader", "notes-reader", "Notes Reader");
    private static readonly SubjectIdentity Outsider = new("notes-outsider", "notes-outsider", "Notes Outsider");

    [Theory]
    [InlineData("")]
    [InlineData("/versions/1")]
    public async Task RevocationDuringBodyReadWithholdsNoteText(string suffix)
    {
        var store = new NoteContentStore();
        var service = new CellBridgeDocumentService(new(new InMemoryDocumentRepository(store), store));
        await using var fixture = await StartAsync(services => services.AddSingleton(service));
        using var reader = await fixture.SignInAsync(Reader.Subject, canCreate: false);
        var head = (await service.CreateAsync("/shared/Private.md", "saved note text"u8.ToArray(), Owner))!;
        await GrantAsync(DocumentAccess.Read);
        store.OnRead = () => GrantAsync(DocumentAccess.None);
        using var response = await reader.GetAsync(Api(head.ResourceId) + suffix);
        Assert.Null(store.OnRead);
        Assert.Equal(HttpStatusCode.Forbidden, response.StatusCode);
        Assert.DoesNotContain("saved note text", await response.Content.ReadAsStringAsync());

        async Task GrantAsync(DocumentAccess access)
        {
            var current = await service.GetDocumentMetadataAsync(head.ResourceId, Owner);
            Assert.Equal(DocumentSharingUpdateStatus.Applied, await service.SetRecipientGrantAsync(head.ResourceId,
                current.LifecycleGeneration, current.AuthorityGeneration, Owner, Reader, access));
        }
    }

    private sealed class NoteContentStore : IContentStore
    {
        private readonly InMemoryContentStore inner = new();
        public Func<Task>? OnRead { get; set; }
        public bool Durable => false;
        public bool Shared => false;
        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken ct = default) =>
            inner.WriteAsync(source, ct);
        public async ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken ct = default)
        {
            if (OnRead is { } callback)
            {
                OnRead = null;
                await callback();
            }
            return await inner.OpenReadAsync(handle, ct);
        }
    }

    [Fact]
    public async Task MapsAuthorizedPageAndReadOnlyHistoryUnderHostRouteGroup()
    {
        await using var fixture = await StartAsync();
        var head = (await fixture.Service.CreateAsync("/Welcome.MD", "# Café\r\n"u8.ToArray(), Owner))!;
        using var owner = await fixture.SignInAsync(Owner.Identity.Subject);
        using var reader = await fixture.SignInAsync("notes-reader", canCreate: false);
        using var outsider = await fixture.SignInAsync("notes-outsider");
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(head.ResourceId,
            head.LifecycleGeneration, head.AuthorityGeneration, Owner, new("notes-reader", "notes-reader", "Reader"),
            DocumentAccess.Read));

        var page = $"/workspace/notes/{head.ResourceId:D}";
        var api = Api(head.ResourceId);
        using var html = await reader.GetAsync(page + "?returnUrl=%2Fworkspace%2Flibrary");
        Assert.Equal(HttpStatusCode.OK, html.StatusCode);
        Assert.Contains("default-src 'none'", Assert.Single(html.Headers.GetValues("Content-Security-Policy")));
        var markup = await html.Content.ReadAsStringAsync();
        Assert.Contains($"data-notes-api=\"{api}\"", markup);
        Assert.Contains("/workspace/_cellbridge/notes/", markup);
        Assert.Contains("data-notes-change-feed=\"false\"", markup);
        Assert.Contains("data-discussion-url=\"\"", markup);
        Assert.Contains("href=\"/workspace/library\"", markup);
        using var disabled = await reader.PostAsJsonAsync(api + "/discussions", new { action = "read" });
        Assert.Equal(HttpStatusCode.NotFound, disabled.StatusCode);

        using var response = await reader.GetAsync(api);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.True(response.Headers.CacheControl!.NoStore);
        var visible = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.Equal("markdown", visible.GetProperty("format").GetString());
        Assert.Equal("# Café\r\n", visible.GetProperty("text").GetString());
        Assert.False(visible.GetProperty("canWrite").GetBoolean());
        Assert.Equal(JsonValueKind.Null, visible.GetProperty("csrfToken").ValueKind);

        var editable = await owner.GetFromJsonAsync<JsonElement>(api);
        Assert.True(editable.GetProperty("canWrite").GetBoolean());
        Assert.False(string.IsNullOrEmpty(editable.GetProperty("csrfToken").GetString()));
        var history = await reader.GetFromJsonAsync<JsonElement>(api + "/versions");
        var revision = Assert.Single(history.GetProperty("items").EnumerateArray()).GetProperty("revision").GetString();
        var past = await reader.GetFromJsonAsync<JsonElement>($"{api}/versions/{revision}");
        Assert.Equal(visible.GetProperty("text").GetString(), past.GetProperty("text").GetString());
        Assert.False(past.GetProperty("canWrite").GetBoolean());

        foreach (var path in new[] { page, api, api + "/versions", $"{api}/versions/{revision}" })
        {
            using var denied = await outsider.GetAsync(path);
            Assert.Equal(HttpStatusCode.Forbidden, denied.StatusCode);
        }
        using var deniedSave = await SendAsync(reader, api, Command(editable, "New text"), null);
        Assert.Equal(HttpStatusCode.Forbidden, deniedSave.StatusCode);
        using var deniedRestore = await SendAsync(reader, $"{api}/versions/{revision}/restore", Command(editable, null), null);
        Assert.Equal(HttpStatusCode.Forbidden, deniedRestore.StatusCode);
    }

    [Fact]
    public async Task DraftKeyMatchesTheNotesMountAndCurrentRevisionWithoutSaving()
    {
        await using var fixture = await StartAsync();
        var head = (await fixture.Service.CreateAsync("/Draft.md", "Original"u8.ToArray(), Owner))!;
        using var owner = await fixture.SignInAsync(Owner.Identity.Subject);
        var api = Api(head.ResourceId);
        var initial = await owner.GetFromJsonAsync<JsonElement>(api);
        var scope = initial.GetProperty("draftScope").GetString();
        var token = initial.GetProperty("csrfToken").GetString();
        var keyPath = api + "/draft-key";
        using var issued = await SendAsync(owner, keyPath, new { scope }, token);
        Assert.Equal(HttpStatusCode.OK, issued.StatusCode);
        Assert.True(issued.Headers.CacheControl!.NoStore);
        var key = await issued.Content.ReadFromJsonAsync<JsonElement>();
        var envelope = key.GetProperty("envelope").GetString();
        Assert.Equal("1", key.GetProperty("version").GetString());
        Assert.Equal(initial.GetProperty("revision").GetString(),
            (await owner.GetFromJsonAsync<JsonElement>(api)).GetProperty("revision").GetString());

        using var wrongMount = await SendAsync(owner, $"/api/notes/{head.ResourceId:D}/draft-key", new { scope, envelope }, token);
        Assert.Equal(HttpStatusCode.Conflict, wrongMount.StatusCode);
        using var written = await SendAsync(owner, api, Command(initial, "Newer saved text"), token);
        Assert.Equal(HttpStatusCode.OK, written.StatusCode);
        using var reopened = await SendAsync(owner, keyPath, new { scope, envelope }, token);
        Assert.Equal(HttpStatusCode.OK, reopened.StatusCode);
        var unsealed = await reopened.Content.ReadFromJsonAsync<JsonElement>();
        Assert.Equal("2", unsealed.GetProperty("version").GetString());
        Assert.Equal(key.GetProperty("key").GetString(), unsealed.GetProperty("key").GetString());

        using var stale = await SendAsync(owner, api, Command(initial, "Recovered"), token);
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        Assert.Equal("Newer saved text", (await owner.GetFromJsonAsync<JsonElement>(api)).GetProperty("text").GetString());

        using var oversized = await SendAsync(owner, keyPath, new { scope, envelope = new string('x', 2048) }, token);
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, oversized.StatusCode);
        using var invalidCommand = await SendAsync(owner, keyPath, new { scope, text = "Must stay in the browser" }, token);
        Assert.Equal(HttpStatusCode.BadRequest, invalidCommand.StatusCode);
    }

    [Theory]
    [InlineData("MD")]
    [InlineData("txt")]
    public async Task OptionalDiscussionsValidateSavedLinesWithoutGrantingWriteAccess(string extension)
    {
        using var directory = new ReviewTestDirectory();
        await using var fixture = await StartAsync(services =>
        {
            services.AddSingleton(new DiscussionStorageDirectory(directory.Root, directory.WebRoot));
            services.AddSingleton<IDataProtectionProvider>(new EphemeralDataProtectionProvider());
            services.AddCellBridgeEditorDiscussions<FileEditorDiscussionStore>();
            services.AddSingleton<IEditorDiscussionDirectory, NotesDiscussionDirectory>();
            services.AddSingleton<IEditorDiscussionReaderPolicy, NotesReaderPolicy>();
        });
        const string text = "one\r\ntwo\rthree\n";
        var head = (await fixture.Service.CreateAsync($"/Plan.{extension}", Encoding.UTF8.GetBytes(text), Owner))!;
        var inboxHead = (await fixture.Service.CreateAsync("/Inbox.txt", [], Owner))!;
        var word = (await fixture.Service.CreateAsync("/Meeting.docx", OfficeDocumentTemplates.CreateWordDocument(), Owner))!;
        await GrantAsync(head.ResourceId, Commenter, DocumentAccess.Read);
        await GrantAsync(head.ResourceId, Reader, DocumentAccess.Read);
        await GrantAsync(inboxHead.ResourceId, Commenter, DocumentAccess.Read);
        await GrantAsync(word.ResourceId, Commenter, DocumentAccess.Read);
        using var owner = await fixture.SignInAsync(Owner.Identity.Subject);
        using var commenter = await fixture.SignInAsync(Commenter.Subject, canCreate: false);
        using var reader = await fixture.SignInAsync(Reader.Subject, canCreate: false);
        using var outsider = await fixture.SignInAsync(Outsider.Subject);
        var api = Api(head.ResourceId);
        Assert.Contains($"data-discussion-url=\"{api}/discussions\"", await commenter.GetStringAsync($"/workspace/notes/{head.ResourceId:D}"));

        var note = await owner.GetFromJsonAsync<JsonElement>(api);
        var commentView = await commenter.GetFromJsonAsync<JsonElement>(api);
        var readerView = await reader.GetFromJsonAsync<JsonElement>(api);
        var token = note.GetProperty("csrfToken").GetString();
        var commentToken = commentView.GetProperty("csrfToken").GetString();
        var readerToken = readerView.GetProperty("csrfToken").GetString();
        var documentVersion = note.GetProperty("discussionVersion").GetString();
        Assert.False(commentView.GetProperty("canWrite").GetBoolean());
        Assert.False(string.IsNullOrEmpty(commentToken));

        using var missingToken = await SendAsync(owner, api + "/discussions", new { action = "read" }, null);
        Assert.Equal(HttpStatusCode.BadRequest, missingToken.StatusCode);
        var outsiderToken = await BrowserEditorFixture.ReadLibraryCsrfTokenAsync(outsider);
        await DiscussAsync(outsider, api, outsiderToken, new { action = "read" }, HttpStatusCode.Forbidden);
        await DiscussAsync(outsider, api, outsiderToken, new { action = "inbox" }, HttpStatusCode.Forbidden);
        var display = await DiscussAsync(owner, api, token, new { action = "read" });
        Assert.Equal(documentVersion, display.GetProperty("documentVersion").GetString());
        var recipients = display.GetProperty("recipients").EnumerateArray().ToArray();
        Assert.Equal(2, recipients.Length);
        Assert.DoesNotContain(recipients, person => person.GetProperty("name").GetString() == Outsider.DisplayName);
        var chosen = recipients.Single(person => person.GetProperty("name").GetString() == Commenter.DisplayName)
            .GetProperty("id").GetString()!;
        Assert.False((await DiscussAsync(reader, api, readerToken, new { action = "read" })).GetProperty("canPost").GetBoolean());
        var post = new { action = "create", version = 0, documentVersion, anchor = new { line = 2, endLine = 4 }, text = "Check these lines" };
        await DiscussAsync(reader, api, readerToken, post, HttpStatusCode.Forbidden);
        await DiscussAsync(owner, api, token, post with { anchor = new { line = 2, endLine = 5 } }, HttpStatusCode.UnprocessableEntity);
        await DiscussAsync(owner, api, token, new { post.action, post.version, post.documentVersion,
            anchor = new { line = 2, paragraph = 0 }, post.text }, HttpStatusCode.UnprocessableEntity);
        await DiscussAsync(owner, api, token, post with { action = "propose" }, HttpStatusCode.BadRequest);

        var created = await DiscussAsync(owner, api, token, new { post.action, post.version, post.documentVersion, post.anchor,
            post.text, assignee = chosen, mentions = new[] { chosen } });
        var thread = created.GetProperty("thread").GetGuid();
        var beforeSave = await DiscussAsync(commenter, api, commentToken, new { action = "read" });
        Assert.True(beforeSave.GetProperty("canPost").GetBoolean());
        Assert.False(beforeSave.GetProperty("canWrite").GetBoolean());
        var anchor = Assert.Single(beforeSave.GetProperty("threads").EnumerateArray()).GetProperty("anchor");
        Assert.Equal(2, anchor.GetProperty("line").GetInt32());
        Assert.Equal(4, anchor.GetProperty("endLine").GetInt32());
        Assert.Equal("1", anchor.GetProperty("revision").GetString());

        var wordApi = $"/api/word/{word.ResourceId:D}";
        var wordView = await owner.GetFromJsonAsync<JsonElement>(wordApi);
        await DiscussAsync(owner, wordApi, token, new { action = "create", version = 0,
            documentVersion = wordView.GetProperty("version").GetString(), anchor = new { paragraph = 0 }, text = "Office thread",
            mentions = new[] { chosen } });
        var inboxApi = Api(inboxHead.ResourceId);
        var inbox = await DiscussAsync(commenter, inboxApi, commentToken, new { action = "inbox" });
        Assert.Equal(2, inbox.GetProperty("unread").GetInt32());
        var notices = inbox.GetProperty("notices").EnumerateArray().ToArray();
        Assert.All(notices, notice =>
        {
            Assert.Equal($"/workspace/notes/{head.ResourceId:D}?discussion={thread:D}", notice.GetProperty("url").GetString());
            Assert.Equal(api + "/discussions", notice.GetProperty("api").GetString());
        });
        using var absentOfficeRoute = await commenter.PostAsJsonAsync($"/workspace/api/word/{word.ResourceId:D}/discussions",
            new { action = "inbox" });
        Assert.Equal(HttpStatusCode.NotFound, absentOfficeRoute.StatusCode);
        var wordInbox = await DiscussAsync(commenter, wordApi, commentToken, new { action = "inbox" });
        var urls = wordInbox.GetProperty("notices").EnumerateArray().Select(notice => notice.GetProperty("url").GetString()).ToArray();
        Assert.Equal(3, wordInbox.GetProperty("unread").GetInt32());
        Assert.Equal(2, urls.Count(url => url == $"/notes/{head.ResourceId:D}?discussion={thread:D}"));
        Assert.Contains(urls, url => url!.StartsWith($"/word/{word.ResourceId:D}?discussion=", StringComparison.Ordinal));
        await DiscussAsync(commenter, api, commentToken, new { action = "readNotice", notice = notices[0].GetProperty("id").GetGuid() },
            HttpStatusCode.NoContent);

        var reply = new { action = "reply", version = 2, thread, text = "Reviewed" };
        await DiscussAsync(commenter, api, commentToken, reply);
        await DiscussAsync(commenter, api, commentToken, reply, HttpStatusCode.Conflict);
        Assert.Equal(text, (await owner.GetFromJsonAsync<JsonElement>(api)).GetProperty("text").GetString());
        using var saved = await SendAsync(owner, api, Command(note, "Only one line"), token);
        Assert.Equal(HttpStatusCode.OK, saved.StatusCode);
        var updated = await saved.Content.ReadFromJsonAsync<JsonElement>();
        Assert.NotEqual(documentVersion, updated.GetProperty("discussionVersion").GetString());
        await DiscussAsync(owner, api, token, post with { version = 3 }, HttpStatusCode.Conflict);
        var afterSave = await DiscussAsync(commenter, api, commentToken, new { action = "read" });
        Assert.Equal(updated.GetProperty("discussionVersion").GetString(), afterSave.GetProperty("documentVersion").GetString());
        Assert.Equal(anchor.GetRawText(), Assert.Single(afterSave.GetProperty("threads").EnumerateArray()).GetProperty("anchor").GetRawText());
        var history = await commenter.GetFromJsonAsync<JsonElement>(api + "/versions/1");
        Assert.Equal(text, history.GetProperty("text").GetString());
        Assert.Equal(JsonValueKind.Null, history.GetProperty("csrfToken").ValueKind);
        using var deniedWrite = await SendAsync(commenter, api, Command(updated, "Forbidden"), commentToken);
        using var deniedRestore = await SendAsync(commenter, api + "/versions/1/restore", Command(updated, null), commentToken);
        Assert.Equal(HttpStatusCode.Forbidden, deniedWrite.StatusCode);
        Assert.Equal(HttpStatusCode.Forbidden, deniedRestore.StatusCode);

        await DiscussAsync(commenter, api, commentToken, new { action = "create", version = 3,
            documentVersion = updated.GetProperty("discussionVersion").GetString(), anchor = new { line = 1 }, text = "New line" });
        await GrantAsync(head.ResourceId, Commenter, DocumentAccess.None);
        await DiscussAsync(commenter, api, commentToken, reply with { version = 4 }, HttpStatusCode.Forbidden);
        Assert.Equal(0, (await DiscussAsync(commenter, inboxApi, commentToken, new { action = "inbox" })).GetProperty("unread").GetInt32());
        using var deniedHistory = await commenter.GetAsync(api + "/versions/1");
        Assert.Equal(HttpStatusCode.Forbidden, deniedHistory.StatusCode);

        async Task GrantAsync(Guid id, SubjectIdentity recipient, DocumentAccess access)
        {
            var current = await fixture.Service.GetDocumentMetadataAsync(id, Owner);
            Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(id,
                current.LifecycleGeneration, current.AuthorityGeneration, Owner, recipient, access));
        }
    }

    private static async Task<JsonElement> DiscussAsync(HttpClient client, string api, string? token, object command,
        HttpStatusCode expected = HttpStatusCode.OK)
    {
        using var response = await SendAsync(client, api + "/discussions", command, token);
        Assert.Equal(expected, response.StatusCode);
        Assert.True(response.Headers.CacheControl is { Private: true, NoStore: true });
        return expected == HttpStatusCode.OK ? await response.Content.ReadFromJsonAsync<JsonElement>() : default;
    }

    private sealed class NotesDiscussionDirectory : IEditorDiscussionDirectory
    {
        public ValueTask<IReadOnlyList<SubjectIdentity>> ListCandidatesAsync(DocumentHead document, CellBridgeActor actor,
            int limit, CancellationToken cancellationToken) => ValueTask.FromResult<IReadOnlyList<SubjectIdentity>>([Commenter, Reader, Outsider]);
    }

    private sealed class NotesReaderPolicy : IEditorDiscussionReaderPolicy
    {
        public ValueTask<bool> CanPostAsync(DocumentHead document, CellBridgeActor actor, CancellationToken cancellationToken) =>
            ValueTask.FromResult(actor.Identity.Subject == Commenter.Subject);
    }

    [Fact]
    public async Task RejectsMissingTokensWrongTypesAndInvalidOrOversizedUtf8()
    {
        await using var fixture = await StartAsync();
        var head = (await fixture.Service.CreateAsync("/Plain.txt", "Plain text"u8.ToArray(), Owner))!;
        var incompatible = (await fixture.Service.CreateAsync("/Plain.bin", [], Owner))!;
        await Assert.ThrowsAsync<InvalidDataException>(async () =>
            await fixture.Service.CreateAsync("/Invalid.txt", [0xff], Owner));
        var oversized = (await fixture.Service.CreateAsync("/Large.md", Encoding.UTF8.GetBytes(new string('a', 256 * 1024 + 1)), Owner))!;
        using var owner = await fixture.SignInAsync(Owner.Identity.Subject);
        var api = Api(head.ResourceId);
        var note = await owner.GetFromJsonAsync<JsonElement>(api);
        Assert.Equal("text", note.GetProperty("format").GetString());
        var csrf = note.GetProperty("csrfToken").GetString();

        using var missingToken = await SendAsync(owner, api, Command(note, "attempt"), null);
        Assert.Equal(HttpStatusCode.BadRequest, missingToken.StatusCode);
        using var raw = await owner.PostAsync(api, new StringContent("attempt", Encoding.UTF8, "text/plain"));
        Assert.Equal(HttpStatusCode.UnsupportedMediaType, raw.StatusCode);
        using var put = await owner.PutAsJsonAsync(api, Command(note, "attempt"));
        Assert.Equal(HttpStatusCode.MethodNotAllowed, put.StatusCode);
        using var oversizedChange = await SendAsync(owner, api, Command(note, new string('é', 128 * 1024 + 1)), csrf);
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, oversizedChange.StatusCode);
        using var invalidCommand = new HttpRequestMessage(HttpMethod.Post, api)
        {
            Content = new ByteArrayContent([0x7b, 0xff, 0x7d]),
        };
        invalidCommand.Content.Headers.ContentType = new("application/json");
        invalidCommand.Headers.Add("X-CellBridge-CSRF", csrf);
        using var invalidChange = await owner.SendAsync(invalidCommand);
        Assert.Equal(HttpStatusCode.UnprocessableEntity, invalidChange.StatusCode);

        await AssertGetStatus(Api(incompatible.ResourceId), HttpStatusCode.UnsupportedMediaType);
        await AssertGetStatus(Api(Guid.NewGuid()), HttpStatusCode.NotFound);
        using var nul = await SendAsync(owner, api, Command(note, "embedded\0zero"), csrf);
        Assert.Equal(HttpStatusCode.UnprocessableEntity, nul.StatusCode);
        await AssertGetStatus(Api(oversized.ResourceId), HttpStatusCode.RequestEntityTooLarge);
        var largeApi = Api(oversized.ResourceId);
        var largeHistory = await owner.GetFromJsonAsync<JsonElement>(largeApi + "/versions");
        using var reduced = await SendAsync(owner, largeApi, Command(largeHistory, "Short note"), csrf);
        Assert.Equal(HttpStatusCode.OK, reduced.StatusCode);
        var shortNote = await reduced.Content.ReadFromJsonAsync<JsonElement>();
        using var oversizedRestore = await SendAsync(owner, largeApi + "/versions/1/restore", Command(shortNote, null), csrf);
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, oversizedRestore.StatusCode);
        var unchanged = await owner.GetFromJsonAsync<JsonElement>(api);
        Assert.Equal(note.GetProperty("revision").GetString(), unchanged.GetProperty("revision").GetString());

        async Task AssertGetStatus(string path, HttpStatusCode expected)
        {
            using var response = await owner.GetAsync(path);
            Assert.Equal(expected, response.StatusCode);
        }
    }

    [Theory]
    [InlineData("md", "")]
    [InlineData("txt", "Already saved")]
    public async Task BrowserSavesReplaysAndRestoresWithoutOverwritingAnotherWriter(string extension, string original)
    {
        await using var fixture = await StartAsync();
        var head = (await fixture.Service.CreateAsync($"/shared/Plan.{extension}", Encoding.UTF8.GetBytes(original), Owner))!;
        using var owner = await fixture.SignInAsync(Owner.Identity.Subject);
        var api = Api(head.ResourceId);
        var start = await owner.GetFromJsonAsync<JsonElement>(api);
        var csrf = start.GetProperty("csrfToken").GetString();
        var first = Command(start, "# Café\r\n- [x] One\r\n");
        using var write = await SendAsync(owner, api, first, csrf);
        Assert.Equal(HttpStatusCode.OK, write.StatusCode);
        using var retry = await SendAsync(owner, api, first, csrf);
        Assert.Equal(HttpStatusCode.OK, retry.StatusCode);
        Assert.Equal(await write.Content.ReadAsStringAsync(), await retry.Content.ReadAsStringAsync());
        var saved = await owner.GetFromJsonAsync<JsonElement>(api);
        Assert.Equal("# Café\r\n- [x] One\r\n", saved.GetProperty("text").GetString());
        Assert.Equal("2", saved.GetProperty("revision").GetString());

        using var stale = await SendAsync(owner, api, Command(start, "overwritten"), csrf);
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        var locks = new SharedDocumentLocks(fixture.Service);
        Assert.True((await locks.ApplyAsync(head.ResourceId, HostLockOperation.Acquire, "editor", Owner)).Success);
        using var blocked = await SendAsync(owner, api, Command(saved, "locked"), csrf);
        Assert.Equal(HttpStatusCode.Locked, blocked.StatusCode);
        Assert.True((await locks.ApplyAsync(head.ResourceId, HostLockOperation.Release, "editor", Owner)).Success);
        using var second = await SendAsync(owner, api, Command(saved, "next"), csrf);
        Assert.Equal(HttpStatusCode.OK, second.StatusCode);
        var restorePath = $"{api}/versions/1/restore";
        using var staleRestore = await SendAsync(owner, restorePath, Command(saved, null), csrf);
        Assert.Equal(HttpStatusCode.Conflict, staleRestore.StatusCode);
        var latest = await owner.GetFromJsonAsync<JsonElement>(api);
        Assert.Equal("next", latest.GetProperty("text").GetString());
        var restore = Command(latest, null);
        using var restored = await SendAsync(owner, restorePath, restore, csrf);
        Assert.Equal(HttpStatusCode.OK, restored.StatusCode);
        using var repeated = await SendAsync(owner, restorePath, restore, csrf);
        Assert.Equal(HttpStatusCode.OK, repeated.StatusCode);
        var final = await owner.GetFromJsonAsync<JsonElement>($"/api/notes/{head.ResourceId:D}");
        Assert.Equal(original, final.GetProperty("text").GetString());
        Assert.Equal("4", final.GetProperty("revision").GetString());
        var history = await owner.GetFromJsonAsync<JsonElement>(api + "/versions");
        Assert.Equal(4, history.GetProperty("items").GetArrayLength());
        var previous = await owner.GetFromJsonAsync<JsonElement>(api + "/versions/3");
        Assert.Equal("next", previous.GetProperty("text").GetString());
    }

    [Fact]
    public async Task BrowserReplaysAnAcceptedRestoreAfterRetentionPrunesItsSource()
    {
        await using var fixture = await StartAsync(services =>
        {
            var limits = new StorageLimits { MaxHistoryRevisions = 2, RetainLatestRevisions = 2 };
            var content = new InMemoryContentStore();
            services.AddSingleton(new StorageProvider(new InMemoryDocumentRepository(content, limits), content, limits));
        });
        var head = (await fixture.Service.CreateAsync("/Plan.md", "Original note"u8.ToArray(), Owner))!;
        using var owner = await fixture.SignInAsync(Owner.Identity.Subject);
        var api = Api(head.ResourceId);
        var initial = await owner.GetFromJsonAsync<JsonElement>(api);
        var csrf = initial.GetProperty("csrfToken").GetString();
        using var saved = await SendAsync(owner, api, Command(initial, "Changed note"), csrf);
        Assert.Equal(HttpStatusCode.OK, saved.StatusCode);
        var second = await saved.Content.ReadFromJsonAsync<JsonElement>();
        Assert.Equal("2", second.GetProperty("revision").GetString());

        var source = $"{api}/versions/1";
        var restorePath = source + "/restore";
        var restore = Command(second, null);
        var locks = new SharedDocumentLocks(fixture.Service);
        Assert.True((await locks.ApplyAsync(head.ResourceId, HostLockOperation.Acquire, "editor", Owner)).Success);
        using var locked = await SendAsync(owner, restorePath, restore, csrf);
        Assert.Equal(HttpStatusCode.Locked, locked.StatusCode);
        Assert.True((await locks.ApplyAsync(head.ResourceId, HostLockOperation.Release, "editor", Owner)).Success);

        using var restored = await SendAsync(owner, restorePath, restore, csrf);
        Assert.Equal(HttpStatusCode.OK, restored.StatusCode);
        using var pruned = await owner.GetAsync(source);
        Assert.Equal(HttpStatusCode.NotFound, pruned.StatusCode);

        using var retry = await SendAsync(owner, restorePath, restore, csrf);
        Assert.Equal(HttpStatusCode.OK, retry.StatusCode);
        Assert.Equal(await restored.Content.ReadAsStringAsync(), await retry.Content.ReadAsStringAsync());
        var latest = await owner.GetFromJsonAsync<JsonElement>(api);
        Assert.Equal("Original note", latest.GetProperty("text").GetString());
        Assert.Equal("3", latest.GetProperty("revision").GetString());

        using var missing = await SendAsync(owner, restorePath, Command(latest, null), csrf);
        Assert.Equal(HttpStatusCode.NotFound, missing.StatusCode);
        using var changedVersion = await SendAsync(owner, restorePath, restore with { Revision = "3" }, csrf);
        Assert.Equal(HttpStatusCode.Conflict, changedVersion.StatusCode);
        using var changedSource = await SendAsync(owner, $"{api}/versions/4/restore", restore, csrf);
        Assert.Equal(HttpStatusCode.Conflict, changedSource.StatusCode);
        using var changedLifecycle = await SendAsync(owner, restorePath, restore with { LifecycleGeneration = "2" }, csrf);
        Assert.Equal(HttpStatusCode.Conflict, changedLifecycle.StatusCode);

        var current = await fixture.Service.GetDocumentMetadataAsync(head.ResourceId, Owner);
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(head.ResourceId,
            current.LifecycleGeneration, current.AuthorityGeneration, Owner, Reader, DocumentAccess.Read | DocumentAccess.Write));
        using var otherEditor = await fixture.SignInAsync(Reader.Subject, canCreate: false);
        var otherView = await otherEditor.GetFromJsonAsync<JsonElement>(api);
        var otherCsrf = otherView.GetProperty("csrfToken").GetString();
        using var otherActor = await SendAsync(otherEditor, restorePath, restore, otherCsrf);
        Assert.Equal(HttpStatusCode.Conflict, otherActor.StatusCode);
        var unchanged = await owner.GetFromJsonAsync<JsonElement>(api);
        Assert.Equal("3", unchanged.GetProperty("revision").GetString());
    }

    [Theory]
    [InlineData("md", "markdown")]
    [InlineData("txt", "text")]
    public async Task LibraryCreatesEmptyNotesWithOpenAndDownloadActions(string type, string format)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        var workspace = new DocumentWorkspace(fixture.Service);
        var result = await workspace.CreateAsync("Our plan", type, Owner, default);
        Assert.Equal(201, result.StatusCode);
        var id = result.Document!.ResourceId;
        using var owner = await fixture.SignInAsync(Owner.Identity.Subject);
        var library = await owner.GetStringAsync("/library");
        Assert.Contains($"href=\"/notes/{id}\"", library);
        Assert.Contains("Open note", library);
        Assert.Contains($"download=\"Our plan.{type}\"", library);
        var page = await owner.GetStringAsync($"/notes/{id}");
        Assert.Contains($"data-notes-api=\"/api/notes/{id}\"", page);
        Assert.Contains("data-notes-change-feed=\"true\"", page);
        var feed = $"/api/documents/{id}/changes";
        var baseline = await owner.GetFromJsonAsync<JsonElement>(feed);
        var note = await owner.GetFromJsonAsync<JsonElement>($"/api/notes/{id}");
        Assert.Equal(format, note.GetProperty("format").GetString());
        Assert.Equal("", note.GetProperty("text").GetString());
        using var save = await SendAsync(owner, $"/api/notes/{id}", Command(note, "Meeting notes"),
            note.GetProperty("csrfToken").GetString());
        Assert.Equal(HttpStatusCode.OK, save.StatusCode);
        var cursor = Uri.EscapeDataString(baseline.GetProperty("cursor").GetString()!);
        var next = await owner.GetFromJsonAsync<JsonElement>(feed + "?cursor=" + cursor);
        var change = Assert.Single(next.GetProperty("changes").EnumerateArray());
        Assert.Equal("saved", change.GetProperty("kind").GetString());
        Assert.Equal("2", change.GetProperty("revision").GetString());
    }

    private static Task<BrowserEditorFixture> StartAsync(Action<IServiceCollection>? configureServices = null) => BrowserEditorFixture.StartAsync(
        configureServices,
        configureEndpoints: app => app.MapGroup("/workspace").MapCellBridgeNotes("/workspace/library"));

    private static string Api(Guid id) => $"/workspace/api/notes/{id:D}";

    private static NoteWriteCommand Command(JsonElement note, string? text) => new(Guid.NewGuid().ToString("N"),
        note.GetProperty("revision").GetString(), note.GetProperty("lifecycleGeneration").GetString(), text);

    private sealed record NoteWriteCommand(string OperationId, string? Revision, string? LifecycleGeneration, string? Text);

    private static async Task<HttpResponseMessage> SendAsync(HttpClient client, string path, object command, string? csrf)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(command) };
        if (csrf is not null) request.Headers.Add("X-CellBridge-CSRF", csrf);
        return await client.SendAsync(request);
    }
}
