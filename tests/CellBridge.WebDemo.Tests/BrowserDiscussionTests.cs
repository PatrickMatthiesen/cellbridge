using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Editors.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using CellBridge.WebDemo;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.WebDemo.Tests;

public sealed partial class StandaloneEditorTests
{
    private const string Reviewer = "editor-reviewer";
    private const string Writer = "editor-writer";
    private const string Outsider = "outside-review";
    private static readonly CellBridgeActor DiscussionOwner = new(new(Owner, Owner, Owner), CanCreate: true);

    [Fact]
    public async Task DiscussionsAreOffForAnUnconfiguredHost()
    {
        await using var app = await StartAsync();
        using var owner = CreateClient(app, Owner);
        var id = await SeedAsync(app.Services.GetRequiredService<CellBridgeDocumentService>(),
            "Notes.docx", OfficeDocumentTemplates.CreateWordDocument());
        var html = await owner.GetStringAsync($"{EditorRoot}/word/{id:D}");
        Assert.Contains("data-discussion-url=\"\"", html);
        using var disabled = await owner.PostAsJsonAsync($"{EditorRoot}/api/word/{id:D}/discussions", new { action = "read" });
        Assert.Equal(HttpStatusCode.NotFound, disabled.StatusCode);
    }

    [Theory]
    [InlineData("word", "Paragraph 1")]
    [InlineData("workbooks", "!C2:E4")]
    [InlineData("slides", "Slide 1, object 1")]
    public async Task DiscussionsValidateSavedEditorAnchorsAndLeaveOfficeBytesAlone(string route, string label)
    {
        using var directory = new ReviewTestDirectory();
        await using var app = await StartAsync(configureHost: builder => ConfigureDiscussionHost(builder, directory, false));
        using var owner = CreateClient(app, Owner);
        var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var sample = Samples.Single(sample => sample.Route == route);
        var bytes = route == "slides" ? SlidesTestDeck.CreateWithContent() : sample.CreateDocument();
        var id = await SeedAsync(documents, sample.DocumentName, bytes);
        var path = $"{EditorRoot}/api/{route}/{id:D}";
        var session = await OpenDiscussionAsync(owner, path);
        Assert.Contains($"data-discussion-url=\"{session.Endpoint}\"",
            await owner.GetStringAsync($"{EditorRoot}/{route}/{id:D}"));
        Assert.Contains("data-discussion-url=\"\"",
            await owner.GetStringAsync($"{EditorRoot}/{route}/{id:D}?revision=1"));
        Assert.True((await session.SendAsync(new { action = "read" })).GetProperty("canPost").GetBoolean());
        object invalid = route switch
        {
            "word" => new { paragraph = 100_000 },
            "workbooks" => new { sheet = 0, row = 10, column = 2, endRow = 3, endColumn = 4 },
            _ => new { slide = 0, shape = 9999 },
        };
        await session.SendAsync(new { action = "create", version = 0, session.DocumentVersion, anchor = invalid, text = "Bad location" },
            HttpStatusCode.UnprocessableEntity);
        object valid = route switch
        {
            "word" => new { paragraph = 0 },
            "workbooks" => new { sheet = 0, row = 1, column = 2, endRow = 3, endColumn = 4 },
            _ => new { slide = 0, shape = 0 },
        };
        await session.SendAsync(new { action = "create", version = 0, session.DocumentVersion, anchor = valid, text = "Check here" });
        var thread = Assert.Single((await session.SendAsync(new { action = "read" })).GetProperty("threads").EnumerateArray());
        var anchor = thread.GetProperty("anchor");
        Assert.EndsWith(label, anchor.GetProperty("label").GetString());
        Assert.Equal("1", anchor.GetProperty("revision").GetString());
        Assert.Equal(session.DocumentVersion, anchor.GetProperty("version").GetString());
        var after = await OpenDiscussionAsync(owner, path);
        Assert.Equal(session.DocumentVersion, after.DocumentVersion);
        Assert.Equal(bytes, await owner.GetByteArrayAsync(path + "/download?version=" + session.DocumentVersion));
    }

    [Theory]
    [InlineData("word", ".docm")]
    [InlineData("slides", ".pptm")]
    public async Task InboxLinksToDiscussionsOnMacroEnabledDocuments(string route, string extension)
    {
        using var directory = new ReviewTestDirectory();
        await using var app = await StartAsync(configureHost: builder => ConfigureDiscussionHost(builder, directory, true));
        using var owner = CreateClient(app, Owner);
        using var reviewer = CreateClient(app, Reviewer);
        var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var name = "Review" + extension.ToUpperInvariant();
        var id = await SeedAsync(documents, name, InertMacroOfficePackage.Create(extension));
        var inboxId = await SeedAsync(documents, "Inbox.docx", OfficeDocumentTemplates.CreateWordDocument());
        await GrantDiscussionAccess(documents, id, Reviewer, DocumentAccess.Read);
        await GrantDiscussionAccess(documents, inboxId, Reviewer, DocumentAccess.Read);

        var discussion = await OpenDiscussionAsync(owner, $"{EditorRoot}/api/{route}/{id:D}");
        var inbox = await OpenDiscussionAsync(reviewer, $"{EditorRoot}/api/word/{inboxId:D}");
        var recipients = (await discussion.SendAsync(new { action = "read" })).GetProperty("recipients");
        var reviewerId = recipients.EnumerateArray().Single(person => person.GetProperty("name").GetString() == "Reviewer Name")
            .GetProperty("id").GetString();
        object anchor = route == "word" ? new { paragraph = 0 } : new { slide = 0 };
        var created = await discussion.SendAsync(new
        {
            action = "create", version = 0, discussion.DocumentVersion, anchor, text = "Please look", mentions = new[] { reviewerId },
        });
        var thread = created.GetProperty("thread").GetGuid();
        var state = await inbox.SendAsync(new { action = "inbox" });
        var notice = Assert.Single(state.GetProperty("notices").EnumerateArray());
        Assert.Equal(name, notice.GetProperty("document").GetString());
        Assert.Equal($"{EditorRoot}/{route}/{id:D}?discussion={thread:D}", notice.GetProperty("url").GetString());
        Assert.Equal(discussion.Endpoint, notice.GetProperty("api").GetString());
    }

    [Fact]
    public async Task DiscussionRightsAreSeparateFromFileWritesAndCurrentForBothActors()
    {
        using var directory = new ReviewTestDirectory();
        await using var app = await StartAsync(configureHost: builder => ConfigureDiscussionHost(builder, directory, true));
        using var owner = CreateClient(app, Owner);
        using var reviewer = CreateClient(app, Reviewer);
        using var writer = CreateClient(app, Writer);
        using var outsider = CreateClient(app, Outsider);
        using var anonymous = CreateClient(app);
        var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var bytes = OfficeDocumentTemplates.CreateWordDocument();
        var id = await SeedAsync(documents, "Private notes.docx", bytes);
        var inboxId = await SeedAsync(documents, "Inbox entry point.docx", bytes);
        await GrantDiscussionAccess(documents, id, Reviewer, DocumentAccess.Read);
        await GrantDiscussionAccess(documents, id, Writer, DocumentAccess.Read | DocumentAccess.Write);
        await GrantDiscussionAccess(documents, inboxId, Reviewer, DocumentAccess.Read);
        await GrantDiscussionAccess(documents, inboxId, Outsider, DocumentAccess.Read);
        var root = $"{EditorRoot}/api/word/";
        var ownerDoc = await OpenDiscussionAsync(owner, root + id);
        var reviewerDoc = await OpenDiscussionAsync(reviewer, root + id);
        var writerDoc = await OpenDiscussionAsync(writer, root + id);
        var reviewerInbox = await OpenDiscussionAsync(reviewer, root + inboxId);
        var outsiderInbox = await OpenDiscussionAsync(outsider, root + inboxId);
        using var unsigned = await anonymous.PostAsJsonAsync(ownerDoc.Endpoint, new { action = "read" });
        Assert.Equal(HttpStatusCode.Unauthorized, unsigned.StatusCode);
        using var noCsrf = await SaveAsync(owner, ownerDoc.Endpoint, new { action = "inbox" }, ownerDoc.Cookie);
        Assert.Equal(HttpStatusCode.BadRequest, noCsrf.StatusCode);
        using var otherCsrf = await SaveAsync(reviewer, reviewerDoc.Endpoint, new { action = "read" }, ownerDoc.Cookie, ownerDoc.Token);
        Assert.Equal(HttpStatusCode.BadRequest, otherCsrf.StatusCode);
        using var unauthorized = await SaveAsync(outsider, ownerDoc.Endpoint, new { action = "read" }, outsiderInbox.Cookie, outsiderInbox.Token);
        Assert.Equal(HttpStatusCode.Forbidden, unauthorized.StatusCode);
        Assert.False(reviewerDoc.CanWrite);
        using var deniedWrite = await SaveAsync(reviewer, root + id, new
        {
            version = reviewerDoc.DocumentVersion, paragraphs = new[] { new { source = 0, style = "Normal", align = "left",
                runs = new[] { new { text = "This write is forbidden" } } } },
        }, reviewerDoc.Cookie, reviewerDoc.Token);
        Assert.Equal(HttpStatusCode.Forbidden, deniedWrite.StatusCode);

        var initial = await ownerDoc.SendAsync(new { action = "read" });
        var recipients = initial.GetProperty("recipients").EnumerateArray().ToArray();
        Assert.Equal(3, recipients.Length);
        Assert.DoesNotContain(Outsider, initial.GetRawText());
        Assert.DoesNotContain(Reviewer, initial.GetRawText());
        var chosen = recipients.Single(person => person.GetProperty("name").GetString() == "Reviewer Name").GetProperty("id").GetString()!;
        await ownerDoc.SendAsync(new
        {
            action = "create", version = 0, ownerDoc.DocumentVersion, anchor = new { paragraph = 0 }, text = "Invalid recipient",
            mentions = new[] { new string('a', 43) },
        }, HttpStatusCode.UnprocessableEntity);
        var started = await ownerDoc.SendAsync(new
        {
            action = "create", version = 0, ownerDoc.DocumentVersion, anchor = new { paragraph = 0 }, text = "@Reviewer Name, initial message",
        });
        var thread = started.GetProperty("thread").GetGuid();
        Assert.Equal(0, (await reviewerInbox.SendAsync(new { action = "inbox" })).GetProperty("unread").GetInt32());
        await ownerDoc.SendAsync(new { action = "assign", version = 1, thread, assignee = chosen });
        await ownerDoc.SendAsync(new { action = "reply", version = 2, thread, text = "Please look", mentions = new[] { chosen } });
        Assert.True((await reviewerDoc.SendAsync(new { action = "read" })).GetProperty("canPost").GetBoolean());

        var inbox = await reviewerInbox.SendAsync(new { action = "inbox" });
        Assert.Equal(2, inbox.GetProperty("unread").GetInt32());
        var notifications = inbox.GetProperty("notices").EnumerateArray().ToArray();
        Assert.Equal(new[] { "assignment", "mention" }, notifications.Select(item => item.GetProperty("kind").GetString()!).Order().ToArray());
        Assert.All(notifications, notice =>
        {
            Assert.Equal($"{EditorRoot}/word/{id:D}?discussion={thread:D}", notice.GetProperty("url").GetString());
            Assert.Equal(ownerDoc.Endpoint, notice.GetProperty("api").GetString());
            Assert.Equal("Private notes.docx", notice.GetProperty("document").GetString());
        });
        Assert.Equal(0, (await outsiderInbox.SendAsync(new { action = "inbox" })).GetProperty("unread").GetInt32());
        var noticeId = notifications[0].GetProperty("id").GetGuid();
        var readNotice = new { action = "readNotice", notice = noticeId };
        await writerDoc.SendAsync(readNotice, HttpStatusCode.NotFound);
        using var invalidRead = await SaveAsync(reviewer, reviewerDoc.Endpoint, readNotice, reviewerDoc.Cookie, "wrong-token");
        Assert.Equal(HttpStatusCode.BadRequest, invalidRead.StatusCode);
        await reviewerDoc.SendAsync(readNotice, HttpStatusCode.NoContent);
        Assert.Equal(1, (await reviewerInbox.SendAsync(new { action = "inbox" })).GetProperty("unread").GetInt32());

        var current = (await reviewerDoc.SendAsync(new { action = "read" })).GetProperty("version").GetInt64();
        var replies = await Task.WhenAll(
            reviewerDoc.SendRawAsync(new { action = "reply", version = current, thread, text = "Reviewer reply" }),
            writerDoc.SendRawAsync(new { action = "reply", version = current, thread, text = "Writer reply" }));
        using var first = replies[0];
        using var second = replies[1];
        Assert.Equal(new[] { HttpStatusCode.OK, HttpStatusCode.Conflict }, replies.Select(item => item.StatusCode).Order().ToArray());
        await reviewerDoc.SendAsync(new { action = "resolve", version = current + 1, thread });
        await writerDoc.SendAsync(new { action = "reply", version = current + 2, thread, text = "Thread is closed" }, HttpStatusCode.Conflict);
        await reviewerDoc.SendAsync(new { action = "reopen", version = current + 2, thread });
        await reviewerDoc.SendAsync(new { action = "reply", version = current + 3, thread, text = "Confirmed by reviewer" });
        Assert.Equal(bytes, await owner.GetByteArrayAsync(root + id + "/download?version=" + ownerDoc.DocumentVersion));

        await GrantDiscussionAccess(documents, id, Reviewer, DocumentAccess.None);
        await reviewerDoc.SendAsync(new { action = "read" }, HttpStatusCode.Forbidden);
        await reviewerDoc.SendAsync(readNotice, HttpStatusCode.Forbidden);
        var revokedInbox = await reviewerInbox.SendAsync(new { action = "inbox" });
        Assert.Empty(revokedInbox.GetProperty("notices").EnumerateArray());
        Assert.DoesNotContain("Private notes.docx", revokedInbox.GetRawText());
        var version = (await ownerDoc.SendAsync(new { action = "read" })).GetProperty("version").GetInt64();
        await ownerDoc.SendAsync(new { action = "reply", version, thread, text = "Revoked mention", mentions = new[] { chosen } },
            HttpStatusCode.UnprocessableEntity);
        await GrantDiscussionAccess(documents, id, Reviewer, DocumentAccess.Read);
        var head = await documents.GetDocumentMetadataAsync(id, DiscussionOwner);
        Assert.Equal(DocumentDeletionStatus.Deleted,
            await documents.DeleteDocumentAsync(id, head.LifecycleGeneration, head.StateVersion, DiscussionOwner));
        await ownerDoc.SendAsync(new { action = "read" }, HttpStatusCode.NotFound);
        Assert.Empty((await reviewerInbox.SendAsync(new { action = "inbox" })).GetProperty("notices").EnumerateArray());
    }

    [Fact]
    public async Task DiscussionReadersNeedExplicitPostingPolicyAndNewAnchorsNeedCurrentRevision()
    {
        using var directory = new ReviewTestDirectory();
        await using var app = await StartAsync("word", configureHost: builder => ConfigureDiscussionHost(builder, directory, false));
        using var owner = CreateClient(app, Owner);
        using var reviewer = CreateClient(app, Reviewer);
        var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var id = await SeedAsync(documents, "Notes.docx", OfficeDocumentTemplates.CreateWordDocument());
        await GrantDiscussionAccess(documents, id, Reviewer, DocumentAccess.Read);
        var path = $"{EditorRoot}/api/word/{id:D}";
        var writer = await OpenDiscussionAsync(owner, path);
        var reader = await OpenDiscussionAsync(reviewer, path);
        Assert.False((await reader.SendAsync(new { action = "read" })).GetProperty("canPost").GetBoolean());
        var create = new { action = "create", version = 0, writer.DocumentVersion, anchor = new { paragraph = 0 }, text = "Original" };
        await reader.SendAsync(create, HttpStatusCode.Forbidden);
        await reader.SendAsync(create with { action = "propose" }, HttpStatusCode.Forbidden);
        await writer.SendAsync(create);
        var word = (await owner.GetFromJsonAsync<WordView>(path))!;
        var paragraph = Assert.Single(word.Paragraphs);
        var edit = new
        {
            word.Version, paragraphs = new[] { paragraph with { Runs = [new("New revision")] } },
        };
        using var save = await SaveAsync(owner, path, edit, writer.Cookie, writer.Token);
        Assert.True(save.IsSuccessStatusCode, await save.Content.ReadAsStringAsync());
        var obsolete = new { action = "create", version = 1, writer.DocumentVersion, anchor = new { paragraph = 0 }, text = "Outdated" };
        await writer.SendAsync(obsolete, HttpStatusCode.Conflict);
        var view = await reader.SendAsync(new { action = "read" });
        Assert.NotEqual(writer.DocumentVersion, view.GetProperty("documentVersion").GetString());
        var thread = Assert.Single(view.GetProperty("threads").EnumerateArray());
        Assert.Equal(writer.DocumentVersion, thread.GetProperty("anchor").GetProperty("version").GetString());
        var current = view.GetProperty("documentVersion").GetString();
        var request = await writer.SendAsync(new { action = "requestReview", version = 1, documentVersion = current });
        await reader.SendAsync(new { action = "approve", version = 2, documentVersion = current, review = request.GetProperty("review").GetGuid() },
            HttpStatusCode.Forbidden);
    }

    [Fact]
    public async Task RevocationWhileReviewCommitIsWaitingPreventsPublishingAReply()
    {
        using var directory = new ReviewTestDirectory();
        await using var app = await StartAsync("word", configureHost: builder =>
        {
            ConfigureDiscussionHost(builder, directory, true);
            builder.Services.AddSingleton<FileEditorDiscussionStore>();
            builder.Services.AddSingleton<IEditorDiscussionStore, GatedDiscussionStore>();
        });
        using var owner = CreateClient(app, Owner);
        using var reviewer = CreateClient(app, Reviewer);
        var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var id = await SeedAsync(documents, "Waiting.docx", OfficeDocumentTemplates.CreateWordDocument());
        await GrantDiscussionAccess(documents, id, Reviewer, DocumentAccess.Read);
        var path = $"{EditorRoot}/api/word/{id:D}";
        var writer = await OpenDiscussionAsync(owner, path);
        var reader = await OpenDiscussionAsync(reviewer, path);
        var start = await writer.SendAsync(new
        {
            action = "create", version = 0, writer.DocumentVersion, anchor = new { paragraph = 0 }, text = "Original thread",
        });
        var store = Assert.IsType<GatedDiscussionStore>(app.Services.GetRequiredService<IEditorDiscussionStore>());
        store.Pause = true;
        var reply = reader.SendRawAsync(new
        {
            action = "reply", version = 1, thread = start.GetProperty("thread").GetGuid(), text = "Reply after revocation",
        });
        await store.ReachedCommit.Task.WaitAsync(TimeSpan.FromSeconds(10));
        try { await GrantDiscussionAccess(documents, id, Reviewer, DocumentAccess.None); }
        finally { store.ContinueCommit.SetResult(); }
        using var rejected = await reply;
        Assert.Equal(HttpStatusCode.Forbidden, rejected.StatusCode);
        var state = await writer.SendAsync(new { action = "read" });
        Assert.Equal(1, state.GetProperty("version").GetInt64());
        var thread = Assert.Single(state.GetProperty("threads").EnumerateArray());
        Assert.Single(thread.GetProperty("messages").EnumerateArray());
    }

    [Fact]
    public async Task DiscussionReadBoundsMetadataReadsOnStoredGrantHosts()
    {
        using var directory = new ReviewTestDirectory();
        MetadataReadRepository repo = null!;
        await using var app = await StartAsync("word",
            configureHost: builder => ConfigureDiscussionHost(builder, directory, true),
            decorateRepository: inner => repo = new(inner));
        using var owner = CreateClient(app, Owner);
        var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var id = await SeedAsync(documents, "Perf.docx", OfficeDocumentTemplates.CreateWordDocument());
        for (var i = 0; i < 8; i++)
            await GrantDiscussionAccess(documents, id, $"candidate-{i}", DocumentAccess.Read);

        var session = await OpenDiscussionAsync(owner, $"{EditorRoot}/api/word/{id:D}");
        var before = repo.MetadataReads;
        var view = await session.SendAsync(new { action = "read" });
        var reads = repo.MetadataReads - before;
        Assert.True(view.GetProperty("canPost").GetBoolean());
        Assert.True(view.GetProperty("recipients").GetArrayLength() >= 8);
        // 1 initial head read + 1 post-store recheck + 1 post-directory recheck = 3 (not 1 + 1 + 1 + 8 + 8 + 1 + 1 = 21).
        Assert.InRange(reads, 1, 3);
    }

    private static void ConfigureDiscussionHost(WebApplicationBuilder builder, ReviewTestDirectory directory, bool allowReaders)
    {
        builder.Configuration["EditorDiscussions:Enabled"] = "true";
        builder.Configuration["EditorDiscussions:Root"] = directory.Root;
        builder.Configuration["EditorDiscussions:AllowReadersToPost"] = allowReaders.ToString();
        builder.Services.AddSingleton<IDataProtectionProvider>(new EphemeralDataProtectionProvider());
        builder.Services.AddSingleton<ICellBridgeSharingRecipientResolver, DiscussionTestDirectory>();
        builder.AddWebDemoDiscussions();
    }

    private static async Task GrantDiscussionAccess(CellBridgeDocumentService documents, Guid id, string subject, DocumentAccess access)
    {
        var head = await documents.GetDocumentMetadataAsync(id, DiscussionOwner);
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await documents.SetRecipientGrantAsync(id, head.LifecycleGeneration,
            head.AuthorityGeneration, DiscussionOwner, new(subject, subject, subject), access));
    }

    private static async Task<ReviewSession> OpenDiscussionAsync(HttpClient client, string path)
    {
        using var response = await client.GetAsync(path);
        response.EnsureSuccessStatusCode();
        var cookie = Assert.Single(response.Headers.GetValues("Set-Cookie")).Split(';', 2)[0];
        var view = await response.Content.ReadFromJsonAsync<JsonElement>();
        return new(client, path + "/discussions", cookie, view.GetProperty("csrfToken").GetString()!,
            view.GetProperty("version").GetString()!, view.GetProperty("canWrite").GetBoolean());
    }

    private sealed record ReviewSession(HttpClient Client, string Endpoint, string Cookie, string Token, string DocumentVersion, bool CanWrite)
    {
        internal Task<HttpResponseMessage> SendRawAsync(object command) => SaveAsync(Client, Endpoint, command, Cookie, Token);

        internal async Task<JsonElement> SendAsync(object command, HttpStatusCode expected = HttpStatusCode.OK)
        {
            using var response = await SendRawAsync(command);
            Assert.Equal(expected, response.StatusCode);
            Assert.True(response.Headers.CacheControl is { Private: true, NoStore: true });
            return expected == HttpStatusCode.OK ? await response.Content.ReadFromJsonAsync<JsonElement>() : default;
        }
    }

    private sealed class DiscussionTestDirectory : ICellBridgeSharingRecipientResolver
    {
        public ValueTask<CellBridgeSharingRecipient?> ResolveAsync(string subject, CancellationToken cancellationToken)
        {
            var name = subject switch
            {
                Reviewer => "Reviewer Name",
                Writer => "Writer Name",
                _ => "Another Name",
            };
            return ValueTask.FromResult<CellBridgeSharingRecipient?>(new(subject, subject, name, null, IsActive: true));
        }
    }

    private sealed class GatedDiscussionStore(FileEditorDiscussionStore inner) : IEditorDiscussionStore
    {
        internal bool Pause { get; set; }
        internal TaskCompletionSource ReachedCommit { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        internal TaskCompletionSource ContinueCommit { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);

        public ValueTask<EditorDiscussionSnapshot?> ReadAsync(EditorDiscussionKey key, CancellationToken cancellationToken) =>
            inner.ReadAsync(key, cancellationToken);

        public ValueTask<IReadOnlyList<EditorDiscussionInboxDocument>> ReadInboxAsync(string subject, CancellationToken cancellationToken) =>
            inner.ReadInboxAsync(subject, cancellationToken);

        public ValueTask<EditorDiscussionCommit> TryCommitAsync(EditorDiscussionKey key, long expectedVersion,
            EditorDiscussionSnapshot snapshot, Func<CancellationToken, ValueTask> authorizeCommit, CancellationToken cancellationToken) =>
            inner.TryCommitAsync(key, expectedVersion, snapshot, async token =>
            {
                if (Pause)
                {
                    ReachedCommit.SetResult();
                    await ContinueCommit.Task.WaitAsync(TimeSpan.FromSeconds(10), token);
                }
                await authorizeCommit(token);
            }, cancellationToken);
    }
}

internal sealed class ReviewTestDirectory : IDisposable
{
    private readonly DirectoryInfo directory = Directory.CreateTempSubdirectory("cellbridge-discussion-");
    internal string Root => Path.Combine(directory.FullName, "private");
    internal DirectoryInfo KeyDirectory => directory.CreateSubdirectory("test-keys");
    internal string WebRoot => Path.Combine(directory.FullName, "wwwroot");
    public void Dispose() => directory.Delete(recursive: true);
}
