using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.WebDemo.Tests;

public sealed partial class LibraryIntegrationTests
{
    private const string FollowingUrl = "/library/following";
    private static readonly CellBridgeActor FollowOwner = new(new("follow-owner", "owner", "Owner"), CanCreate: true);
    private static readonly CellBridgeActor FollowReader = new(new("follow-reader", "reader", "Reader"));

    [Fact]
    public async Task FollowingIsOptInAndRequiresSignIn()
    {
        await using var fixture = await Fixture.Start();
        using var client = fixture.Client();
        using var anonymous = await client.GetAsync(FollowingUrl);
        Assert.Equal(HttpStatusCode.Redirect, anonymous.StatusCode);
        Assert.Contains("/auth/login?", anonymous.Headers.Location!.OriginalString);
        await fixture.SignIn(client, FollowOwner.Identity.Subject);
        await CreateFollowNote(fixture.Service, "Private.md");
        Assert.DoesNotContain("Follow activity", await client.GetStringAsync("/library"));
        using var disabled = await client.GetAsync(FollowingUrl);
        Assert.Equal(HttpStatusCode.NotFound, disabled.StatusCode);
    }

    [Fact]
    public async Task FollowingUsesCurrentReadAccessAndKeepsEachReadersUnreadStatePrivate()
    {
        using var directory = new FollowTestDirectory();
        await using var fixture = await Fixture.Start(configure: directory.Configure);
        using var owner = fixture.Client();
        using var reader = fixture.Client();
        using var outsider = fixture.Client();
        await fixture.SignIn(owner, FollowOwner.Identity.Subject);
        await fixture.SignIn(reader, FollowReader.Identity.Subject, canCreate: false);
        await fixture.SignIn(outsider, "other");
        var documents = fixture.Service;
        var note = await CreateFollowNote(documents, "Private.md");
        await GrantFollowingAccess(documents, note.ResourceId, DocumentAccess.Read);
        var path = FollowingUrl + "?document=" + note.ResourceId;
        var catalog = Assert.IsType<CountingRepository>(documents.Provider.Documents);
        catalog.Finds = 0;
        Assert.Contains(path, await reader.GetStringAsync("/library"));
        Assert.Equal(0, catalog.Finds);
        Assert.False(Directory.Exists(directory.Root));

        using var denied = await outsider.GetAsync(path);
        Assert.Equal(HttpStatusCode.NotFound, denied.StatusCode);
        Assert.DoesNotContain("Private.md", await denied.Content.ReadAsStringAsync());
        var page = await reader.GetStringAsync(path);
        var follow = FollowToken(page, "Follow");
        await PostFollow(reader, "Follow", follow, csrf: null, HttpStatusCode.BadRequest);
        await PostFollow(owner, "Follow", follow, await fixture.PageToken(owner), HttpStatusCode.BadRequest);
        var csrf = await fixture.PageToken(reader);
        await PostFollow(reader, "MarkRead", follow, csrf, HttpStatusCode.BadRequest);
        await PostFollow(reader, "Follow", follow, csrf);
        var initial = await reader.GetStringAsync(FollowingUrl);
        Assert.Contains("Private.md", initial);
        Assert.Contains("0 documents with unread saves", initial);
        Assert.Contains("Up to date", initial);

        var snapshot = Assert.Single(Directory.GetFiles(directory.Root, "*.bin", SearchOption.AllDirectories));
        var stored = await File.ReadAllBytesAsync(snapshot);
        var plain = directory.ReadState(stored, FollowReader.Identity.Subject);
        Assert.DoesNotContain("Private.md", plain);
        Assert.DoesNotContain("/shared/", plain);
        Assert.DoesNotContain(FollowReader.Identity.Subject, plain);
        await SaveFollowNote(documents, note.ResourceId, "another line");
        await SaveFollowNote(documents, note.ResourceId, "a second new line");
        Assert.Equal(stored, await File.ReadAllBytesAsync(snapshot));

        // A retry must preserve the baseline rather than consume the saves.
        await PostFollow(reader, "Follow", follow, csrf);
        catalog.Pages.Clear();
        using var activity = await reader.GetAsync(FollowingUrl);
        Assert.True(activity.Headers.CacheControl!.NoStore);
        Assert.Empty(catalog.Pages);
        var unread = await activity.Content.ReadAsStringAsync();
        Assert.Contains("1 document with unread saves", unread);
        Assert.Contains("2 unread saved revisions", unread);
        var ownerActivity = await owner.GetStringAsync(FollowingUrl);
        Assert.Contains("0 documents with unread saves", ownerActivity);
        Assert.DoesNotContain("Private.md", ownerActivity);
        var remove = FollowToken(unread, "Unfollow");
        await PostFollow(reader, "Unfollow", remove, csrf);
        await PostFollow(reader, "Unfollow", remove, csrf);
        var removed = await reader.GetStringAsync(FollowingUrl);
        Assert.Contains("0 documents with unread saves", removed);
        Assert.DoesNotContain("Private.md", removed);
    }

    [Fact]
    public async Task MarkingReadKeepsAnInterveningSaveUnreadAndOlderMarksCannotRewind()
    {
        using var directory = new FollowTestDirectory();
        MetadataReadRepository? reads = null;
        await using var fixture = await Fixture.Start(decorate: repository => reads = new(repository), configure: directory.Configure);
        using var owner = fixture.Client();
        await fixture.SignIn(owner, FollowOwner.Identity.Subject);
        var documents = fixture.Service;
        var note = await CreateFollowNote(documents, "Race.txt");
        var csrf = await fixture.PageToken(owner);
        await PostFollow(owner, "Follow", FollowToken(
            await owner.GetStringAsync(FollowingUrl + "?document=" + note.ResourceId), "Follow"), csrf);
        await SaveFollowNote(documents, note.ResourceId, "revision two");
        var oldMark = FollowToken(await owner.GetStringAsync(FollowingUrl), "MarkRead");
        reads!.AfterNextRead(() => SaveFollowNote(documents, note.ResourceId, "revision three"));
        await PostFollow(owner, "MarkRead", oldMark, csrf);
        var newer = await owner.GetStringAsync(FollowingUrl);
        Assert.Contains("1 unread saved revision<", newer);

        var newMark = FollowToken(newer, "MarkRead");
        await Task.WhenAll(PostFollow(owner, "MarkRead", newMark, csrf), PostFollow(owner, "MarkRead", oldMark, csrf));
        await PostFollow(owner, "MarkRead", newMark, csrf);
        Assert.Contains("0 documents with unread saves", await owner.GetStringAsync(FollowingUrl));
        await SaveFollowNote(documents, note.ResourceId, "revision four");
        Assert.Contains("1 unread saved revision<", await owner.GetStringAsync(FollowingUrl));
    }

    [Fact]
    public async Task RevocationDuringReadOrMutationHidesTheFollowAndPreventsMarking()
    {
        using var directory = new FollowTestDirectory();
        MetadataReadRepository? reads = null;
        await using var fixture = await Fixture.Start(decorate: repository => reads = new(repository), configure: directory.Configure);
        using var reader = fixture.Client();
        await fixture.SignIn(reader, FollowReader.Identity.Subject, canCreate: false);
        var documents = fixture.Service;
        var note = await CreateFollowNote(documents, "Revocable.md");
        await GrantFollowingAccess(documents, note.ResourceId, DocumentAccess.Read);
        var csrf = await fixture.PageToken(reader);
        var follow = FollowToken(await reader.GetStringAsync(FollowingUrl + "?document=" + note.ResourceId), "Follow");

        reads!.AfterNextRead(() => GrantFollowingAccess(documents, note.ResourceId, DocumentAccess.None));
        await PostFollow(reader, "Follow", follow, csrf, HttpStatusCode.NotFound);
        Assert.Empty(Directory.GetFiles(directory.Root, "*.tmp", SearchOption.AllDirectories));
        Assert.Empty(Directory.GetFiles(directory.Root, "*.bin", SearchOption.AllDirectories));
        await GrantFollowingAccess(documents, note.ResourceId, DocumentAccess.Read);
        Assert.DoesNotContain("Revocable.md", await reader.GetStringAsync(FollowingUrl));
        await PostFollow(reader, "Follow", follow, csrf);
        await SaveFollowNote(documents, note.ResourceId, "unread update");
        var unread = await reader.GetStringAsync(FollowingUrl);
        var mark = FollowToken(unread, "MarkRead");
        var remove = FollowToken(unread, "Unfollow");

        reads.AfterNextRead(() => GrantFollowingAccess(documents, note.ResourceId, DocumentAccess.None));
        var revoked = await reader.GetStringAsync(FollowingUrl);
        Assert.DoesNotContain("Revocable.md", revoked);
        Assert.Contains("0 documents with unread saves", revoked);
        await PostFollow(reader, "Unfollow", remove, csrf, HttpStatusCode.NotFound);

        await GrantFollowingAccess(documents, note.ResourceId, DocumentAccess.Read);
        reads.AfterNextRead(() => GrantFollowingAccess(documents, note.ResourceId, DocumentAccess.None));
        await PostFollow(reader, "MarkRead", mark, csrf, HttpStatusCode.NotFound);
        await GrantFollowingAccess(documents, note.ResourceId, DocumentAccess.Read);
        Assert.Contains("1 unread saved revision<", await reader.GetStringAsync(FollowingUrl));
    }

    [Fact]
    public async Task ARecreatedPathDoesNotInheritTheOldFollowOrItsCommands()
    {
        using var directory = new FollowTestDirectory();
        await using var fixture = await Fixture.Start(configure: directory.Configure);
        using var owner = fixture.Client();
        await fixture.SignIn(owner, FollowOwner.Identity.Subject);
        var documents = fixture.Service;
        var note = await CreateFollowNote(documents, "Replace.md");
        var csrf = await fixture.PageToken(owner);
        var follow = FollowToken(await owner.GetStringAsync(FollowingUrl + "?document=" + note.ResourceId), "Follow");
        await PostFollow(owner, "Follow", follow, csrf);
        Assert.Equal(DocumentDeletionStatus.Deleted, await documents.DeleteDocumentAsync(note.ResourceId,
            note.LifecycleGeneration, note.StateVersion, FollowOwner));
        var repository = documents.Provider.Documents;
        var deleted = (await repository.FindAsync(new DocumentIdentity.Resource(note.ResourceId, IncludeDeleted: true)))!;
        var replacement = await IndexedDocumentPublicationBuilder.CreateAsync(Guid.NewGuid(), deleted.Path, "replacement"u8.ToArray(),
            deleted.Security, documents.Provider.Content, documents.Provider.Limits, lifecycleGeneration: deleted.LifecycleGeneration + 1);
        Assert.True((await repository.ChangeLifecycleAsync(new DocumentLifecycleCommand.Recreate(
            deleted.ResourceId, deleted.LifecycleGeneration, deleted.StateVersion, replacement))).Applied);
        Assert.DoesNotContain("Replace.md", await owner.GetStringAsync(FollowingUrl));
        await PostFollow(owner, "Follow", follow, csrf, HttpStatusCode.NotFound);
        await PostFollow(owner, "Follow", FollowToken(
            await owner.GetStringAsync(FollowingUrl + "?document=" + replacement.Head.ResourceId), "Follow"), csrf);
        Assert.Contains("Replace.md", await owner.GetStringAsync(FollowingUrl));
    }

    [Fact]
    public async Task FollowStateAndReadPositionSurviveHostRestartAndAreScopedToTheConfiguredApp()
    {
        using var directory = new FollowTestDirectory();
        var content = new InMemoryContentStore();
        var storage = new StorageProvider(new InMemoryDocumentRepository(content), content);
        await using (var original = await Fixture.Start(configure: directory.Configure, storage: storage))
        {
            using var owner = original.Client();
            await original.SignIn(owner, FollowOwner.Identity.Subject);
            var note = await CreateFollowNote(original.Service, "Restart.md");
            var csrf = await original.PageToken(owner);
            await PostFollow(owner, "Follow", FollowToken(
                await owner.GetStringAsync(FollowingUrl + "?document=" + note.ResourceId), "Follow"), csrf);
            await SaveFollowNote(original.Service, note.ResourceId, "save before restart");
            await PostFollow(owner, "MarkRead", FollowToken(await owner.GetStringAsync(FollowingUrl), "MarkRead"), csrf);
            await SaveFollowNote(original.Service, note.ResourceId, "unread save before restart");
        }

        await using (var restarted = await Fixture.Start(configure: directory.Configure, storage: storage))
        {
            using var owner = restarted.Client();
            await restarted.SignIn(owner, FollowOwner.Identity.Subject);
            var activity = await owner.GetStringAsync(FollowingUrl);
            Assert.Contains("Restart.md", activity);
            Assert.Contains("1 unread saved revision<", activity);
        }

        await using var differentApp = await Fixture.Start(configure: builder => directory.Configure(builder, "another-app"), storage: storage);
        using var sameSubject = differentApp.Client();
        await differentApp.SignIn(sameSubject, FollowOwner.Identity.Subject);
        Assert.DoesNotContain("Restart.md", await sameSubject.GetStringAsync(FollowingUrl));
    }

    [Fact]
    public async Task SupportedOfficeFilesAndOneNoteSectionsCanBeFollowed()
    {
        using var directory = new FollowTestDirectory();
        await using var fixture = await Fixture.Start(configure: directory.Configure);
        using var owner = fixture.Client();
        await fixture.SignIn(owner, FollowOwner.Identity.Subject);
        var documents = fixture.Service;
        var word = (await documents.CreateAsync("/shared/Report.docx", OfficeDocumentTemplates.CreateWordDocument(), FollowOwner))!;
        var section = (await documents.CreateOneNoteFileAsync("/shared/Notebook/Section.one",
            OneNoteOnlineFactory.CreateSection("Section.one"), FollowOwner))!;
        var index = (await documents.CreateOneNoteFileAsync("/shared/Notebook/Open%20Notebook.onetoc2",
            OneNoteOnlineFactory.CreateTableOfContents("Open Notebook.onetoc2"), FollowOwner))!;
        var csrf = await fixture.PageToken(owner);
        foreach (var head in new[] { word, section })
            await PostFollow(owner, "Follow", FollowToken(
                await owner.GetStringAsync(FollowingUrl + "?document=" + head.ResourceId), "Follow"), csrf);
        using var unsupported = await owner.GetAsync(FollowingUrl + "?document=" + index.ResourceId);
        Assert.Equal(HttpStatusCode.NotFound, unsupported.StatusCode);
        var page = await owner.GetStringAsync(FollowingUrl);
        Assert.Contains("Report.docx", page);
        Assert.Contains("Section.one", page);
        Assert.DoesNotContain(".onetoc2", page);
    }

    [Fact]
    public async Task TheFollowLimitAppliesPerActorAndReclaimsUnavailableSlots()
    {
        using var directory = new FollowTestDirectory();
        await using var fixture = await Fixture.Start(configure: directory.Configure);
        using var owner = fixture.Client();
        await fixture.SignIn(owner, FollowOwner.Identity.Subject);
        var documents = fixture.Service;
        var csrf = await fixture.PageToken(owner);
        DocumentHead? first = null;
        for (var index = 0; index < DocumentFollowStore.Limit; index++)
        {
            var note = await CreateFollowNote(documents, $"Note-{index:D2}.md");
            first ??= note;
            await PostFollow(owner, "Follow", FollowToken(
                await owner.GetStringAsync(FollowingUrl + "?document=" + note.ResourceId), "Follow"), csrf);
        }

        var extra = await CreateFollowNote(documents, "Extra.md");
        var token = FollowToken(await owner.GetStringAsync(FollowingUrl + "?document=" + extra.ResourceId), "Follow");
        await PostFollow(owner, "Follow", token, csrf, HttpStatusCode.Conflict);
        using var reader = fixture.Client();
        await fixture.SignIn(reader, FollowReader.Identity.Subject, canCreate: false);
        await GrantFollowingAccess(documents, extra.ResourceId, DocumentAccess.Read);
        await PostFollow(reader, "Follow", FollowToken(
            await reader.GetStringAsync(FollowingUrl + "?document=" + extra.ResourceId), "Follow"), await fixture.PageToken(reader));
        Assert.Contains("Extra.md", await reader.GetStringAsync(FollowingUrl));

        Assert.Equal(DocumentDeletionStatus.Deleted, await documents.DeleteDocumentAsync(first!.ResourceId,
            first.LifecycleGeneration, first.StateVersion, FollowOwner));
        await PostFollow(owner, "Follow", token, csrf);
        var page = await owner.GetStringAsync(FollowingUrl);
        Assert.Contains("Extra.md", page);
        Assert.DoesNotContain("Note-00.md", page);
        Assert.Equal(DocumentFollowStore.Limit, Regex.Matches(page, ">Unfollow<").Count);
    }

    private static async Task<DocumentHead> CreateFollowNote(CellBridgeDocumentService documents, string name) =>
        (await documents.CreateAsync("/shared/" + name, "initial"u8.ToArray(), FollowOwner))!;

    private static async Task SaveFollowNote(CellBridgeDocumentService documents, Guid resourceId, string text)
    {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(text));
        var head = await documents.GetDocumentMetadataAsync(resourceId, FollowOwner);
        await documents.SaveWholeFileIfCurrentAsync(resourceId, stream, Guid.NewGuid().ToString("N"), FollowOwner,
            head.LifecycleGeneration, head.LatestRevisionNumber);
    }

    private static async Task GrantFollowingAccess(CellBridgeDocumentService documents, Guid resourceId, DocumentAccess access)
    {
        var head = await documents.GetDocumentMetadataAsync(resourceId, FollowOwner);
        await documents.SetRecipientGrantAsync(resourceId, head.LifecycleGeneration, head.AuthorityGeneration,
            FollowOwner, FollowReader.Identity, access);
    }

    private static string FollowToken(string html, string action)
    {
        var form = Regex.Match(html, $@"<form[^>]*action=""[^""]*[?]handler={action}""[^>]*>(?<body>.*?)</form>",
            RegexOptions.Singleline);
        Assert.True(form.Success, $"Expected a form for {action}.");
        var token = Regex.Match(form.Groups["body"].Value, "name=\"token\" value=\"([^\"]+)\"");
        Assert.True(token.Success);
        return WebUtility.HtmlDecode(token.Groups[1].Value);
    }

    private static async Task PostFollow(HttpClient client, string action, string token, string? csrf,
        HttpStatusCode status = HttpStatusCode.Redirect)
    {
        var fields = new Dictionary<string, string> { ["token"] = token };
        if (csrf is not null) fields["__RequestVerificationToken"] = csrf;
        using var response = await client.PostAsync(FollowingUrl + "?handler=" + action, new FormUrlEncodedContent(fields));
        Assert.Equal(status, response.StatusCode);
        if (status == HttpStatusCode.Redirect) Assert.Equal(FollowingUrl, response.Headers.Location!.OriginalString);
    }

    private sealed class FollowTestDirectory : IDisposable
    {
        private readonly DirectoryInfo directory = Directory.CreateTempSubdirectory("cellbridge-follow-");
        private const string Scope = "test-app";
        internal string Root => Path.Combine(directory.FullName, "private");
        private DirectoryInfo Keys => directory.CreateSubdirectory("keys");

        internal void Configure(WebApplicationBuilder builder) => Configure(builder, Scope);

        internal void Configure(WebApplicationBuilder builder, string scope)
        {
            builder.Configuration["DocumentFollows:Enabled"] = "true";
            builder.Configuration["DocumentFollows:Root"] = Root;
            builder.Configuration["DocumentFollows:Scope"] = scope;
            builder.Services.AddDataProtection().SetApplicationName("follow-tests").PersistKeysToFileSystem(Keys);
            builder.AddWebDemoDocumentFollows();
        }

        internal string ReadState(byte[] stored, string subject) =>
            Encoding.UTF8.GetString(DataProtectionProvider.Create(Keys, builder => builder.SetApplicationName("follow-tests"))
                .CreateProtector("CellBridge.WebDemo.DocumentFollows.v1", Scope, "state", subject).Unprotect(stored));

        public void Dispose() => directory.Delete(recursive: true);
    }
}
