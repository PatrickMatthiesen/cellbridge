using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.Tests;

namespace CellBridge.WebDemo.Tests;

public sealed partial class LibraryIntegrationTests
{
    private static readonly CellBridgeActor NoteOwner = new(new("writer", "writer", "Writer"), CanCreate: true);
    private static readonly SubjectIdentity NoteReader = new("reader", "reader", "Reader");

    [Fact]
    public async Task NotesSearchReadsOnlyAuthorizedSmallNotesAndFiltersLiteralTextAndTags()
    {
        NoteScanRepository repository = null!;
        await using var fixture = await Fixture.Start(decorate: inner => repository = new(inner));
        var service = fixture.Service;
        var shared = await CreateNote(service, "Delivery.txt",
            "#one #two #three #four #five #six #seven #eight #Project-Alpha\nSaved café [plan] <img src='/probe'>");
        var title = await CreateNote(service, "Café [plan] & ideas.md", "Unrelated");
        var hidden = await CreateNote(service, "Hidden.md", "Saved café [plan] #secret");
        var outside = await service.CreateAsync("/Outside.txt", "Saved café [plan]"u8.ToArray(), NoteOwner);
        var large = await CreateNote(service, "Large.md", "Saved café [plan]" + new string('a', NoteDiscovery.MaxNoteBytes));
        var section = await service.CreateOneNoteFileAsync("/shared/Section.one",
            OneNoteOnlineFactory.CreateSection("Section.one"), NoteOwner);
        foreach (var note in new[] { shared, title, outside!, large, section! })
            await GrantNoteRead(service, note);

        using var anonymous = fixture.Client();
        using var challenge = await anonymous.GetAsync("/library/notes");
        Assert.Equal(HttpStatusCode.Redirect, challenge.StatusCode);

        using var reader = fixture.Client();
        await fixture.SignIn(reader, "reader", canCreate: false);
        repository.Opened.Clear();
        using var response = await reader.GetAsync("/library/notes?search=CAF%C3%89%20%5Bplan%5D");
        response.EnsureSuccessStatusCode();
        var html = await response.Content.ReadAsStringAsync();
        Assert.True(response.Headers.CacheControl!.Private);
        Assert.True(response.Headers.CacheControl.NoStore);
        Assert.Equal("no-referrer", Assert.Single(response.Headers.GetValues("Referrer-Policy")));
        Assert.Contains("Delivery.txt", html);
        Assert.Contains("Café [plan] & ideas.md", WebUtility.HtmlDecode(html));
        Assert.Contains("&amp; ideas.md", html);
        Assert.DoesNotContain("Hidden.md", html);
        Assert.DoesNotContain("Outside.txt", html);
        Assert.DoesNotContain("Large.md", html);
        Assert.DoesNotContain("Section.one", html);
        Assert.DoesNotContain("<img src='/probe'>", html);
        Assert.DoesNotContain("New note", html);
        Assert.Equal(new[] { title.ResourceId, shared.ResourceId }, repository.Opened);

        var tag = await reader.GetStringAsync("/library/notes?tag=%23PROJECT-ALPHA");
        Assert.Contains("Delivery.txt", tag);
        Assert.DoesNotContain("Café [plan] & ideas.md", WebUtility.HtmlDecode(tag));
        var noPrefix = await reader.GetStringAsync("/library/notes?tag=project");
        Assert.DoesNotContain("Delivery.txt", noPrefix);
        var index = await reader.GetStringAsync("/library/notes");
        Assert.Contains("tag=one", index);
        Assert.DoesNotContain("tag=secret", index);
        Assert.DoesNotContain(hidden.ResourceId.ToString(), index);
        Assert.Contains("Too large to search.", index);
    }

    [Fact]
    public async Task BacklinksRequireReadableTargetsAndCanonicalMarkdownLinks()
    {
        const string mount = "/office";
        await using var fixture = await Fixture.Start(mount: mount);
        var service = fixture.Service;
        var target = await CreateNote(service, "Project.txt", "");
        var privateTarget = await CreateNote(service, "Private.txt", "");
        var canonical = await CreateNote(service, "Canonical.md", $"[Project](/notes/{target.ResourceId:D})");
        var relative = await CreateNote(service, "Relative.MD", $"[Project](../notes/{target.ResourceId:D})");
        var external = await CreateNote(service, "Other.md", $"""
            [External](https://elsewhere.test/notes/{target.ResourceId:D})
            [Network](//elsewhere.test/notes/{target.ResourceId:D})
            [Fragment](/notes/{target.ResourceId:D}#heading)
            [Query](/notes/{target.ResourceId:D}?mode=preview)
            ![Image](/notes/{target.ResourceId:D})
            [Private](/notes/{privateTarget.ResourceId:D})
            """);
        var text = await CreateNote(service, "Literal.txt", $"[Project](/notes/{target.ResourceId:D})");
        await CreateNote(service, "Private source.md", $"[Project](/notes/{target.ResourceId:D})");
        foreach (var note in new[] { target, canonical, relative, external, text })
            await GrantNoteRead(service, note);

        using var reader = fixture.Client();
        await fixture.SignIn(reader, "reader", canCreate: false, mount: mount);
        var html = await reader.GetStringAsync($"{mount}/library/notes?backlinks={target.ResourceId:D}");
        Assert.Contains("Notes linking to", html);
        Assert.Contains($"href=\"{mount}/notes/{target.ResourceId:D}\"", html);
        Assert.Contains($"href=\"{mount}/notes/{canonical.ResourceId:D}\"", html);
        Assert.Contains($"../notes/{canonical.ResourceId:D}", html);
        Assert.Contains("Relative.MD", html);
        Assert.DoesNotContain("Other.md", html);
        Assert.DoesNotContain("Literal.txt", html);
        Assert.DoesNotContain("Private source.md", html);
        Assert.DoesNotContain("elsewhere.test", html);
        foreach (var id in new[] { privateTarget.ResourceId, Guid.NewGuid() })
        {
            using var denied = await reader.GetAsync($"{mount}/library/notes?backlinks={id:D}");
            Assert.Equal(HttpStatusCode.NotFound, denied.StatusCode);
            var body = await denied.Content.ReadAsStringAsync();
            Assert.Contains("This note is unavailable.", body);
            Assert.DoesNotContain("Private.txt", body);
        }
        using var malformed = await reader.GetAsync($"{mount}/library/notes?backlinks=malformed");
        Assert.Equal(HttpStatusCode.NotFound, malformed.StatusCode);
    }

    [Fact]
    public async Task NotesContinuationBoundsCatalogWorkAndRechecksAccessAfterGrantsChange()
    {
        NoteScanRepository repository = null!;
        await using var fixture = await Fixture.Start(decorate: inner => repository = new(inner));
        var service = fixture.Service;
        for (var i = 0; i < NoteDiscovery.WindowSize; i++)
            await CreateNote(service, $"A{i:D2}.md", "needle #shared");
        var last = await CreateNote(service, "Z20.txt", "needle #shared");
        await GrantNoteRead(service, last);
        using var reader = fixture.Client();
        await fixture.SignIn(reader, "reader", canCreate: false);
        repository.Opened.Clear();
        var first = await reader.GetStringAsync("/library/notes?search=needle&tag=shared");
        Assert.DoesNotContain("A00.md", first);
        Assert.DoesNotContain("Z20.txt", first);
        Assert.Contains("No matching notes in this group of files.", first);
        Assert.Empty(repository.Opened);
        Assert.Equal(NoteDiscovery.WindowSize + 1, Assert.Single(repository.Limits));
        var next = WebUtility.HtmlDecode(Regex.Match(first, "rel=\"next\" href=\"([^\"]+)\"").Groups[1].Value);
        Assert.NotEmpty(next);
        Assert.Contains("Z20.txt", await reader.GetStringAsync(next));
        Assert.Equal(last.ResourceId, Assert.Single(repository.Opened));

        using var writer = fixture.Client();
        await fixture.SignIn(writer, "writer");
        using var differentActor = await writer.GetAsync(next);
        using var differentFilter = await reader.GetAsync(next.Replace("tag=shared", "tag=private"));
        using var malformed = await reader.GetAsync("/library/notes?cursor=unexpected");
        Assert.Equal(HttpStatusCode.BadRequest, differentActor.StatusCode);
        Assert.Equal(HttpStatusCode.BadRequest, differentFilter.StatusCode);
        Assert.Equal(HttpStatusCode.BadRequest, malformed.StatusCode);
        Assert.Contains("Back to the first page", await malformed.Content.ReadAsStringAsync());

        var current = await service.GetDocumentMetadataAsync(last.ResourceId, NoteOwner);
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await service.SetRecipientGrantAsync(last.ResourceId,
            last.LifecycleGeneration, current.AuthorityGeneration, NoteOwner, NoteReader, DocumentAccess.None));
        repository.Opened.Clear();
        Assert.DoesNotContain("Z20.txt", await reader.GetStringAsync(next));
        Assert.Empty(repository.Opened);
    }

    [Theory]
    [InlineData("md")]
    [InlineData("txt")]
    public async Task NotesQuickCreateUsesTheLibraryFormAndMountedViewer(string type)
    {
        const string mount = "/office";
        await using var fixture = await Fixture.Start(mount: mount);
        using var writer = fixture.Client();
        await fixture.SignIn(writer, "writer", mount: mount);
        Assert.Contains($"href=\"{mount}/library/notes\"", await writer.GetStringAsync($"{mount}/library"));
        var page = await writer.GetStringAsync($"{mount}/library/notes?returnUrl=https://elsewhere.test");
        var create = $"{mount}/library?handler=Create";
        Assert.Contains($"action=\"{create}\"", page);
        Assert.Contains($"src=\"{mount}/js/find-notes.js", page);
        Assert.DoesNotContain("elsewhere.test", page);
        var token = WebUtility.HtmlDecode(Regex.Match(page,
            "name=\"__RequestVerificationToken\"[^>]*value=\"([^\"]+)\"").Groups[1].Value);
        Assert.NotEmpty(token);

        using var missingToken = await writer.PostAsync(create, NoteForm("No token", type, ""));
        Assert.Equal(HttpStatusCode.BadRequest, missingToken.StatusCode);
        using var wrongType = await writer.PostAsync(create, NoteForm("Other file", "docx", token));
        Assert.Equal(HttpStatusCode.Redirect, wrongType.StatusCode);
        Assert.Equal($"{mount}/library/notes", wrongType.Headers.Location!.OriginalString);
        Assert.Contains("Choose Markdown or plain text.", await writer.GetStringAsync(wrongType.Headers.Location));
        using var created = await writer.PostAsync(create, NoteForm("New shared note", type, token));
        Assert.Equal(HttpStatusCode.Redirect, created.StatusCode);
        var note = Assert.Single(await fixture.Service.Provider.Documents.ListAsync(0, 100));
        Assert.Equal($"/shared/New shared note.{type}", note.Path);
        Assert.Equal($"{mount}/notes/{note.ResourceId:D}", created.Headers.Location!.OriginalString);
        var viewer = await writer.GetStringAsync(created.Headers.Location);
        Assert.Contains($"href=\"{mount}/library\">Back to library</a>", viewer);

        using var reader = fixture.Client();
        await fixture.SignIn(reader, "reader", canCreate: false, mount: mount);
        using var denied = await reader.PostAsync(create, NoteForm("Denied", type, await fixture.PageToken(reader, mount)));
        Assert.Equal(HttpStatusCode.Forbidden, denied.StatusCode);
        Assert.Single(await fixture.Service.Provider.Documents.ListAsync(0, 100));
    }

    [Fact]
    public async Task NotesReportsStorageFailureAndAllowsRetry()
    {
        NoteScanRepository repository = null!;
        await using var fixture = await Fixture.Start(decorate: inner => repository = new(inner));
        using var writer = fixture.Client();
        await fixture.SignIn(writer, "writer");
        repository.Unavailable = true;
        using var unavailable = await writer.GetAsync("/library/notes");
        Assert.Equal(HttpStatusCode.ServiceUnavailable, unavailable.StatusCode);
        var html = await unavailable.Content.ReadAsStringAsync();
        Assert.Contains("Notes are temporarily unavailable.", html);
        Assert.DoesNotContain("private storage detail", html);
        repository.Unavailable = false;
        Assert.Contains("No matching notes", await writer.GetStringAsync("/library/notes"));
    }

    [Fact]
    public async Task NotesWindowSkipsPerNoteMetadataReadsForUnauthorizedAndBoundsRechecks()
    {
        NoteScanRepository repository = null!;
        await using var fixture = await Fixture.Start(decorate: inner => repository = new(inner));
        var service = fixture.Service;
        var readable = new List<DocumentHead>();
        for (var i = 0; i < NoteDiscovery.WindowSize; i++)
            readable.Add(await CreateNote(service, $"Note{i:D2}.md", $"body {i} #perf"));

        var outsider = new CellBridgeActor(new("outsider", "outsider", "Outsider"));
        repository.ResetCounts();
        var (hidden, _) = await NoteDiscovery.ReadWindowAsync(service, outsider, null, "body", null, null, CancellationToken.None);
        Assert.Empty(hidden);
        Assert.Equal(0, repository.HeadReads);
        Assert.Equal(0, repository.RevisionReads);
        Assert.Empty(repository.Opened);

        foreach (var note in readable) await GrantNoteRead(service, note);
        var readerActor = new CellBridgeActor(NoteReader);
        repository.ResetCounts();
        var (visible, _) = await NoteDiscovery.ReadWindowAsync(service, readerActor, null, "body", null, null, CancellationToken.None);
        Assert.Equal(NoteDiscovery.WindowSize, visible.Count);
        // Exactly 1 post-read FindAsync recheck per readable note and 0 ReadRevisionAsync calls.
        Assert.Equal(NoteDiscovery.WindowSize, repository.HeadReads);
        Assert.Equal(0, repository.RevisionReads);
        Assert.Equal(NoteDiscovery.WindowSize, repository.Opened.Count);
    }

    private static async Task<DocumentHead> CreateNote(CellBridgeDocumentService service, string name, string text) =>
        (await service.CreateAsync("/shared/" + Uri.EscapeDataString(name), Encoding.UTF8.GetBytes(text), NoteOwner))!;

    private static async Task GrantNoteRead(CellBridgeDocumentService service, DocumentHead note) =>
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await service.SetRecipientGrantAsync(note.ResourceId,
            note.LifecycleGeneration, note.AuthorityGeneration, NoteOwner, NoteReader, DocumentAccess.Read));

    private static FormUrlEncodedContent NoteForm(string name, string type, string token) =>
        new(new Dictionary<string, string>
        {
            ["openNote"] = "true", ["NewName"] = name, ["NewType"] = type, ["__RequestVerificationToken"] = token,
        });

    private sealed class NoteScanRepository(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        public List<int> Limits { get; } = [];
        public List<Guid> Opened { get; } = [];
        public bool Unavailable { get; set; }
        public int HeadReads { get; private set; }
        public int RevisionReads { get; private set; }

        public void ResetCounts()
        {
            Opened.Clear();
            HeadReads = 0;
            RevisionReads = 0;
        }

        public override ValueTask<DocumentHead?> FindAsync(DocumentIdentity identity, CancellationToken ct = default)
        {
            HeadReads++;
            return base.FindAsync(identity, ct);
        }

        public override ValueTask<DocumentRevisionSelection?> ReadRevisionAsync(Guid id, ulong number, CancellationToken ct = default)
        {
            RevisionReads++;
            return base.ReadRevisionAsync(id, number, ct);
        }

        public override ValueTask<IReadOnlyList<DocumentHead>> ListAfterAsync(DocumentCatalogKey? after, int limit,
            CancellationToken ct = default)
        {
            if (Unavailable) throw new StorageUnavailableException("private storage detail");
            Limits.Add(limit);
            return base.ListAfterAsync(after, limit, ct);
        }

        public override ValueTask<PartitionRead?> ReadPartitionAsync(Guid id, PartitionReadRequest request,
            CancellationToken ct = default)
        {
            if (request.IncludeBindings) Opened.Add(id);
            return base.ReadPartitionAsync(id, request, ct);
        }
    }
}
