using System.Net;
using System.Text.RegularExpressions;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.Tests;
using CellBridge.TestFixtures;

namespace CellBridge.WebDemo.Tests;

public sealed partial class LibraryIntegrationTests
{
    private static readonly CellBridgeActor NotebookOwner = new(new("writer", "writer", "Writer"), CanCreate: true);

    [Theory]
    [InlineData(false, true, HttpStatusCode.NotFound)]
    [InlineData(true, false, HttpStatusCode.Forbidden)]
    public async Task NotebookCreationRequiresOptInAndCreatePermission(bool enabled, bool canCreate, HttpStatusCode expected)
    {
        await using var fixture = await Fixture.Start(notebooks: enabled);
        using var client = fixture.Client();
        await fixture.SignIn(client, "writer", canCreate);
        var html = await client.GetStringAsync("/library");
        Assert.DoesNotContain("New OneNote notebook", html);
        if (canCreate) Assert.Contains("Markdown note (.md)", html);
        using var response = await PostNotebook(client, "My notebook", "First section", await fixture.PageToken(client));
        Assert.Equal(expected, response.StatusCode);
        Assert.Empty(await fixture.Service.Provider.Documents.ListAsync(0, 100));
    }

    [Fact]
    public async Task BrowserNotesUseTheDocumentFormWhenOneNoteIsEnabled()
    {
        await using var fixture = await Fixture.Start(notebooks: true);
        using var owner = fixture.Client();
        await fixture.SignIn(owner, "writer");
        using var created = await owner.PostAsync("/library?handler=Create", new FormUrlEncodedContent(new Dictionary<string, string>
        {
            ["__RequestVerificationToken"] = await fixture.PageToken(owner), ["NewName"] = "Note", ["NewType"] = "md",
        }));
        Assert.Equal(HttpStatusCode.Redirect, created.StatusCode);
        var stored = Assert.Single(await fixture.Service.Provider.Documents.ListAsync(0, 100));
        Assert.Equal("/shared/Note.md", stored.Path);
        var html = await owner.GetStringAsync(created.Headers.Location!);
        Assert.Contains("Note created.", html);
        Assert.Contains($"/notes/{stored.ResourceId}", html);
        Assert.DoesNotContain("onenote:", html);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public async Task LibraryOffersNotebookLaunchOnlyForSynchronizedFiles(bool onlineIndex, bool onlineSection)
    {
        await using var fixture = await Fixture.Start(notebooks: true);
        const string prefix = "/shared/Files/";
        const string indexFile = "Open Notebook.onetoc2";
        const string sectionFile = "Meeting.one";
        var id = Guid.NewGuid();
        var sectionId = Guid.NewGuid();
        var index = onlineIndex
            ? await fixture.Service.CreateOneNoteFileAsync(prefix + Uri.EscapeDataString(indexFile),
                OneNoteOnlineFactory.CreateTableOfContents(indexFile, [new(sectionFile, sectionId)], id), NotebookOwner)
            : await fixture.Service.CreateAsync(prefix + Uri.EscapeDataString(indexFile),
                OneNoteFixture.Create(".onetoc2"), NotebookOwner);
        var section = onlineSection
            ? await fixture.Service.CreateOneNoteFileAsync(prefix + sectionFile,
                OneNoteOnlineFactory.CreateSection(sectionFile, sectionId, id), NotebookOwner)
            : await fixture.Service.CreateAsync(prefix + sectionFile, OneNoteFixture.Create(".one"), NotebookOwner);
        Assert.NotNull(index);
        Assert.NotNull(section);
        using var owner = fixture.Client();
        await fixture.SignIn(owner, "writer");
        var html = await owner.GetStringAsync("/library");
        Assert.Equal(onlineIndex && onlineSection, html.Contains("Open in OneNote", StringComparison.Ordinal));
        Assert.Equal(!onlineIndex, html.Contains($"download=\"{indexFile}\"", StringComparison.Ordinal));
        Assert.Equal(!onlineSection, html.Contains($"download=\"{sectionFile}\"", StringComparison.Ordinal));
        Assert.Equal(onlineSection, html.Contains("OneNote section", StringComparison.Ordinal));
        Assert.Equal(onlineSection, html.Contains("Check Saved history for downloads", StringComparison.Ordinal));
        Assert.Contains($"/library/history/{section.ResourceId:D}", html);
        var history = await owner.GetStringAsync(HistoryPage(section));
        Assert.Equal(onlineSection, history.Contains("Check download", StringComparison.Ordinal));
        Assert.Equal(onlineSection, history.Contains("previous page versions can sync", StringComparison.Ordinal));
    }

    [Fact]
    public async Task DisabledDiscoverySuppressesLaunchForAnExistingNotebook()
    {
        await using var fixture = await Fixture.Start();
        const string indexFile = "Open Notebook.onetoc2";
        await fixture.Service.CreateOneNoteFileAsync("/shared/Existing/Open%20Notebook.onetoc2",
            OneNoteOnlineFactory.CreateTableOfContents(indexFile), NotebookOwner);
        await fixture.Service.CreateOneNoteFileAsync("/shared/Existing/Section.one",
            OneNoteOnlineFactory.CreateSection("Section.one"), NotebookOwner);
        using var owner = fixture.Client();
        await fixture.SignIn(owner, "writer");
        var html = await owner.GetStringAsync("/library");
        Assert.Contains(indexFile, html);
        Assert.DoesNotContain("onenote:", html);
    }

    [Fact]
    public async Task NotebookCreationStoresLinkedFilesAndLaunchesThroughTheConfiguredMountedOrigin()
    {
        const string mount = "/office";
        const string folder = "Café #1 & 100%";
        const string firstSection = "Meeting notes #2";
        var escapedFolder = Uri.EscapeDataString(folder);
        await using var fixture = await Fixture.Start(notebooks: true, mount: mount);
        using var owner = fixture.Client();
        await fixture.SignIn(owner, "writer", mount: mount);
        var html = await owner.GetStringAsync(mount + "/library");
        Assert.Contains("New OneNote notebook", html);
        Assert.Contains("Markdown note (.md)", html);

        using var missingToken = await PostNotebook(owner, folder, firstSection, token: null, mount: mount);
        Assert.Equal(HttpStatusCode.BadRequest, missingToken.StatusCode);
        Assert.Empty(await fixture.Service.Provider.Documents.ListAsync(0, 100));

        var token = await fixture.PageToken(owner, mount);
        using var created = await PostNotebook(owner, folder, firstSection, token, mount);
        Assert.Equal(HttpStatusCode.Redirect, created.StatusCode);
        var heads = await fixture.Service.Provider.Documents.ListAsync(0, 100);
        var index = Assert.Single(heads, h => h.Path == $"/shared/{folder}/Open Notebook.onetoc2");
        var section = Assert.Single(heads, h => h.Path == $"/shared/{folder}/{firstSection}.one");
        Assert.NotEqual(section.ResourceId, index.ResourceId);
        Assert.All(heads, head =>
        {
            Assert.True(head.Package.IsOneNoteOnline);
            Assert.Equal(NotebookOwner.Identity.Subject, head.Security.Owner);
            Assert.Empty(head.Security.Grants);
        });
        var indexHeader = await ReadOneNoteHeader(fixture.Service, index);
        var sectionHeader = await ReadOneNoteHeader(fixture.Service, section);
        Assert.Equal(indexHeader.FileId, sectionHeader.AncestorFileId);
        Assert.NotEqual(indexHeader.FileId, sectionHeader.FileId);

        var location = created.Headers.Location!;
        Assert.Equal($"{mount}/library?document={index.ResourceId}", location.OriginalString);
        var launch = $"onenote:https://office.example{mount}/shared/{escapedFolder}/";
        html = await owner.GetStringAsync(location);
        Assert.Equal(launch, WebUtility.HtmlDecode(Regex.Match(html, "href=\"(onenote:[^\"]+)\"").Groups[1].Value));
        Assert.Contains("Open in OneNote", html);
        Assert.DoesNotContain("/notes/", html);
        using var discovery = await owner.SendAsync(new(HttpMethod.Head, $"{mount}/shared/{escapedFolder}/"));
        Assert.Equal(HttpStatusCode.OK, discovery.StatusCode);

        using var reader = fixture.Client();
        await fixture.SignIn(reader, "reader", canCreate: false, mount: mount);
        using var hidden = await reader.GetAsync(location);
        Assert.Equal(HttpStatusCode.NotFound, hidden.StatusCode);
        Assert.DoesNotContain("Café", WebUtility.HtmlDecode(await reader.GetStringAsync(mount + "/library")));
        using var noDiscovery = await reader.SendAsync(new(HttpMethod.Head, $"{mount}/shared/{escapedFolder}/"));
        Assert.Equal(HttpStatusCode.NotFound, noDiscovery.StatusCode);
        var identity = new SubjectIdentity("reader", "reader", "Reader");
        await fixture.Service.SetRecipientGrantAsync(index.ResourceId, index.LifecycleGeneration, index.AuthorityGeneration,
            NotebookOwner, identity, DocumentAccess.Read);
        Assert.DoesNotContain(launch, await reader.GetStringAsync(location));
        using var deniedSection = await reader.SendAsync(new(HttpMethod.Head,
            $"{mount}/shared/{escapedFolder}/{Uri.EscapeDataString(firstSection)}.one"));
        Assert.Equal(HttpStatusCode.NotFound, deniedSection.StatusCode);
        await fixture.Service.SetRecipientGrantAsync(section.ResourceId, section.LifecycleGeneration, section.AuthorityGeneration,
            NotebookOwner, identity, DocumentAccess.Read);
        Assert.Contains(launch, await reader.GetStringAsync(location));

        using var duplicate = await PostNotebook(owner, folder.ToUpperInvariant(), "Other section", token, mount);
        Assert.Equal(HttpStatusCode.Conflict, duplicate.StatusCode);
        Assert.Equal(heads.Select(h => (h.ResourceId, h.ContentVersion)),
            (await fixture.Service.Provider.Documents.ListAsync(0, 100)).Select(h => (h.ResourceId, h.ContentVersion)));
    }

    [Theory]
    [InlineData("../outside", "Section")]
    [InlineData("_vti_bin", "Section")]
    [InlineData("Notebook", "Nested\\section")]
    [InlineData("Notebook", "LPT1.Notes")]
    [InlineData("Notebook", "Existing.one")]
    public async Task NotebookNamesStayWithinOneFolder(string folder, string section)
    {
        await using var fixture = await Fixture.Start(notebooks: true);
        using var client = fixture.Client();
        await fixture.SignIn(client, "writer");
        using var invalid = await PostNotebook(client, folder, section, await fixture.PageToken(client));
        Assert.Equal(HttpStatusCode.BadRequest, invalid.StatusCode);
        Assert.Empty(await fixture.Service.Provider.Documents.ListAsync(0, 100));
    }

    [Fact]
    public async Task NotebookCannotReuseAFolderWithAnInaccessibleFile()
    {
        await using var fixture = await Fixture.Start(notebooks: true);
        var other = new CellBridgeActor(new("other", "other", "Other"), CanCreate: true);
        var existing = await fixture.Service.CreateAsync("/shared/Reserved/secret.txt", [1], other);
        using var owner = fixture.Client();
        await fixture.SignIn(owner, "writer");
        using var result = await PostNotebook(owner, "Reserved", "Section", await fixture.PageToken(owner));
        Assert.Equal(HttpStatusCode.Conflict, result.StatusCode);
        Assert.DoesNotContain("secret.txt", await result.Content.ReadAsStringAsync());
        Assert.Equal(existing, Assert.Single(await fixture.Service.Provider.Documents.ListAsync(0, 100)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task FailedSectionCreationRollsBackOnlyTheUnchangedIndex(bool modifyIndex)
    {
        SectionFailureRepository? repository = null;
        await using var fixture = await Fixture.Start(notebooks: true, decorate: inner => repository = new(inner));
        var service = fixture.Service;
        if (modifyIndex)
        {
            repository!.BeforeReject = async (index, ct) =>
                await service.SetRecipientGrantAsync(index.ResourceId, index.LifecycleGeneration, index.AuthorityGeneration,
                    NotebookOwner, new("other", "other", "Other"), DocumentAccess.Read, ct);
        }
        using var owner = fixture.Client();
        await fixture.SignIn(owner, "writer");
        using var result = await PostNotebook(owner, "Notebook", "Section", await fixture.PageToken(owner));
        Assert.Equal(HttpStatusCode.Conflict, result.StatusCode);
        Assert.DoesNotContain("Open in OneNote", await result.Content.ReadAsStringAsync());
        var index = (await service.Provider.Documents.FindAsync(
            new DocumentIdentity.Resource(repository!.CreatedIndex!.ResourceId, IncludeDeleted: true)))!;
        Assert.Equal(!modifyIndex, index.IsDeleted);
        var live = await service.Provider.Documents.ListAsync(0, 100);
        if (modifyIndex) Assert.Equal(DocumentAccess.Read, Assert.Single(live).Security.Grants["other"]);
        else Assert.Empty(live);
    }

    [Fact]
    public async Task LostSectionCreateReplyPreservesTheCommittedNotebook()
    {
        await using var fixture = await Fixture.Start(notebooks: true,
            decorate: inner => new SectionFailureRepository(inner) { LoseReply = true });
        using var owner = fixture.Client();
        await fixture.SignIn(owner, "writer");
        using var result = await PostNotebook(owner, "Notebook", "Section", await fixture.PageToken(owner));
        Assert.Equal(HttpStatusCode.ServiceUnavailable, result.StatusCode);
        Assert.Contains("Refresh the library before retrying", await result.Content.ReadAsStringAsync());
        var stored = await fixture.Service.Provider.Documents.ListAsync(0, 100);
        Assert.Equal(2, stored.Count);
        Assert.Contains("onenote:https://office.example/shared/Notebook/", await owner.GetStringAsync("/library"));
    }

    private static Task<HttpResponseMessage> PostNotebook(HttpClient client, string folder, string section, string? token,
        string mount = "")
    {
        var fields = new Dictionary<string, string> { ["NotebookName"] = folder, ["SectionName"] = section };
        if (token is not null) fields["__RequestVerificationToken"] = token;
        return client.PostAsync(mount + "/library?handler=CreateNotebook", new FormUrlEncodedContent(fields));
    }

    private static async Task<OneNoteOnlineHeader> ReadOneNoteHeader(CellBridgeDocumentService service, DocumentHead head)
    {
        var request = new FsshttpbCellRequest();
        var header = new CellId(new(1, new Guid("84DEFAB9-AAA3-4A0D-A3A8-520C77AC7073")),
            new(1, new Guid("111E4CF3-7FEF-4087-AF6A-B9544ACD334D")));
        request.SubRequests.Add(new(RequestTypes.QueryChanges) { RequestId = 1,
            Data = new QueryChangesSubRequestData { CellId = header, IncludeCellChanges = true, IncludeStorageManifest = true } });
        var result = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, request,
            new Dictionary<string, string>(), NotebookOwner);
        var data = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(result.Response.SubResponses).Data);
        return OneNoteOnlineStore.ReadHeaderCell(result.Response.DataElementPackage!.DataElements, data.StorageIndexExtendedGuid);
    }

    private sealed class SectionFailureRepository(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        public DocumentHead? CreatedIndex { get; private set; }
        public bool LoseReply { get; init; }
        public Func<DocumentHead, CancellationToken, Task>? BeforeReject { get; set; }

        public override async ValueTask<CreateResult> CreateAsync(PreparedDocumentCreate create, CancellationToken ct = default)
        {
            if (create.Head.Package.HostFileExtension == ".one")
            {
                if (LoseReply)
                {
                    await base.CreateAsync(create, ct);
                    throw new StorageUnavailableException("The reply was lost after section creation.");
                }
                if (BeforeReject is not null) await BeforeReject(CreatedIndex!, ct);
                return new(false, null);
            }
            var result = await base.CreateAsync(create, ct);
            if (result.Created && create.Head.Package.HostFileExtension == ".onetoc2") CreatedIndex = result.Current;
            return result;
        }
    }
}
