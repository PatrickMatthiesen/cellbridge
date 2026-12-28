using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using static CellBridge.Tests.OneNoteEditFixture;

namespace CellBridge.WebDemo.Tests;

public sealed partial class LibraryIntegrationTests
{
    [Theory]
    [InlineData("Café #1.one", OneNoteOnlineKind.Section)]
    [InlineData("Open Notebook.onetoc2", OneNoteOnlineKind.TableOfContents)]
    public async Task HistoryLinksDownloadStandaloneOneNoteFilesUnderPathBase(string filename, OneNoteOnlineKind kind)
    {
        const string mount = "/office";
        await using var fixture = await Fixture.Start(mount: mount, mapProtocol: true);
        var source = kind == OneNoteOnlineKind.Section
            ? OneNoteOnlineFactory.CreateSection(filename)
            : OneNoteOnlineFactory.CreateTableOfContents(filename);
        var head = (await fixture.Service.CreateOneNoteFileAsync("/shared/Notebook/" + Uri.EscapeDataString(filename),
            source, NotebookOwner))!;
        using var owner = fixture.Client();
        await fixture.SignIn(owner, "writer", mount: mount);

        var path = HistoryPage(head, mount);
        var library = await owner.GetStringAsync(mount + "/library");
        Assert.Contains($"href=\"{path}\">Saved history", library);
        using var history = await owner.GetAsync(path);
        Assert.Equal(HttpStatusCode.OK, history.StatusCode);
        Assert.True(history.Headers.CacheControl!.NoStore);
        var html = await history.Content.ReadAsStringAsync();
        Assert.Contains($"<h2 class=\"history-filename\">{filename}</h2>", WebUtility.HtmlDecode(html));
        Assert.Contains($"src=\"{mount}/js/library-history.js", html);
        Assert.Contains(kind == OneNoteOnlineKind.Section ? "Page Versions" : "table of contents", html);
        Assert.Equal(kind == OneNoteOnlineKind.Section, html.Contains("previous page versions can sync", StringComparison.Ordinal));
        Assert.DoesNotContain("writer", html);
        Assert.Contains($"download=\"{filename}\"", WebUtility.HtmlDecode(html));
        using var script = await owner.GetAsync($"{mount}/js/library-history.js");
        Assert.Equal(HttpStatusCode.OK, script.StatusCode);

        var download = DownloadPath(html, head.LatestRevisionNumber);
        Assert.Equal($"{mount}/_cellbridge/history/{head.ResourceId:D}/{head.LifecycleGeneration}/{head.LatestRevisionNumber}", download);
        using var response = await owner.GetAsync(download);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal("attachment", response.Content.Headers.ContentDisposition!.DispositionType);
        var offline = ReadStandalone(await response.Content.ReadAsByteArrayAsync(), filename);
        Assert.Equal(kind, offline.Kind);
        Assert.Equal(OneNoteOnlineStore.Read(source).Header, offline.Header);
    }

    [Fact]
    public async Task HistoryAndDownloadsRequireCurrentDocumentReadAccess()
    {
        await using var fixture = await Fixture.Start(mapProtocol: true);
        var service = fixture.Service;
        var head = (await service.CreateAsync("/shared/Private.txt", Encoding.UTF8.GetBytes("private"), NotebookOwner))!;
        using var owner = fixture.Client();
        using var reader = fixture.Client();
        await fixture.SignIn(owner, "writer");
        var page = HistoryPage(head);
        var download = DownloadPath(await owner.GetStringAsync(page), 1);
        using var anonymous = await reader.GetAsync(page);
        Assert.Equal(HttpStatusCode.Redirect, anonymous.StatusCode);
        await fixture.SignIn(reader, "reader", canCreate: false);
        await AssertUnavailable();

        var recipient = new SubjectIdentity("reader", "reader", "Reader");
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await service.SetRecipientGrantAsync(head.ResourceId,
            head.LifecycleGeneration, head.AuthorityGeneration, NotebookOwner, recipient, DocumentAccess.Read));
        Assert.Contains("Private.txt", await reader.GetStringAsync(page));
        Assert.Equal("private", await reader.GetStringAsync(download));

        var granted = await service.GetDocumentMetadataAsync(head.ResourceId, NotebookOwner);
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await service.SetRecipientGrantAsync(head.ResourceId,
            head.LifecycleGeneration, granted.AuthorityGeneration, NotebookOwner, recipient, DocumentAccess.None));
        await AssertUnavailable();

        var current = await service.GetDocumentMetadataAsync(head.ResourceId, NotebookOwner);
        Assert.Equal(DocumentDeletionStatus.Deleted,
            await service.DeleteDocumentAsync(head.ResourceId, head.LifecycleGeneration, current.StateVersion, NotebookOwner));
        using var deletedPage = await owner.GetAsync(page);
        using var deletedDownload = await owner.GetAsync(download);
        Assert.Equal(HttpStatusCode.NotFound, deletedPage.StatusCode);
        Assert.Equal(HttpStatusCode.NotFound, deletedDownload.StatusCode);

        async Task AssertUnavailable()
        {
            using var history = await reader.GetAsync(page);
            Assert.Equal(HttpStatusCode.NotFound, history.StatusCode);
            Assert.DoesNotContain("Private.txt", await history.Content.ReadAsStringAsync());
            using var status = await reader.SendAsync(new(HttpMethod.Head, download));
            using var bytes = await reader.GetAsync(download);
            Assert.Equal(HttpStatusCode.NotFound, status.StatusCode);
            Assert.Equal(HttpStatusCode.NotFound, bytes.StatusCode);
        }
    }

    [Fact]
    public async Task HistoryListsPendingStagesWithoutOpeningThemAndEarlierCompleteSectionDownloads()
    {
        var content = new HistoryContentStore();
        var storage = new StorageProvider(new InMemoryDocumentRepository(content), content);
        await using var fixture = await Fixture.Start(storage: storage, mapProtocol: true);
        var service = fixture.Service;
        var edit = new SectionEdit(withHistory: true);
        var head = (await service.CreateOneNoteFileAsync("/shared/Notebook/Notes.one", edit.Before.Graph, NotebookOwner))!;
        var linked = await Put(Upload([edit.SectionMapping, edit.SectionRevisionMapping], [],
            edit.SectionRevision, edit.SectionGroup, edit.SectionHead));
        var pending = await Put(Upload([edit.PageMapping, edit.PageRevisionMapping], [],
            edit.PageRevision, edit.PageGroup, edit.PageHead));
        var complete = await Put(edit.HistoryUpload());
        using var owner = fixture.Client();
        await fixture.SignIn(owner, "writer");

        var reads = content.Reads;
        var html = await owner.GetStringAsync(HistoryPage(head));
        Assert.Equal(reads, content.Reads);
        Assert.Equal(new[] { complete, pending, linked, head.LatestRevisionNumber }, RevisionNumbers(html));
        Assert.Equal(4, Regex.Matches(html, "data-check-export=\"true\"").Count);
        Assert.Contains("Check download", html);
        Assert.DoesNotContain("Restore", html);

        using var incompleteStatus = await owner.SendAsync(new(HttpMethod.Head, DownloadPath(html, pending)));
        using var incompleteDownload = await owner.GetAsync(DownloadPath(html, pending));
        Assert.Equal(HttpStatusCode.Conflict, incompleteStatus.StatusCode);
        Assert.Equal(HttpStatusCode.Conflict, incompleteDownload.StatusCode);
        Assert.Empty(await incompleteDownload.Content.ReadAsByteArrayAsync());
        using var previousStatus = await owner.SendAsync(new(HttpMethod.Head, DownloadPath(html, head.LatestRevisionNumber)));
        Assert.Equal(HttpStatusCode.OK, previousStatus.StatusCode);
        var previous = await owner.GetByteArrayAsync(DownloadPath(html, head.LatestRevisionNumber));
        Assert.Equal(edit.Before.Header, ReadStandalone(previous, "Notes.one").Header);
        using var laterStatus = await owner.SendAsync(new(HttpMethod.Head, DownloadPath(html, complete)));
        Assert.Equal(HttpStatusCode.OK, laterStatus.StatusCode);
        Assert.Equal(complete, (await service.GetDocumentMetadataAsync(head.ResourceId, NotebookOwner)).LatestRevisionNumber);

        async Task<ulong> Put((PutChangesSubRequestData Put, DataElement[] Elements) upload)
        {
            var request = new FsshttpbCellRequest { DataElementPackage = new() { DataElements = [.. upload.Elements] } };
            request.SubRequests.Add(new(RequestTypes.PutChanges) { RequestId = 7, Data = upload.Put });
            var result = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, request,
                new Dictionary<string, string>(), NotebookOwner);
            Assert.Single(result.AcceptedSaves);
            return result.State.LatestRevisionNumber;
        }
    }

    [Fact]
    public async Task HistoryPagesAreBoundedAndCursorsAreScopedToTheReaderFileAndRevisionWindow()
    {
        const string mount = "/office";
        await using var fixture = await Fixture.Start(mount: mount, mapProtocol: true);
        var service = fixture.Service;
        var head = (await service.CreateAsync("/shared/Page.txt", Encoding.UTF8.GetBytes("Revision 1"), NotebookOwner))!;
        var other = (await service.CreateAsync("/shared/Other.txt", Encoding.UTF8.GetBytes("other"), NotebookOwner))!;
        for (var revision = 2; revision <= 27; revision++)
            await Save(revision);
        using var owner = fixture.Client();
        using var reader = fixture.Client();
        await fixture.SignIn(owner, "writer", mount: mount);
        await fixture.SignIn(reader, "reader", canCreate: false, mount: mount);
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await service.SetRecipientGrantAsync(head.ResourceId,
            head.LifecycleGeneration, head.AuthorityGeneration, NotebookOwner, new("reader", "reader", "Reader"), DocumentAccess.Read));

        var path = HistoryPage(head, mount);
        var first = await owner.GetStringAsync(path);
        Assert.Equal(Enumerable.Range(3, 25).Reverse().Select(number => (ulong)number), RevisionNumbers(first));
        var next = WebUtility.HtmlDecode(Regex.Match(first, "rel=\"next\" href=\"([^\"]+)\"").Groups[1].Value);
        Assert.StartsWith(path + "?cursor=", next);
        var second = await owner.GetStringAsync(next);
        Assert.Equal(new ulong[] { 2, 1 }, RevisionNumbers(second));
        Assert.DoesNotContain("Older revisions", second);
        Assert.Contains($"href=\"{path}\">First page", second);
        Assert.Equal("Revision 1", await owner.GetStringAsync(DownloadPath(second, 1)));

        using var wrongSubject = await reader.GetAsync(next);
        Assert.Equal(HttpStatusCode.BadRequest, wrongSubject.StatusCode);
        using var wrongResource = await owner.GetAsync(HistoryPage(other, mount) + next[path.Length..]);
        Assert.Equal(HttpStatusCode.BadRequest, wrongResource.StatusCode);
        using var malformed = await owner.GetAsync(path + "?cursor=bogus");
        Assert.Equal(HttpStatusCode.BadRequest, malformed.StatusCode);
        await Save(28);
        using var stale = await owner.GetAsync(next);
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        Assert.Contains("Start again from the first page", await stale.Content.ReadAsStringAsync());
        using var wrongGeneration = await owner.GetAsync(DownloadPath(second, 1).Replace(
            $"/{head.LifecycleGeneration}/1", $"/{head.LifecycleGeneration + 1}/1", StringComparison.Ordinal));
        Assert.Equal(HttpStatusCode.NotFound, wrongGeneration.StatusCode);

        async Task Save(int revision)
        {
            using var bytes = new MemoryStream(Encoding.UTF8.GetBytes($"Revision {revision}"));
            await service.SaveWholeFileIfCurrentAsync(head.ResourceId, bytes, $"save-{revision}", NotebookOwner,
                head.LifecycleGeneration, (ulong)(revision - 1));
        }
    }

    private static string HistoryPage(DocumentHead head, string mount = "") => $"{mount}/library/history/{head.ResourceId:D}";

    private static OneNoteOnlineStore ReadStandalone(byte[] bytes, string filename) =>
        OneNoteOnlineStore.Read(OneNoteStandaloneReader.Read(bytes, filename), OneNoteOnlineReadProfile.OneDrive);

    private static string DownloadPath(string html, ulong revision)
    {
        var match = Regex.Match(html, $"href=\"([^\"]+)\" download=\"[^\"]+\"\\s+aria-label=\"Download revision {revision}\"");
        Assert.True(match.Success, $"Expected a download link to revision {revision}.");
        return WebUtility.HtmlDecode(match.Groups[1].Value);
    }

    private static IEnumerable<ulong> RevisionNumbers(string html) =>
        Regex.Matches(html, "<strong>Revision ([0-9]+)</strong>").Select(match => ulong.Parse(match.Groups[1].Value));

    private sealed class HistoryContentStore : IContentStore
    {
        private readonly InMemoryContentStore inner = new();
        private int reads;
        public int Reads => Volatile.Read(ref reads);
        public bool Durable => inner.Durable;
        public bool Shared => inner.Shared;

        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default) =>
            inner.WriteAsync(source, cancellationToken);

        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default)
        {
            Interlocked.Increment(ref reads);
            return inner.OpenReadAsync(handle, cancellationToken);
        }
    }
}
