using System.Net;
using System.Net.Http.Headers;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.TestFixtures;
using Microsoft.AspNetCore.Builder;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    private const string ExplicitWordDownload = WordPath + "?download=true";

    private sealed class DownloadPolicy : ICellBridgeAuthorizationPolicy
    {
        public string PolicyDomain => "tests:downloads";
        public DocumentAuthorizationBinding BindNewDocument(Guid resourceId) => new(PolicyDomain, 1, 1);
        public ICellBridgeAuthorizationSnapshot Resolve(DocumentAuthorizationView state) =>
            new Snapshot(state.ResourceId, state.Security.AuthorizationPolicy!);

        private sealed record Snapshot(Guid ResourceId, DocumentAuthorizationBinding Binding) : ICellBridgeAuthorizationSnapshot
        {
            public DocumentAccess Evaluate(string subject) => subject switch
            {
                "tests:writer" => DocumentAccess.Read | DocumentAccess.Write,
                "tests:reader" => DocumentAccess.Read,
                "tests:other" when Binding.Revision == 1 => DocumentAccess.Read,
                _ => DocumentAccess.None
            };
        }
    }

    [Fact]
    public async Task Word_copy_uses_current_permissions_after_a_policy_change_without_rejoining()
    {
        await using var fixture = await Fixture.StartAsync(documentPath: WordPath, clock: new TicketClock(),
            originalWorkbook: MinimalDocx.Create(OriginalWordText), policy: new DownloadPolicy());
        using var owner = fixture.Client("writer");
        using var reader = fixture.Client("reader");
        using var revoked = fixture.Client("other");
        using var ocs = fixture.Client();
        await using var native = await OpenWordWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinWordAsync(ocs, ticket, native.ClientId.ToString("B"));
        var (snapshot, blobs) = await GetRevisionAsync(ocs, ticket, writer, WordPoll());
        await AcceptWordDownloadEditAsync(ocs, ticket, writer, snapshot.GetProperty("NewRevisionId"),
            EditWord(ReadWordDocument(PresentationParts(snapshot), blobs)));
        var expected = await revoked.GetByteArrayAsync(ExplicitWordDownload);
        AssertSavedWordPackage(fixture.Workbook, expected);
        var head = await ReadWordDownloadHeadAsync(fixture);
        var policy = head.Security.AuthorizationPolicy!;
        Assert.True(await fixture.Documents.UpdateAuthorizationAsync(head.ResourceId, policy, policy with { Revision = 2 }));
        using var denied = await revoked.GetAsync(ExplicitWordDownload);
        Assert.Equal(HttpStatusCode.NotFound, denied.StatusCode);
        Assert.Null(denied.Headers.ETag);
        Assert.Equal(expected, await reader.GetByteArrayAsync(ExplicitWordDownload));
        Assert.True((await ReadWordDownloadRoomAsync(fixture)).Pending);
    }

    [Fact]
    public async Task Word_attachment_projects_latest_accepted_edit_for_a_reader_without_publishing()
    {
        var historicalPackage = MinimalDocx.Create("Historical Word text");
        var publishedPackage = MinimalDocx.Create(OriginalWordText);
        await using var fixture = await StartWordAsync(historicalPackage, new TicketClock());
        await fixture.PublishAsync(publishedPackage);
        await fixture.SetAccessAsync([KeyValuePair.Create("tests:reader", DocumentAccess.Read)]);
        using var owner = fixture.Client("writer");
        using var reader = fixture.Client("reader");
        using var ocs = fixture.Client();
        await using var native = await OpenWordWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinWordAsync(ocs, ticket, native.ClientId.ToString("B"));
        var (snapshot, blobs) = await GetRevisionAsync(ocs, ticket, writer, WordPoll());
        var original = ReadWordDocument(PresentationParts(snapshot), blobs);
        var earlier = original with { Paragraphs = [new([new("Earlier accepted Word edit")])] };
        var firstEdit = await AcceptWordDownloadEditAsync(ocs, ticket, writer, snapshot.GetProperty("NewRevisionId"), earlier);
        await AcceptWordDownloadEditAsync(ocs, ticket, writer, firstEdit, EditWord(original));

        var before = await ReadWordDownloadRoomAsync(fixture);
        var head = await ReadWordDownloadHeadAsync(fixture);
        Assert.True(before.Pending);

        using var published = await reader.GetAsync(WordPath);
        Assert.Equal(HttpStatusCode.OK, published.StatusCode);
        Assert.Equal(publishedPackage, await published.Content.ReadAsByteArrayAsync());
        Assert.Null(published.Content.Headers.ContentDisposition);
        var publishedTag = Assert.IsType<EntityTagHeaderValue>(published.Headers.ETag);

        using var request = new HttpRequestMessage(HttpMethod.Get, ExplicitWordDownload);
        request.Headers.IfNoneMatch.Add(publishedTag);
        using var projected = await reader.SendAsync(request);
        Assert.Equal(HttpStatusCode.OK, projected.StatusCode);
        Assert.Equal("attachment", projected.Content.Headers.ContentDisposition?.DispositionType);
        Assert.Equal("mini.docx", projected.Content.Headers.ContentDisposition?.FileNameStar);
        Assert.Equal(published.Content.Headers.ContentType, projected.Content.Headers.ContentType);
        Assert.Null(projected.Content.Headers.LastModified);
        var projectedTag = Assert.IsType<EntityTagHeaderValue>(projected.Headers.ETag);
        Assert.False(projectedTag.IsWeak);
        Assert.NotEqual(publishedTag, projectedTag);
        var projectedPackage = await projected.Content.ReadAsByteArrayAsync();
        AssertSavedWordPackage(publishedPackage, projectedPackage);

        using var conditional = new HttpRequestMessage(HttpMethod.Get, ExplicitWordDownload);
        conditional.Headers.IfNoneMatch.Add(projectedTag);
        using var unchanged = await reader.SendAsync(conditional);
        Assert.Equal(HttpStatusCode.NotModified, unchanged.StatusCode);
        Assert.Equal(projectedTag, unchanged.Headers.ETag);
        Assert.Empty(await unchanged.Content.ReadAsByteArrayAsync());

        using var range = new HttpRequestMessage(HttpMethod.Get, ExplicitWordDownload);
        range.Headers.Range = new(12, 193);
        range.Headers.IfRange = new(projectedTag);
        using var partial = await reader.SendAsync(range);
        Assert.Equal(HttpStatusCode.PartialContent, partial.StatusCode);
        Assert.Equal(projectedTag, partial.Headers.ETag);
        Assert.Equal(new ContentRangeHeaderValue(12, 193, projectedPackage.Length), partial.Content.Headers.ContentRange);
        Assert.Equal(projectedPackage[12..194], await partial.Content.ReadAsByteArrayAsync());

        using var staleRange = new HttpRequestMessage(HttpMethod.Get, ExplicitWordDownload);
        staleRange.Headers.Range = new(12, 193);
        staleRange.Headers.IfRange = new(publishedTag);
        using var complete = await reader.SendAsync(staleRange);
        Assert.Equal(HttpStatusCode.OK, complete.StatusCode);
        Assert.Equal(projectedPackage, await complete.Content.ReadAsByteArrayAsync());

        foreach (var path in new[] { WordPath, ExplicitWordDownload })
        {
            using var headRequest = new HttpRequestMessage(HttpMethod.Head, path);
            using var metadata = await reader.SendAsync(headRequest);
            Assert.Equal(HttpStatusCode.OK, metadata.StatusCode);
            Assert.Equal(publishedTag, metadata.Headers.ETag);
            Assert.Equal(publishedPackage.Length, metadata.Content.Headers.ContentLength);
            Assert.Empty(await metadata.Content.ReadAsByteArrayAsync());
        }
        Assert.Equal(publishedPackage, await reader.GetByteArrayAsync(WordPath));

        var history = $"/_cellbridge/history/{head.ResourceId:D}/{head.LifecycleGeneration}/1?download=true";
        Assert.Equal(historicalPackage, await reader.GetByteArrayAsync(history));
        using var stranger = fixture.Client("stranger");
        using var denied = await stranger.GetAsync(ExplicitWordDownload);
        Assert.Equal(HttpStatusCode.NotFound, denied.StatusCode);
        Assert.Null(denied.Headers.ETag);
        using var unauthenticated = await ocs.GetAsync(ExplicitWordDownload);
        Assert.Equal(HttpStatusCode.Unauthorized, unauthenticated.StatusCode);
        Assert.Null(unauthenticated.Headers.ETag);

        Assert.Equal(head, await ReadWordDownloadHeadAsync(fixture));
        Assert.Equal(before, await ReadWordDownloadRoomAsync(fixture));
    }

    public sealed partial class OcsPerformanceTests
    {
        [Fact]
        public async Task Concurrent_Word_downloads_agree_on_the_projected_package_and_validator()
        {
            const int requestCount = 4;
            var waiting = 0;
            var released = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            var clock = new TicketClock();
            var content = new CountingContent(new InMemoryContentStore());
            var provider = new StorageProvider(new InMemoryDocumentRepository(content, clock: clock), content);
            await using var writerHost = await Fixture.StartAsync(documentPath: WordPath,
                originalWorkbook: MinimalDocx.Create(OriginalWordText), clock: clock, provider: provider);
            using var owner = writerHost.Client("writer");
            using var ocs = writerHost.Client();
            await using var native = await OpenWordWriterAsync(owner);
            var ticket = await writerHost.GetTicketAsync(owner);
            var writer = await JoinWordAsync(ocs, ticket, native.ClientId.ToString("B"));
            var (snapshot, blobs) = await GetRevisionAsync(ocs, ticket, writer, WordPoll());
            await AcceptWordDownloadEditAsync(ocs, ticket, writer, snapshot.GetProperty("NewRevisionId"),
                EditWord(ReadWordDocument(PresentationParts(snapshot), blobs)));
            var before = await ReadWordDownloadRoomAsync(writerHost);
            var head = await ReadWordDownloadHeadAsync(writerHost);
            Assert.True(before.Pending);

            await using var downloader = await Fixture.StartAsync(shared: writerHost, clock: clock, configureApp: app =>
                app.Use(async (context, next) =>
                {
                    if (context.Request.Query["download"] == "true")
                    {
                        if (Interlocked.Increment(ref waiting) == requestCount) released.SetResult();
                        await released.Task.WaitAsync(TimeSpan.FromSeconds(10), context.RequestAborted);
                    }
                    await next(context);
                }));
            using var reader = downloader.Client("writer");
            var initial = content.Snapshot();
            var downloads = await Task.WhenAll(Enumerable.Range(0, requestCount).Select(async _ =>
            {
                using var response = await reader.GetAsync(ExplicitWordDownload);
                Assert.Equal(HttpStatusCode.OK, response.StatusCode);
                return (Tag: Assert.IsType<EntityTagHeaderValue>(response.Headers.ETag),
                    Package: await response.Content.ReadAsByteArrayAsync());
            }));
            var cost = content.Snapshot() - initial;
            Assert.Equal(0, cost.Writes);
            Assert.InRange(cost.Reads, 1, 4 * requestCount);
            Assert.InRange(cost.BytesRead, 1, 64 * 1024);

            AssertSavedWordPackage(writerHost.Workbook, downloads[0].Package);
            foreach (var download in downloads.Skip(1))
            {
                Assert.Equal(downloads[0].Tag, download.Tag);
                Assert.Equal(downloads[0].Package, download.Package);
            }
            Assert.Equal(head, await ReadWordDownloadHeadAsync(writerHost));
            Assert.Equal(before, await ReadWordDownloadRoomAsync(writerHost));
        }
    }

    [Fact]
    public async Task Clean_Word_attachment_reuses_the_published_bytes_and_validator()
    {
        var (host, opens) = await StartPeerManifestHostAsync(WordPath, MinimalDocx.Create(OriginalWordText), new TicketClock());
        await using var fixture = host;
        using var owner = fixture.Client("writer");
        using var published = await owner.GetAsync(WordPath);
        await AssertPublishedAttachmentAsync();

        await using var native = await OpenWordWriterAsync(owner);
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        await JoinWordAsync(ocs, ticket, native.ClientId.ToString("B"));
        var room = await ReadWordDownloadRoomAsync(fixture);
        Assert.False(room.Pending);
        await AssertPublishedAttachmentAsync();
        Assert.Equal(room, await ReadWordDownloadRoomAsync(fixture));

        async Task AssertPublishedAttachmentAsync()
        {
            using var download = await owner.GetAsync(ExplicitWordDownload);
            Assert.Equal(HttpStatusCode.OK, download.StatusCode);
            Assert.Equal("attachment", download.Content.Headers.ContentDisposition?.DispositionType);
            Assert.Equal(Assert.IsType<EntityTagHeaderValue>(published.Headers.ETag), download.Headers.ETag);
            Assert.Equal(published.Content.Headers.LastModified, download.Content.Headers.LastModified);
            Assert.Equal(fixture.Workbook, await download.Content.ReadAsByteArrayAsync());
            var before = opens.Count;
            using var conditional = new HttpRequestMessage(HttpMethod.Get, ExplicitWordDownload);
            conditional.Headers.IfNoneMatch.Add(published.Headers.ETag!);
            using var unchanged = await owner.SendAsync(conditional);
            Assert.Equal(HttpStatusCode.NotModified, unchanged.StatusCode);
            Assert.Equal(before, opens.Count);
        }
    }

    private static async Task<JsonElement> AcceptWordDownloadEditAsync(HttpClient client, Ticket ticket, Session writer,
        JsonElement revision, OcsWordDocument edit)
    {
        var parts = CreateWordStreams(edit);
        await StageAsync(client, ticket, writer, parts);
        return AssertNextRevision(revision, await AcceptUpdateAsync(client, ticket, writer, WordUpdate(revision, parts)));
    }

    private static async Task<CollaborationState> ReadWordDownloadRoomAsync(Fixture fixture) =>
        Assert.IsType<CollaborationState>((await fixture.Services.GetRequiredService<ICollaborationRepository>()
            .ReadCollaborationAsync(fixture.Head.ResourceId, after: null)).State);

    private static async Task<DocumentHead> ReadWordDownloadHeadAsync(Fixture fixture) =>
        Assert.IsType<DocumentControlRead>(await fixture.Documents.Provider.Documents.ReadControlAsync(fixture.Head.ResourceId)).Head;
}
