using System.Net;
using System.Text.Json;
using System.Threading.Channels;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    private const int ConcurrentManifestPolls = 8;

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Cold_revision_poll_reselects_the_manifest_after_another_host_checkpoints(bool concurrentReader)
    {
        var (document, content) = await SeedLegacyManifestAsync();
        await using var writerHost = await StartManifestHostAsync(document);
        await using var coldHost = await Fixture.StartAsync(shared: writerHost);
        using var owner = writerHost.Client("writer");
        using var writerOcs = writerHost.Client();
        using var coldOcs = coldHost.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await writerHost.GetTicketAsync(owner);
        var writer = await JoinAsync(writerOcs, ticket, excel.ClientId.ToString("B"));
        var (initial, _) = await GetRevisionAsync(writerOcs, ticket, writer);
        var prefix = Guid.NewGuid();
        var (live, _) = await AcceptPendingCellEditAsync(writerOcs, ticket, writer, initial.GetProperty("NewRevisionId"), prefix);

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        using var request = RevisionRequest(ticket, writer);
        content.PauseNextRead();
        var poll = SendOcsRequestAsync(coldOcs, request, timeout.Token);
        JsonElement checkpoint;
        ZipMember publishedPart;
        try
        {
            await content.ReadStarted.WaitAsync(timeout.Token);
            using (await coldHost.Services.GetRequiredService<OcsRoomRegistry>().EnterAsync(document.Head.ResourceId, timeout.Token))
                Assert.False(poll.IsCompleted);

            checkpoint = await SendPendingCellCheckpointAsync(writerOcs, ticket, writer, live, prefix).WaitAsync(timeout.Token);
            var published = await owner.GetByteArrayAsync(WorkbookPath, timeout.Token);
            publishedPart = ReadZipMember(published, WorkbookPart);
            if (concurrentReader)
            {
                using var otherRequest = RevisionRequest(ticket, writer);
                var (other, otherBlobs) = await SendOcsRequestAsync(coldOcs, otherRequest, timeout.Token);
                Assert.True(JsonElement.DeepEquals(checkpoint, other.GetProperty("NewRevisionId")));
                AssertWorkbookBlob(other, otherBlobs, publishedPart);
                Assert.False(poll.IsCompleted);
            }
        }
        finally { content.Resume(); }

        var (revision, blobs) = await poll.WaitAsync(timeout.Token);
        Assert.True(JsonElement.DeepEquals(checkpoint, revision.GetProperty("NewRevisionId")));
        AssertWorkbookBlob(revision, blobs, publishedPart);
        Assert.NotEqual(GetWorkbookValue(initial).GetProperty("BlobReference").GetString(),
            GetWorkbookValue(revision).GetProperty("BlobReference").GetString());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Simultaneous_cold_polls_share_one_manifest_read_and_return_their_own_blobs(bool blobsFirst)
    {
        var (document, content) = await SeedLegacyManifestAsync();
        await using var seed = await StartManifestHostAsync(document);
        var probe = new ManifestPollProbe();
        await using var cold = await StartManifestHostAsync(document, probe);
        using var owner = seed.Client("writer");
        using var warmOcs = seed.Client();
        using var coldOcs = cold.Client();
        var ticket = await seed.GetTicketAsync(owner);
        var session = await JoinAsync(warmOcs, ticket);
        var (baseline, _) = await GetRevisionAsync(warmOcs, ticket, session);
        var reference = GetWorkbookValue(baseline).GetProperty("BlobReference").GetString()!;
        var workbook = ReadZipMember(document.Workbook, WorkbookPart);

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        var polls = new Task<(JsonElement Control, List<Blob> Blobs)>[ConcurrentManifestPolls];
        int before = content.Opens;
        content.PauseNextRead();
        try
        {
            for (int i = 0; i < polls.Length; i++)
            {
                polls[i] = PollAsync(IsBlobPoll(i));
                await probe.WaitForPendingPollAsync(timeout.Token);
                if (i == 0) await content.ReadStarted.WaitAsync(timeout.Token);
            }
            Assert.Equal(before + 1, content.Opens);
            using (await cold.Services.GetRequiredService<OcsRoomRegistry>().EnterAsync(document.Head.ResourceId, timeout.Token))
                Assert.All(polls, poll => Assert.False(poll.IsCompleted));
        }
        finally { content.Resume(); }

        var replies = await Task.WhenAll(polls).WaitAsync(timeout.Token);
        for (int i = 0; i < replies.Length; i++)
        {
            var (control, blobs) = replies[i];
            if (IsBlobPoll(i))
                AssertPollBlob(blobs, reference, workbook.Payload);
            else
            {
                Assert.True(JsonElement.DeepEquals(baseline.GetProperty("NewRevisionId"), control.GetProperty("NewRevisionId")));
                AssertWorkbookBlob(control, blobs, workbook);
            }
        }

        // Warm polls measure the payload reads for each response shape. The
        // cold batch must have incurred just one extra content open in total.
        int afterCold = content.Opens;
        await PollAsync(getBlobs: false);
        await PollAsync(getBlobs: true);
        int responseOpensPerPair = content.Opens - afterCold;
        Assert.Equal(1 + polls.Length / 2 * responseOpensPerPair, afterCold - before);

        bool IsBlobPoll(int i) => (i % 2 == 0) == blobsFirst;

        async Task<(JsonElement Control, List<Blob> Blobs)> PollAsync(bool getBlobs)
        {
            using var request = getBlobs ? PollBlobRequest(ticket, session, reference) : RevisionRequest(ticket, session);
            return await SendOcsRequestAsync(coldOcs, request, timeout.Token);
        }
    }

    [Fact]
    public async Task Canceling_the_first_cold_poll_leaves_the_manifest_load_available_to_another_poll()
    {
        var (document, content) = await SeedLegacyManifestAsync();
        await using var seed = await StartManifestHostAsync(document);
        var probe = new ManifestPollProbe();
        await using var cold = await StartManifestHostAsync(document, probe);
        using var owner = seed.Client("writer");
        using var warmOcs = seed.Client();
        using var coldOcs = cold.Client();
        var ticket = await seed.GetTicketAsync(owner);
        var session = await JoinAsync(warmOcs, ticket);
        var (baseline, _) = await GetRevisionAsync(warmOcs, ticket, session);
        var reference = GetWorkbookValue(baseline).GetProperty("BlobReference").GetString()!;

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        using var canceled = CancellationTokenSource.CreateLinkedTokenSource(timeout.Token);
        using var first = RevisionRequest(ticket, session);
        using var second = PollBlobRequest(ticket, session, reference);
        int before = content.Opens;
        content.PauseNextRead();
        var firstResponse = coldOcs.SendAsync(first, canceled.Token);
        Task<(JsonElement Control, List<Blob> Blobs)> surviving;
        try
        {
            var firstPoll = await probe.WaitForPendingPollAsync(timeout.Token);
            await content.ReadStarted.WaitAsync(timeout.Token);
            surviving = SendOcsRequestAsync(coldOcs, second, timeout.Token);
            var secondPoll = await probe.WaitForPendingPollAsync(timeout.Token);

            canceled.Cancel();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => firstPoll.WaitAsync(timeout.Token));
            Assert.True(firstPoll.IsCanceled);
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => firstResponse.WaitAsync(timeout.Token));
            Assert.True(firstResponse.IsCanceled);
            Assert.False(secondPoll.IsCompleted);
            Assert.Equal(before + 1, content.Opens);
        }
        finally { content.Resume(); }

        var (_, blobs) = await surviving.WaitAsync(timeout.Token);
        AssertPollBlob(blobs, reference, ReadZipMember(document.Workbook, WorkbookPart).Payload);
    }

    [Fact]
    public async Task A_cold_poll_rechecks_its_own_grant_after_the_shared_manifest_load()
    {
        var (document, content) = await SeedLegacyManifestAsync();
        await using var seed = await StartManifestHostAsync(document);
        var probe = new ManifestPollProbe();
        await using var cold = await StartManifestHostAsync(document, probe);
        using var owner = seed.Client("writer");
        using var editor = seed.Client("editor");
        using var warmOcs = seed.Client();
        using var coldOcs = cold.Client();
        await seed.SetEditorAccessAsync(DocumentAccess.Read);
        var writerTicket = await seed.GetTicketAsync(owner);
        var writer = await JoinAsync(warmOcs, writerTicket);
        var editorTicket = await seed.GetTicketAsync(editor);
        var reader = await JoinAsync(warmOcs, editorTicket, "editor");
        var (baseline, _) = await GetRevisionAsync(warmOcs, writerTicket, writer);
        var reference = GetWorkbookValue(baseline).GetProperty("BlobReference").GetString()!;

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        using var first = RevisionRequest(writerTicket, writer);
        using var second = PollBlobRequest(editorTicket, reader, reference);
        int before = content.Opens;
        content.PauseNextRead();
        var authorized = SendOcsRequestAsync(coldOcs, first, timeout.Token);
        Task<HttpResponseMessage> revoked;
        try
        {
            await probe.WaitForPendingPollAsync(timeout.Token);
            await content.ReadStarted.WaitAsync(timeout.Token);
            revoked = coldOcs.SendAsync(second, timeout.Token);
            await probe.WaitForPendingPollAsync(timeout.Token);
            Assert.Equal(before + 1, content.Opens);
            await seed.SetEditorAccessAsync(DocumentAccess.None).WaitAsync(timeout.Token);
        }
        finally { content.Resume(); }

        using var denied = await revoked.WaitAsync(timeout.Token);
        Assert.Equal(HttpStatusCode.Forbidden, denied.StatusCode);
        Assert.Empty(await denied.Content.ReadAsByteArrayAsync(timeout.Token));
        var (control, blobs) = await authorized.WaitAsync(timeout.Token);
        AssertWorkbookBlob(control, blobs, ReadZipMember(document.Workbook, WorkbookPart));
    }

    [Fact]
    public async Task Shared_manifest_read_failure_allows_a_later_cold_poll_to_retry()
    {
        var (document, content) = await SeedLegacyManifestAsync();
        await using var seed = await StartManifestHostAsync(document);
        var probe = new ManifestPollProbe();
        await using var cold = await StartManifestHostAsync(document, probe);
        using var owner = seed.Client("writer");
        using var warmOcs = seed.Client();
        using var coldOcs = cold.Client();
        var ticket = await seed.GetTicketAsync(owner);
        var session = await JoinAsync(warmOcs, ticket);
        var (baseline, _) = await GetRevisionAsync(warmOcs, ticket, session);
        var reference = GetWorkbookValue(baseline).GetProperty("BlobReference").GetString()!;

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        using var first = RevisionRequest(ticket, session);
        using var second = PollBlobRequest(ticket, session, reference);
        int before = content.Opens;
        content.PauseNextRead();
        var firstResponse = coldOcs.SendAsync(first, timeout.Token);
        Task<HttpResponseMessage> secondResponse;
        try
        {
            await probe.WaitForPendingPollAsync(timeout.Token);
            await content.ReadStarted.WaitAsync(timeout.Token);
            secondResponse = coldOcs.SendAsync(second, timeout.Token);
            await probe.WaitForPendingPollAsync(timeout.Token);
            Assert.Equal(before + 1, content.Opens);
        }
        finally { content.Resume(fail: true); }

        using var failedRevision = await firstResponse.WaitAsync(timeout.Token);
        using var failedBlobs = await secondResponse.WaitAsync(timeout.Token);
        Assert.Equal(HttpStatusCode.ServiceUnavailable, failedRevision.StatusCode);
        Assert.Equal(HttpStatusCode.ServiceUnavailable, failedBlobs.StatusCode);
        Assert.Equal(before + 1, content.Opens);

        using var retry = PollBlobRequest(ticket, session, reference);
        var (_, recovered) = await SendOcsRequestAsync(coldOcs, retry, timeout.Token);
        AssertPollBlob(recovered, reference, ReadZipMember(document.Workbook, WorkbookPart).Payload);
    }

    private static async Task<(SharedDocument Document, PausingManifestContent Content)> SeedLegacyManifestAsync()
    {
        var backing = TestStorage.Memory();
        var content = new PausingManifestContent(backing.Content);
        var storage = new StorageProvider(backing.Documents, content, backing.Limits);
        var workbook = MinimalXlsx.Create();
        // A legacy ZIP index requires opening the package's parts to build the manifest.
        var head = Assert.IsType<DocumentHead>(await new CellBridgeDocumentService(storage)
            .CreateAsync(WorkbookPath, workbook, TestActor.Value));
        Assert.Null(head.Package.ZipCollaborationIdsSha256);
        return (new(storage, new EphemeralDataProtectionProvider(), head, workbook), content);
    }

    private static async Task<Fixture> StartManifestHostAsync(SharedDocument document, ManifestPollProbe? probe = null)
    {
        var builder = WebApplication.CreateBuilder();
        builder.WebHost.UseTestServer();
        TestActor.Register(builder.Services);
        builder.Services.AddCellBridge(document.Storage, requireDurability: false, configure: options =>
        {
            options.PublicOrigin = Origin;
            options.MaxConcurrentRequests = ConcurrentManifestPolls;
            options.MaxConcurrentRequestsPerSubject = ConcurrentManifestPolls;
        });
        builder.Services.AddSingleton(document.Protection);
        if (probe is not null)
        {
            builder.Services.AddSingleton<OcsRoomStore>();
            builder.Services.AddSingleton<IOcsRoomStore>(services => probe.Wrap(services.GetRequiredService<OcsRoomStore>()));
        }
        var app = builder.Build();
        app.UseAuthentication();
        app.UseAuthorization();
        app.MapCellBridge();
        await app.StartAsync();
        return new(app, document);
    }

    private sealed class ManifestPollProbe
    {
        private readonly Channel<Task<OcsReply>> polls = Channel.CreateUnbounded<Task<OcsReply>>();

        internal IOcsRoomStore Wrap(IOcsRoomStore store) => new ObservedRoomStore(store, polls.Writer);

        internal async Task<Task<OcsReply>> WaitForPendingPollAsync(CancellationToken ct)
        {
            var poll = await polls.Reader.ReadAsync(ct);
            Assert.False(poll.IsCompleted);
            return poll;
        }

        private sealed class ObservedRoomStore(IOcsRoomStore store, ChannelWriter<Task<OcsReply>> polls) : IOcsRoomStore
        {
            public ValueTask<OcsReply> ExecuteAsync(OcsCommand command, OcsFrameLimits limits, CancellationToken ct)
            {
                if (command.Operation is not ("GET_REVISION" or "GET_BLOBS")) return store.ExecuteAsync(command, limits, ct);
                // Requests enter one at a time. With the in-memory store, each call
                // runs through the grant and cursor reads to the blocked package load.
                var poll = store.ExecuteAsync(command, limits, ct).AsTask();
                polls.TryWrite(poll);
                return new(poll);
            }
        }
    }

    private sealed class PausingManifestContent(IContentStore backing) : IContentStore
    {
        private readonly TaskCompletionSource readStarted = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource<bool> resume = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private int pauseNextRead;
        private int opens;

        public bool Durable => backing.Durable;
        public bool Shared => backing.Shared;
        internal int Opens => Volatile.Read(ref opens);
        internal Task ReadStarted => readStarted.Task;
        internal void PauseNextRead() => Volatile.Write(ref pauseNextRead, 1);
        internal void Resume(bool fail = false) => resume.SetResult(fail);

        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default)
        {
            Interlocked.Increment(ref opens);
            return Interlocked.Exchange(ref pauseNextRead, 0) == 1
                ? OpenAfterResumeAsync(handle, cancellationToken) : backing.OpenReadAsync(handle, cancellationToken);
        }

        private async ValueTask<Stream> OpenAfterResumeAsync(ContentHandle handle, CancellationToken ct)
        {
            readStarted.SetResult();
            if (await resume.Task.WaitAsync(ct))
                throw new StorageUnavailableException("Test manifest load failed.");
            return await backing.OpenReadAsync(handle, ct);
        }

        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default) =>
            backing.WriteAsync(source, cancellationToken);
    }
}
