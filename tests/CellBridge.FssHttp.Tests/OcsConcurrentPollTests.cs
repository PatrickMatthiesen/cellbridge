using System.Net;
using System.Text.Json;
using CellBridge.AspNetCore;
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
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task A_blocked_repository_read_does_not_block_the_other_poll_on_the_same_host(bool blockRevision)
    {
        await using var seed = await Fixture.StartAsync();
        var repository = new PausingPollRepository(seed.Services.GetRequiredService<ICollaborationRepository>());
        await using var fixture = await Fixture.StartAsync(shared: seed, rooms: repository);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        var session = await JoinAsync(ocs, ticket);
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, session);
        var workbook = ReadZipMember(fixture.Workbook, WorkbookPart);
        string reference = GetWorkbookValue(baseline).GetProperty("BlobReference").GetString()!;

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        using var revision = RevisionRequest(ticket, session);
        using var blobs = PollBlobRequest(ticket, session, reference);
        Task<(JsonElement Control, List<Blob> Blobs)> blocked;
        using (var pause = repository.PauseNextRead())
        {
            blocked = SendOcsRequestAsync(ocs, blockRevision ? revision : blobs, timeout.Token);
            await pause.Entered.WaitAsync(timeout.Token);
            var other = await SendOcsRequestAsync(ocs, blockRevision ? blobs : revision, timeout.Token);
            AssertPoll(!blockRevision, other);
            Assert.False(blocked.IsCompleted);
        }

        AssertPoll(blockRevision, await blocked);

        void AssertPoll(bool isRevision, (JsonElement Control, List<Blob> Blobs) reply)
        {
            if (isRevision)
            {
                Assert.True(JsonElement.DeepEquals(baseline.GetProperty("NewRevisionId"), reply.Control.GetProperty("NewRevisionId")));
                AssertWorkbookBlob(reply.Control, reply.Blobs, workbook);
            }
            else AssertPollBlob(reply.Blobs, reference, workbook.Payload);
        }
    }

    [Fact]
    public async Task Polls_see_committed_revision_and_bodies_while_a_local_checkpoint_is_staging()
    {
        var backing = TestStorage.Memory();
        var content = new PausingCheckpointContent(backing.Content);
        var storage = new StorageProvider(backing.Documents, content, backing.Limits);
        var protection = new EphemeralDataProtectionProvider();
        var workbook = MinimalXlsx.Create();
        var head = Assert.IsType<DocumentHead>(await new CellBridgeDocumentService(storage)
            .CreateAsync(WorkbookPath, workbook, TestActor.Value));
        var builder = WebApplication.CreateBuilder();
        builder.WebHost.UseTestServer();
        TestActor.Register(builder.Services);
        builder.Services.AddCellBridge(storage, requireDurability: false, configure: options => options.PublicOrigin = Origin);
        var repository = new PausingPollRepository((ICollaborationRepository)backing.Documents);
        builder.Services.AddSingleton<ICollaborationRepository>(repository);
        builder.Services.AddSingleton<IDataProtectionProvider>(protection);
        var app = builder.Build();
        await using var fixture = new Fixture(app, new(storage, protection, head, workbook));
        app.UseAuthentication();
        app.UseAuthorization();
        app.MapCellBridge();
        await app.StartAsync();

        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var peer = await JoinAsync(ocs, ticket, "polling-peer");
        var (initial, _) = await GetRevisionAsync(ocs, ticket, peer);
        var baseline = initial.GetProperty("NewRevisionId");
        string reference = GetWorkbookValue(initial).GetProperty("BlobReference").GetString()!;
        var originalPart = ReadZipMember(workbook, WorkbookPart);
        var prefix = Guid.NewGuid();
        var (live, liveParts) = await AcceptPendingCellEditAsync(ocs, ticket, writer, baseline, prefix);
        await AssertCommittedViewAsync();
        var savedWorkbook = CreateSavedWorkbookPart();
        UpdatePart[] checkpointParts = [CreateRevisionIndex(saved: true), CreateWorksheetPart(), savedWorkbook];
        await StageAsync(ocs, ticket, writer, checkpointParts);
        await AssertCommittedViewAsync();

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        var update = UpdateControl(live, writer.ClientId, prefix, 2, "paused-checkpoint", checkpointParts);
        using var checkpoint = SessionRequest(ticket, writer, "UPDATE", update);
        Task<(JsonElement Control, List<Blob> Blobs)> pending;
        using (var pause = content.PauseNextWrite())
        {
            // Staging runs after the update has prepared its local room change, before publication.
            pending = SendOcsRequestAsync(ocs, checkpoint, timeout.Token);
            await pause.Entered.WaitAsync(timeout.Token);

            using var revision = RevisionRequest(ticket, peer, PollControl(baseline));
            var (control, blobs) = await SendOcsRequestAsync(ocs, revision, timeout.Token);
            AssertOverlay(live, control, liveParts);
            AssertBlobs(blobs, liveParts);
            Assert.True(JsonElement.DeepEquals(
                initial.GetProperty("LastKnownHostState"), control.GetProperty("LastKnownHostState")));

            using var committedBlob = PollBlobRequest(ticket, peer, reference);
            var (_, committedBlobs) = await SendOcsRequestAsync(ocs, committedBlob, timeout.Token);
            AssertPollBlob(committedBlobs, reference, originalPart.Payload);

            using var provisionalBlob = BlobRequest(ticket, peer, "GET_BLOBS", [savedWorkbook]);
            await AssertBlobsMissingAsync(ocs, provisionalBlob).WaitAsync(timeout.Token);
            Assert.False(pending.IsCompleted);
        }

        var (accepted, _) = await pending;
        Assert.True(accepted.GetProperty("ChangeAccepted").GetBoolean());
        var saved = AssertNextRevision(live, accepted);
        Assert.True(JsonElement.DeepEquals(saved, SavedRevision(accepted)));
        await AssertCommittedViewAsync();
        repository.OnRead = (after, read) =>
        {
            Assert.Equal(read.State!.Cursor, after);
            Assert.Empty(read.Records);
            Assert.Empty(read.Removed);
        };
        using var afterCommit = RevisionRequest(ticket, peer, PollControl(live));
        var (published, publishedBlobs) = await SendOcsRequestAsync(ocs, afterCommit, timeout.Token);
        AssertOverlay(saved, published, checkpointParts);
        AssertBlobs(publishedBlobs, checkpointParts);
        Assert.True(repository.ObservedRead);

        async Task AssertCommittedViewAsync()
        {
            var registry = fixture.Services.GetRequiredService<OcsRoomRegistry>();
            using var reader = registry.OpenReader(head.ResourceId, default);
            var cursor = reader.ReadCursor();
            var stored = await repository.ReadCollaborationAsync(head.ResourceId, cursor, default);
            Assert.Equal(stored.State!.Cursor, cursor);
            Assert.Empty(stored.Records);
            Assert.Empty(stored.Removed);
        }
    }

    [Fact]
    public async Task A_poll_rechecks_authorization_when_a_newer_local_cursor_forces_a_retry()
    {
        await using var seed = await Fixture.StartAsync();
        var repository = new PausingPollRepository(seed.Services.GetRequiredService<ICollaborationRepository>());
        await using var fixture = await Fixture.StartAsync(shared: seed, rooms: repository);
        await fixture.SetEditorAccessAsync(DocumentAccess.Read);
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(editor);
        var peer = await JoinAsync(ocs, ticket);
        var ownerTicket = await fixture.GetTicketAsync(owner);
        await GetRevisionAsync(ocs, ticket, peer);

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        using var prior = repository.PauseNextRead();
        using var request = RevisionRequest(ticket, peer);
        var poll = AssertRejectedAsync(ocs, request, HttpStatusCode.Forbidden);
        await prior.Entered.WaitAsync(timeout.Token);

        // Advance the committed view on this host while the older read is paused.
        var joined = await JoinAsync(ocs, ownerTicket, "new-peer").WaitAsync(timeout.Token);
        await GetRevisionAsync(ocs, ownerTicket, joined).WaitAsync(timeout.Token);
        using var retry = repository.PauseNextRead();
        prior.Resume();
        await retry.Entered.WaitAsync(timeout.Token);
        await fixture.SetEditorAccessAsync(DocumentAccess.None).WaitAsync(timeout.Token);
        retry.Resume();
        await poll.WaitAsync(timeout.Token);
    }

    private static HttpRequestMessage PollBlobRequest(Ticket ticket, Session session, string reference) =>
        SessionRequest(ticket, session, "GET_BLOBS", JsonSerializer.Serialize(new { Blobs = new[] { reference } }));

    private static async Task<(JsonElement Control, List<Blob> Blobs)> SendOcsRequestAsync(
        HttpClient client, HttpRequestMessage request, CancellationToken ct)
    {
        using var response = await client.SendAsync(request, ct);
        return await ReadReplyAsync(response);
    }

    private static void AssertPollBlob(List<Blob> blobs, string reference, ReadOnlyMemory<byte> payload)
    {
        var blob = Assert.Single(blobs);
        Assert.Equal(reference, blob.Reference);
        Assert.Equal(payload.ToArray(), blob.Payload.ToArray());
    }

    private sealed class PollPause : IDisposable
    {
        private readonly TaskCompletionSource entered = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource resume = new(TaskCreationOptions.RunContinuationsAsynchronously);
        internal Task Entered => entered.Task;

        internal Task WaitAsync(CancellationToken ct)
        {
            entered.SetResult();
            return resume.Task.WaitAsync(ct);
        }

        internal void Resume() => resume.TrySetResult();

        public void Dispose() => Resume();
    }

    private sealed class PausingPollRepository(ICollaborationRepository backing) : ICollaborationRepository
    {
        private PollPause? nextRead;
        internal Action<CollaborationCursor?, CollaborationRead>? OnRead;
        internal bool ObservedRead;

        public ValueTask<PendingCollaborationRead?> ReadPendingCollaborationAsync(Guid resourceId, CancellationToken ct) =>
            backing.ReadPendingCollaborationAsync(resourceId, ct);

        internal PollPause PauseNextRead()
        {
            var pause = new PollPause();
            Assert.Null(Interlocked.Exchange(ref nextRead, pause));
            return pause;
        }

        public async ValueTask<CollaborationRead> ReadCollaborationAsync(Guid resourceId, CollaborationCursor? after,
            CancellationToken ct)
        {
            var pause = Interlocked.Exchange(ref nextRead, null);
            var read = await backing.ReadCollaborationAsync(resourceId, after, ct);
            if (OnRead is { } observe)
            {
                observe(after, read);
                ObservedRead = true;
            }
            if (pause is not null) await pause.WaitAsync(ct);
            return read;
        }

        public ValueTask<bool> TryApplyCollaborationAsync(Guid resourceId, long expectedStateVersion,
            CollaborationChange change, CancellationToken ct) =>
            backing.TryApplyCollaborationAsync(resourceId, expectedStateVersion, change, ct);

        public ValueTask<int> ExpireCollaborationAsync(DateTime utcNow, int limit, CancellationToken ct) =>
            backing.ExpireCollaborationAsync(utcNow, limit, ct);
    }

    private sealed class PausingCheckpointContent(IContentStore backing) : IContentStore
    {
        private PollPause? nextWrite;
        public bool Durable => backing.Durable;
        public bool Shared => backing.Shared;

        internal PollPause PauseNextWrite()
        {
            var pause = new PollPause();
            Assert.Null(Interlocked.Exchange(ref nextWrite, pause));
            return pause;
        }

        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken ct) =>
            backing.OpenReadAsync(handle, ct);

        public async ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken ct)
        {
            if (Interlocked.Exchange(ref nextWrite, null) is { } pause) await pause.WaitAsync(ct);
            return await backing.WriteAsync(source, ct);
        }
    }
}
