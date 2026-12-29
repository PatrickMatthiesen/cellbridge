using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed class OcsRoomStoreTests
{
    [Fact]
    public async Task First_joins_share_a_room_and_exclude_a_waiting_external_writer()
    {
        var clock = new ManualClock();
        using var store = new OcsRoomRegistry(clock);
        var documents = new CellBridgeDocumentService(TestStorage.Memory());
        var head = await CreateDocumentAsync(documents, "shared");
        var other = await CreateDocumentAsync(documents, "other");
        var ticket = IssueTicket(head, clock.Now.AddHours(1));
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var first = ExecuteAsync(store, head.ResourceId, create: true, async (room, _) =>
        {
            await release.Task;
            var joined = Join(room, head, ticket, "first");
            ApplyLog(room, joined.Participant!, saved: 0, last: 1);
            return joined;
        }, default).AsTask();

        var second = JoinAsync(store, head, ticket, "second").AsTask();
        var writer = store.TryAcquireWriteAsync(head, default).AsTask();
        var otherWriter = store.TryAcquireWriteAsync(other, default).AsTask();
        bool secondWaited = !second.IsCompleted;
        bool writerWaited = !writer.IsCompleted;
        bool otherWriterEntered = otherWriter.IsCompletedSuccessfully;
        release.SetResult();

        using (var blocked = await writer)
            Assert.Null(blocked);
        using var independent = await otherWriter;
        var firstJoin = await first;
        var secondJoin = await second;
        Assert.True(secondWaited);
        Assert.True(writerWaited);
        Assert.True(otherWriterEntered);
        Assert.NotNull(independent);
        Assert.Equal(200, firstJoin.Status);
        Assert.Equal(200, secondJoin.Status);
        Assert.Equal(firstJoin.Session, secondJoin.Session);
        Assert.NotEqual(firstJoin.Participant, secondJoin.Participant);
    }

    [Fact]
    public async Task External_writer_blocks_a_first_join_until_it_releases_the_slot()
    {
        var clock = new ManualClock();
        using var store = new OcsRoomRegistry(clock);
        var documents = new CellBridgeDocumentService(TestStorage.Memory());
        var head = await CreateDocumentAsync(documents, "shared");
        var other = await CreateDocumentAsync(documents, "other");
        Task<OcsReply> join;
        Task<OcsReply> otherJoin;
        bool joinWaited;
        bool otherJoinEntered;
        using (var writer = await store.TryAcquireWriteAsync(head, default))
        {
            Assert.NotNull(writer);
            join = JoinAsync(store, head, IssueTicket(head, clock.Now.AddHours(1)), "first").AsTask();
            otherJoin = JoinAsync(store, other, IssueTicket(other, clock.Now.AddHours(1)), "other").AsTask();
            joinWaited = !join.IsCompleted;
            otherJoinEntered = otherJoin.IsCompletedSuccessfully;
        }

        Assert.Equal(200, (await join).Status);
        Assert.Equal(200, (await otherJoin).Status);
        Assert.True(joinWaited);
        Assert.True(otherJoinEntered);
    }

    [Fact]
    public async Task Canceled_waiters_do_not_prevent_room_retirement_and_recreation()
    {
        var clock = new ManualClock();
        using var store = new OcsRoomRegistry(clock);
        var head = await CreateDocumentAsync(new(TestStorage.Memory()), "shared");
        var ticket = IssueTicket(head, clock.Now.AddHours(1));
        var original = await JoinAsync(store, head, ticket, "first");
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var leave = ExecuteAsync(store, head.ResourceId, create: false, async (room, _) =>
        {
            await release.Task;
            room.Leave(original.Participant!, clock.Now);
            return new(200);
        }, default).AsTask();
        using var cancellation = new CancellationTokenSource();
        var canceledJoin = ExecuteAsync(store, head.ResourceId, create: true,
            (_, _) => throw new InvalidOperationException("Canceled join entered the room."), cancellation.Token).AsTask();
        var canceledWriter = store.TryAcquireWriteAsync(head, cancellation.Token).AsTask();
        var lookup = ExecuteAsync(store, head.ResourceId, create: false,
            (_, _) => throw new InvalidOperationException("Lookup entered the retired room."), default).AsTask();

        try
        {
            Assert.False(canceledJoin.IsCompleted);
            Assert.False(canceledWriter.IsCompleted);
            Assert.False(lookup.IsCompleted);
            cancellation.Cancel();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => canceledJoin);
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => canceledWriter);
        }
        finally
        {
            release.SetResult();
            await leave;
        }

        Assert.Equal(409, (await lookup).Status);
        var recreated = await JoinAsync(store, head, ticket, "first");
        Assert.Equal(200, recreated.Status);
        Assert.NotEqual(original.Session, recreated.Session);
        Assert.NotEqual(original.Participant, recreated.Participant);
    }

    [Fact]
    public async Task Maintenance_expires_a_member_and_recovers_its_staged_capacity()
    {
        var clock = new ManualClock();
        using var store = new OcsRoomRegistry(clock);
        var head = await CreateDocumentAsync(new(TestStorage.Memory()), "shared");
        var shortTicket = IssueTicket(head, clock.Now.AddMinutes(1));
        var longTicket = IssueTicket(head, clock.Now.AddHours(1));
        var expiring = await JoinAsync(store, head, shortTicket, "short");
        var surviving = await JoinAsync(store, head, longTicket, "long");
        var budget = new OcsBlobBudget();
        using var replacement = new OcsUpload(budget);
        AddBlob(replacement, budget, "replacement");

        OcsBlob staged;
        using (var full = new OcsUpload(budget))
        {
            staged = AddBlob(full, budget, "first");
            for (int i = 1; i < OcsBlobBudget.MaxBlobCount; i++)
                AddBlob(full, budget, $"staged-{i}");

            await ExecuteAsync(store, head.ResourceId, create: false, (room, _) =>
            {
                Assert.Equal(200, room.Stage(expiring.Participant!, full, clock.Now).Status);
                Assert.Equal(413, room.Stage(surviving.Participant!, replacement, clock.Now).Status);
                return ValueTask.FromResult(new OcsReply(200));
            }, default);
        }

        Assert.NotEmpty(staged.Blocks);
        clock.Now = shortTicket.ExpiresUtc;
        store.Sweep();
        Assert.Empty(staged.Blocks);

        var reply = await ExecuteAsync(store, head.ResourceId, create: false, (room, _) =>
        {
            Assert.Equal(1, room.Count);
            Assert.False(room.IsMember("short", expiring.Session!, expiring.Participant!, shortTicket.Id, clock.Now));
            Assert.True(room.IsMember("long", surviving.Session!, surviving.Participant!, longTicket.Id, clock.Now));
            return ValueTask.FromResult(room.Stage(surviving.Participant!, replacement, clock.Now));
        }, default);
        Assert.Equal(200, reply.Status);
    }

    [Fact]
    public async Task Creating_at_room_capacity_reclaims_an_expired_slot()
    {
        const int roomLimit = 256;
        var clock = new ManualClock();
        using var store = new OcsRoomRegistry(clock);
        var head = await CreateDocumentAsync(new(TestStorage.Memory()), "expiring");
        var shortTicket = IssueTicket(head, clock.Now.AddMinutes(1));
        Assert.Equal(200, (await JoinAsync(store, head, shortTicket, "short")).Status);
        for (int i = 1; i < roomLimit; i++)
        {
            var active = head with { ResourceId = Guid.NewGuid() };
            Assert.Equal(200, (await JoinAsync(store, active, IssueTicket(active, clock.Now.AddHours(1)), "long")).Status);
        }

        var next = head with { ResourceId = Guid.NewGuid() };
        var nextTicket = IssueTicket(next, clock.Now.AddHours(1));
        Assert.Equal(503, (await JoinAsync(store, next, nextTicket, "next")).Status);
        clock.Now = shortTicket.ExpiresUtc;
        Assert.Equal(200, (await JoinAsync(store, next, nextTicket, "next")).Status);
        var expired = await ExecuteAsync(store, head.ResourceId, create: false,
            (_, _) => throw new InvalidOperationException("Expired room remained in the store."), default);
        Assert.Equal(409, expired.Status);

        var overflow = head with { ResourceId = Guid.NewGuid() };
        Assert.Equal(503, (await JoinAsync(store, overflow, IssueTicket(overflow, nextTicket.ExpiresUtc), "overflow")).Status);
    }

    [Fact]
    public async Task Partial_checkpoint_advances_host_sequence_and_old_polls_use_the_current_dictionary()
    {
        var clock = new ManualClock();
        using var store = new OcsRoomRegistry(clock);
        var head = await CreateDocumentAsync(new(TestStorage.Memory()), "shared");
        var ticket = IssueTicket(head, clock.Now.AddHours(1));
        var reply = await ExecuteAsync(store, head.ResourceId, create: true, (room, _) =>
        {
            var joined = Join(room, head, ticket, "first");
            string participant = joined.Participant!;
            room.Main.Add("main/unchanged", new("unchanged", 1, ""));
            ApplyLog(room, participant, saved: 0, last: 1);
            long firstRevision = room.Sequence;
            ApplyLog(room, participant, saved: 0, last: 2);
            long laterRevision = room.Sequence;
            Assert.Equal(1L, room.HostSequence);

            var published = head with { ContentVersion = head.ContentVersion + 1 };
            ApplyLog(room, participant, saved: 1, last: 2, published);
            Assert.Equal(firstRevision, room.HostState(serial: 1).OCSRevisionId.SequenceNumber);
            Assert.True(room.Sequence > laterRevision);
            Assert.True(room.Pending);

            for (int i = 0; i < 65; i++)
                ApplyLog(room, participant, saved: 1, last: 3 + i);
            long beforeCheckpoint = room.Sequence;
            var change = new OcsChange("main/saved", new("saved", 1, ""), default);
            var checkpoint = new OcsUpdate("checkpoint", room.Revision, [change], null, false, "checkpoint");
            room.Apply(participant, checkpoint, [], null, 1, published.ContentVersion + 1, [change.Key]);
            Assert.Equal(firstRevision, room.HostSequence);
            Assert.True(room.Pending);

            var full = room.Select(firstRevision, out bool overlay);
            Assert.False(overlay);
            Assert.Equal(2, full.Count);
            Assert.Contains(full, item => item.Key == "main/unchanged");
            var changed = Assert.Single(room.Select(beforeCheckpoint, out overlay));
            Assert.True(overlay);
            Assert.Equal(change.Key, changed.Key);
            Assert.Equal(change.Value, Assert.Single(changed.Value!));
            return ValueTask.FromResult(joined);
        }, default);
        Assert.Equal(200, reply.Status);
    }

    private static async Task<DocumentHead> CreateDocumentAsync(CellBridgeDocumentService documents, string name) =>
        Assert.IsType<DocumentHead>(await documents.CreateAsync($"/shared/{name}.xlsx", [1, 2, 3], TestActor.Value));

    private static OcsTicket IssueTicket(DocumentHead head, DateTimeOffset expires) =>
        new(Guid.NewGuid(), head.ResourceId, head.LifecycleGeneration, TestActor.Value,
            head.Security.AuthorizationPolicy, "", "", expires);

    private static async ValueTask<OcsReply> ExecuteAsync(OcsRoomRegistry store, Guid resourceId, bool create,
        Func<OcsRoom, CancellationToken, ValueTask<OcsReply>> transition, CancellationToken ct)
    {
        using var lease = await store.EnterRoomAsync(resourceId, create, ct);
        if (lease is null) return new(create ? 503 : 409);
        return await transition(lease.Room, ct);
    }

    private static ValueTask<OcsReply> JoinAsync(OcsRoomRegistry store, DocumentHead head, OcsTicket ticket, string client) =>
        ExecuteAsync(store, head.ResourceId, create: true,
            (room, _) => ValueTask.FromResult(Join(room, head, ticket, client)), default);

    private static OcsReply Join(OcsRoom room, DocumentHead head, OcsTicket ticket, string client) =>
        room.Join(head, ticket, client, requestedSession: null, existing: false) is { } participant
            ? new(200, Session: room.Id, Participant: participant)
            : new(409);

    private static void ApplyLog(OcsRoom room, string participant,
        long saved, long last, DocumentHead? published = null)
    {
        string id = $"update-{room.Sequence}";
        room.Apply(participant, new(id, room.Revision, [], null, false, id),
            new() { [OcsRevisionMetadata.IndexPath] = null }, new(last, saved), null, published?.ContentVersion,
            [OcsRevisionMetadata.IndexPath]);
    }

    private static OcsBlob AddBlob(OcsUpload upload, OcsBlobBudget budget, string id)
    {
        var blob = new OcsBlob(id, 1, budget);
        upload.Blobs.Add(id, blob);
        blob.Append([42]);
        return blob;
    }

    private sealed class ManualClock : TimeProvider
    {
        internal DateTimeOffset Now { get; set; } = DateTimeOffset.UnixEpoch;
        public override DateTimeOffset GetUtcNow() => Now;
    }
}
