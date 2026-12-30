using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsRoomStoreTests
{
    [Fact]
    public async Task First_joins_share_a_room_without_blocking_another_document()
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
        var otherWriter = JoinAsync(store, other, IssueTicket(other, ticket.ExpiresUtc), "independent").AsTask();
        bool secondWaited = !second.IsCompleted;
        bool otherWriterEntered = otherWriter.IsCompletedSuccessfully;
        release.SetResult();

        var independent = await otherWriter;
        var firstJoin = await first;
        var secondJoin = await second;
        Assert.True(secondWaited);
        Assert.True(otherWriterEntered);
        Assert.NotEqual(firstJoin.Session, independent.Session);
        Assert.Equal(200, firstJoin.Status);
        Assert.Equal(200, secondJoin.Status);
        Assert.Equal(firstJoin.Session, secondJoin.Session);
        Assert.NotEqual(firstJoin.Participant, secondJoin.Participant);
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
            room.Leave(original.Participant!);
            return new(200);
        }, default).AsTask();
        using var cancellation = new CancellationTokenSource();
        var canceledJoin = ExecuteAsync(store, head.ResourceId, create: true,
            (_, _) => throw new InvalidOperationException("Canceled join entered the room."), cancellation.Token).AsTask();
        var lookup = ExecuteAsync(store, head.ResourceId, create: false,
            (_, _) => throw new InvalidOperationException("Lookup entered the retired room."), default).AsTask();

        try
        {
            Assert.False(canceledJoin.IsCompleted);
            Assert.False(lookup.IsCompleted);
            cancellation.Cancel();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => canceledJoin);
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
    public async Task Expiry_removes_only_the_expired_member_and_recovers_its_staged_capacity()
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
        var reply = await ExecuteAsync(store, head.ResourceId, create: false, (room, _) =>
        {
            room.Expire(clock.Now);
            Assert.Empty(staged.Blocks);
            Assert.Equal(1, room.Count);
            Assert.False(room.IsMember("short", expiring.Session!, expiring.Participant!, shortTicket.Id, clock.Now));
            Assert.True(room.IsMember("long", surviving.Session!, surviving.Participant!, longTicket.Id, clock.Now));
            return ValueTask.FromResult(room.Stage(surviving.Participant!, replacement, clock.Now));
        }, default);
        Assert.Equal(200, reply.Status);
    }

    [Fact]
    public async Task Count_pressure_evicts_the_least_recently_used_idle_room()
    {
        var clock = new ManualClock();
        using var store = new OcsRoomRegistry(clock, maxRooms: 2);
        var head = await CreateDocumentAsync(new(TestStorage.Memory()), "plain");
        var ticket = IssueTicket(head, clock.Now.AddHours(1));
        var older = head with { ResourceId = Guid.NewGuid() };
        var next = head with { ResourceId = Guid.NewGuid() };
        var first = await JoinAsync(store, head, ticket, "first");
        await JoinAsync(store, older, IssueTicket(older, ticket.ExpiresUtc), "second");
        Assert.Equal(first.Session, (await JoinAsync(store, head, ticket, "first")).Session);
        await JoinAsync(store, next, IssueTicket(next, ticket.ExpiresUtc), "third");
        using (var kept = await store.EnterAsync(head.ResourceId, default))
        {
            Assert.Equal(first.Session, kept.Room.Id);
            using var evicted = await store.EnterAsync(older.ResourceId, default);
            Assert.True(evicted.Room.IsEmpty);
        }
        clock.Now += TimeSpan.FromMinutes(2);
        store.Sweep();
        using var lease = await store.EnterAsync(head.ResourceId, default);
        Assert.True(lease.Room.IsEmpty);
    }

    [Fact]
    public async Task Peer_patches_a_workbook_index_across_checkpoints_and_reopens_when_only_names_fit()
    {
        var head = await CreateDocumentAsync(new(TestStorage.Memory()), "checkpoints");
        var room = new OcsRoom();
        var peer = new OcsRoom();
        var budget = new OcsBlobBudget();
        var ticket = IssueTicket(head, DateTimeOffset.UtcNow.AddMinutes(5));
        var participant = room.Join(head, ticket, "writer", null, false)!;
        var join = room.PrepareChange();
        room.Committed(join);
        peer.Refresh(new(join.Next, true, join.Records, []), budget, default);
        var retained = new OcsValue("unchanged", 4, "");
        var changed = new OcsValue("new", 8, "");
        var original = new Dictionary<string, OcsValue> { ["main/keep"] = retained, ["main/delete"] = retained };
        room.InstallManifest(new(new(original), null));
        peer.InstallManifest(new(new(original), null));

        var first = Publish([new("main/add", retained, default), new("main/delete", null, default)]);
        var second = Publish([new("main/add", changed, default)]);
        // A single incremental read returns only the latest record for each key.
        var records = first.Records.Concat(second.Records).GroupBy(r => r.Key).Select(g => g.Last()).ToArray();
        peer.Refresh(new(second.Next, false, records, []), budget, default);
        Assert.Same(retained, peer.Main["main/keep"]);
        Assert.Equal(changed, peer.Main["main/add"]);
        Assert.DoesNotContain("main/delete", peer.Main.Keys);

        long from = peer.Sequence;
        var large = Enumerable.Range(0, 600).Select(i => new OcsChange($"main/item{i}",
            new("012345678901234567890123", 8, "012345678901234567890123"), default)).ToArray();
        var oversized = Publish(large);
        var delta = Assert.Single(oversized.Records, r => r.Key.StartsWith("h:", StringComparison.Ordinal));
        Assert.InRange(delta.Header.Length, 1, CollaborationChange.MaxPageBytes);
        peer.Refresh(new(oversized.Next, false, oversized.Records, []), budget, default);
        Assert.False(peer.HasManifest);
        peer.InstallManifest(new(new(room.Main), null));
        var selected = peer.Select(from, out var overlay);
        Assert.True(overlay);
        Assert.Equal(large.Length, selected.Count);
        Assert.All(selected, item => Assert.Equal(room.Main[item.Key], Assert.Single(item.Value!)));

        CollaborationChange Publish(OcsChange[] changes)
        {
            string id = Guid.NewGuid().ToString();
            room.Apply(participant, new(id, room.Revision, changes, null, false, id), [], null, null,
                room.ContentVersion + 1, changes.Select(c => c.Key).ToArray());
            var change = room.PrepareChange();
            room.Committed(change);
            return change;
        }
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
        using var lease = await store.EnterAsync(resourceId, ct);
        if (!create && lease.Room.IsEmpty) return new(409);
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
            new() { [OcsRevisionMetadata.IndexPath] = null }, new(last, saved), published is null ? null : saved,
            published?.ContentVersion,
            [OcsRevisionMetadata.IndexPath]);
    }

    private static OcsBlob AddBlob(OcsUpload upload, OcsBlobBudget budget, string id)
    {
        id = Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(id));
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
