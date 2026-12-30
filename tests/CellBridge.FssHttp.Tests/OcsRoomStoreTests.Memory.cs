using CellBridge.AspNetCore;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsRoomStoreTests
{
    [Fact]
    public async Task Racing_polls_select_the_same_refreshed_cursor_concurrently()
    {
        var clock = new ManualClock();
        using var registry = new OcsRoomRegistry(clock);
        var budget = new OcsBlobBudget(registry);
        var head = await CreateDocumentAsync(new(TestStorage.Memory()), "overlap");
        var peer = new OcsRoom();
        Join(peer, head, IssueTicket(head, clock.Now.AddHours(1)), "peer");
        var join = peer.PrepareChange();
        var read = new CollaborationRead(join.Next, true, join.Records, []);
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        using var first = registry.OpenReader(head.ResourceId, timeout.Token);
        using var second = registry.OpenReader(head.ResourceId, timeout.Token);
        var selecting = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        using var release = new ManualResetEventSlim();
        var held = Task.Run(() =>
        {
            Assert.True(first.TryRead(null, read, budget, timeout.Token, out var selection));
            using (selection)
            {
                selecting.SetResult();
                release.Wait(timeout.Token);
            }
        });
        try
        {
            await selecting.Task.WaitAsync(timeout.Token);
            Assert.True(second.TryRead(null, read, budget, timeout.Token, out var other));
            using (other) Assert.Equal(join.Next!.Cursor, other.Room.Cursor);
        }
        finally
        {
            release.Set();
            await held;
        }
    }

    [Fact]
    public async Task A_cold_Word_manifest_can_be_reinstalled_after_the_published_room_closes()
    {
        var clock = new ManualClock();
        using var registry = new OcsRoomRegistry(clock);
        var budget = new OcsBlobBudget(registry);
        var provider = TestStorage.Memory();
        using var package = new OcsPackage(provider, budget);
        var head = Assert.IsType<DocumentHead>(await new CellBridgeDocumentService(provider)
            .CreateAsync("/shared/retry.docx", MinimalDocx.Create(), TestActor.Value));
        var ticket = IssueTicket(head, clock.Now.AddHours(1));
        using var reader = registry.OpenReader(head.ResourceId, default);
        using var writer = await registry.EnterAsync(head.ResourceId, default);
        var load = package.AcquireManifest(head);
        try
        {
            await load.WaitAsync(default);
            var first = JoinWord("first");
            Assert.True(reader.TryRead(null, first.Read, budget, default, out var initial, load));
            OcsStoredPart body;
            using (initial) body = Assert.IsType<OcsStoredPart>(initial.Room.Word?.GetOverride(OcsWord.Body));

            // Sequence the clear between the first installation and the retry.
            Close(first.Participant);
            Assert.Null(reader.ReadCursor());
            var second = JoinWord("second");
            Assert.NotEqual(first.Read.State!.Cursor.Epoch, second.Read.State!.Cursor.Epoch);
            Assert.True(reader.TryRead(null, second.Read, budget, default, out var retry, load));
            using (retry)
            {
                Assert.Equal(body.Value, retry.Room.Main.GetValueOrDefault(OcsWord.Body));
                Assert.Same(body.Blob, retry.Room.Word?.GetOverride(OcsWord.Body)?.Blob);
                Assert.NotEmpty(body.Blob.Blocks);
            }
            Close(second.Participant);
        }
        finally { await load.ReleaseAsync(); }
        Assert.Equal(0, budget.ReservedBytes);

        (string Participant, CollaborationRead Read) JoinWord(string client)
        {
            var participant = writer.Room.Join(head, ticket, client, null, existing: false, format: OcsFormats.Word);
            Assert.NotNull(participant);
            var change = writer.Room.PrepareChange();
            writer.Room.Committed(change);
            return (participant, new(change.Next, true, change.Records, []));
        }

        void Close(string participant)
        {
            writer.Room.Leave(participant);
            writer.Room.Committed(writer.Room.PrepareChange());
        }
    }

    [Fact]
    public async Task Writer_refresh_advances_the_committed_view_without_replacing_a_newer_poll()
    {
        var clock = new ManualClock();
        using var registry = new OcsRoomRegistry(clock);
        var budget = new OcsBlobBudget(registry);
        var head = await CreateDocumentAsync(new(TestStorage.Memory()), "retry");
        var peer = new OcsRoom();
        var records = new List<CollaborationRecord>();
        using var reader = registry.OpenReader(head.ResourceId, default);
        using var writer = await registry.EnterAsync(head.ResourceId, default);
        var first = AddPeer("first");
        writer.Refresh(first, budget, default);
        Assert.Equal(first.State!.Cursor, reader.ReadCursor());
        var second = AddPeer("second");
        var third = AddPeer("third");
        Assert.True(reader.TryRead(first.State.Cursor, third, budget, default, out var newest));
        using (newest) Assert.Equal(3, newest.Room.Count);

        writer.Room.Clear();
        writer.Refresh(second, budget, default);
        Assert.Equal(2, writer.Room.Count);
        Assert.Equal(third.State!.Cursor, reader.ReadCursor());
        writer.Room.Clear();
        var fourth = AddPeer("fourth");
        writer.Refresh(fourth, budget, default);
        Assert.Equal(fourth.State!.Cursor, reader.ReadCursor());
        Assert.False(reader.TryRead(second.State!.Cursor, third, budget, default, out _));
        foreach (var member in fourth.Records.Where(record => record.Key.StartsWith("m:", StringComparison.Ordinal)))
            writer.Room.Leave(member.Key[2..]);
        var closed = writer.Room.PrepareChange();
        Assert.Null(closed.Next);
        writer.Room.Committed(closed);
        Assert.Null(reader.ReadCursor());

        CollaborationRead AddPeer(string client)
        {
            Join(peer, head, IssueTicket(head, clock.Now.AddHours(1)), client);
            var change = peer.PrepareChange();
            peer.Committed(change);
            records.AddRange(change.Records);
            return new(change.Next, true, records.ToArray(), []);
        }
    }

    [Fact]
    public async Task An_active_reader_prevents_eviction_without_blocking_a_writer()
    {
        var clock = new ManualClock();
        using var registry = new OcsRoomRegistry(clock, maxRooms: 1);
        var budget = new OcsBlobBudget(registry, capacity: 64);
        var head = await CreateDocumentAsync(new(TestStorage.Memory()), "pinned");
        var ticket = IssueTicket(head, clock.Now.AddHours(1));
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        using (var reader = registry.OpenReader(head.ResourceId, timeout.Token))
        {
            CollaborationChange change;
            using (var writer = await registry.EnterAsync(head.ResourceId, timeout.Token))
            {
                Join(writer.Room, head, ticket, "writer");
                change = writer.Room.PrepareChange();
                writer.Room.Committed(change);
                var blob = new OcsBlob("held", 64, budget);
                blob.Append(new byte[64]);
                writer.Room.Alternate.Add("alt/held", new(new("held", 64, null), blob, 64));
            }

            clock.Now += TimeSpan.FromMinutes(2);
            registry.Sweep();
            Assert.Throws<OcsCapacityException>(() => budget.Rent(1));
            Assert.Throws<OfficeRealTimeAdmissionBusyException>(() => registry.OpenReader(Guid.NewGuid(), default));
            Assert.True(reader.TryRead(null, new(change.Next, true, change.Records, []), budget, timeout.Token, out var view));
            using (view) Assert.Equal(change.Next!.Cursor, view.Room.Cursor);
            Assert.Equal(change.Next.Cursor, reader.ReadCursor());
        }

        using var other = registry.OpenReader(Guid.NewGuid(), default);
        Assert.Equal(0, budget.ReservedBytes);
    }

    [Fact]
    public async Task Concurrent_uploads_replace_idle_rooms_without_reclaiming_active_pages()
    {
        const int writers = 8, partBytes = 32 * 1024, capacity = writers * partBytes;
        var clock = new ManualClock();
        using var registry = new OcsRoomRegistry(clock, maxRooms: writers * 2);
        var budget = new OcsBlobBudget(registry, capacity);
        var head = await CreateDocumentAsync(new(TestStorage.Memory()), "pressure");
        var payload = new byte[partBytes];
        var hash = new OcsBlobHash();
        hash.Append(payload);
        var id = hash.Finish();
        var name = OcsFrameCodec.BlobReferenceToFrameName(id);
        OcsBlob[] previous = [];
        for (int wave = 0; wave < 6; wave++)
        {
            var start = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            var uploads = Enumerable.Range(0, writers).Select(_ => StageAsync(start.Task)).ToArray();
            start.SetResult();
            var current = await Task.WhenAll(uploads).WaitAsync(TimeSpan.FromSeconds(10));
            Assert.All(previous, blob => Assert.Empty(blob.Blocks));
            Assert.All(current, blob => Assert.Equal(partBytes, blob.ReservedBytes));
            previous = current;
        }

        budget.Return(budget.Rent(capacity));
        Assert.All(previous, blob => Assert.Empty(blob.Blocks));

        async Task<OcsBlob> StageAsync(Task start)
        {
            var document = head with { ResourceId = Guid.NewGuid() };
            using var lease = await registry.EnterAsync(document.ResourceId, default);
            var ticket = IssueTicket(document, clock.Now.AddHours(1));
            var writer = Join(lease.Room, document, ticket, "writer");
            await start;
            using var upload = new OcsUpload(budget);
            await upload.ReceiveAsync(name, payload.Length, payload, default);
            Assert.Equal(200, lease.Room.Stage(writer.Participant!, upload, clock.Now).Status);
            return upload.Blobs[id];
        }
    }

    [Fact]
    public async Task Byte_pressure_makes_room_for_an_upload_and_preserves_a_retained_response_and_a_holder()
    {
        var clock = new ManualClock();
        using var registry = new OcsRoomRegistry(clock, maxRooms: 3);
        var budget = new OcsBlobBudget(registry, capacity: 96);
        var provider = TestStorage.Memory();
        using var package = new OcsPackage(provider, budget);
        var head = await CreateDocumentAsync(new(provider), "response");
        var idle = head with { ResourceId = Guid.NewGuid() };
        var active = head with { ResourceId = Guid.NewGuid() };
        var payload = Enumerable.Range(1, 17).Select(i => (byte)i).ToArray();
        var hash = new OcsBlobHash();
        hash.Append(payload);
        string id = hash.Finish();
        string name = OcsFrameCodec.BlobReferenceToFrameName(id);
        OcsReply response;
        using (var first = await registry.EnterAsync(head.ResourceId, default))
        {
            Join(first.Room, head, IssueTicket(head, clock.Now.AddHours(1)), "response");
            var blob = new OcsBlob(id, payload.Length, budget);
            blob.Append(payload);
            var value = new OcsValue(id, payload.Length, null);
            first.Room.Alternate.Add("alt/response", new(value, blob, (uint)payload.Length));
            var selected = OcsPackage.Select(first.Room, [new("alt/response", [value])], new(), new { }, default);
            response = await package.OpenAsync(selected, head, default);
            Assert.Equal(200, response.Status);
        }

        await using var retained = response.Lease!;
        OcsBlob cached;
        using (var second = await registry.EnterAsync(idle.ResourceId, default))
            cached = await Stage(second.Room, idle);

        using var holder = await registry.EnterAsync(active.ResourceId, default);
        var held = await Stage(holder.Room, active);
        using var incoming = new OcsUpload(budget);
        await Task.Run(async () => await incoming.ReceiveAsync(name, payload.Length, payload, default))
            .WaitAsync(TimeSpan.FromSeconds(5));

        Assert.Equal(32, incoming.Blobs[id].ReservedBytes);
        Assert.Empty(cached.Blocks);
        Assert.Equal(1, holder.Room.Count);
        Assert.NotEmpty(held.Blocks);
        Assert.Throws<OcsCapacityException>(() => budget.Rent(1));
        using (var evicted = await registry.EnterAsync(head.ResourceId, default))
            Assert.True(evicted.Room.IsEmpty);
        var source = Assert.Single(response.Blobs);
        await using var stream = await source.OpenReadAsync(default);
        byte[] delivered = new byte[payload.Length];
        await stream.ReadExactlyAsync(delivered);
        Assert.Equal(payload, delivered);

        async ValueTask<OcsBlob> Stage(OcsRoom room, DocumentHead document)
        {
            string participant = Join(room, document, IssueTicket(document, clock.Now.AddHours(1)), "writer").Participant!;
            using var upload = new OcsUpload(budget);
            await upload.ReceiveAsync(name, payload.Length, payload, default);
            Assert.Equal(200, room.Stage(participant, upload, clock.Now).Status);
            return upload.Blobs[id];
        }
    }

    [Fact]
    public async Task A_full_registry_rejects_another_document_while_the_current_room_has_a_waiter()
    {
        var clock = new ManualClock();
        using var registry = new OcsRoomRegistry(clock, maxRooms: 1);
        var head = await CreateDocumentAsync(new(TestStorage.Memory()), "queued");
        using var holder = await registry.EnterAsync(head.ResourceId, default);
        var joined = Join(holder.Room, head, IssueTicket(head, clock.Now.AddHours(1)), "holder");
        var waiting = registry.EnterAsync(head.ResourceId, default).AsTask();
        Assert.False(waiting.IsCompleted);

        try
        {
            clock.Now += TimeSpan.FromMinutes(2);
            registry.Sweep();
            await Assert.ThrowsAsync<OfficeRealTimeAdmissionBusyException>(
                () => registry.EnterAsync(Guid.NewGuid(), default).AsTask());
            Assert.Equal(joined.Session, holder.Room.Id);
        }
        finally { holder.Dispose(); }

        using var next = await waiting.WaitAsync(TimeSpan.FromSeconds(5));
        Assert.Equal(joined.Session, next.Room.Id);
    }
}
