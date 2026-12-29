using CellBridge.AspNetCore;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsRoomStoreTests
{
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
            response = await package.ReadAsync(first.Room, head, [new("alt/response", [value])], new(), new { }, default);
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
