using System.Globalization;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed class OcsReceiptPersistenceTests
{
    [Fact]
    public async Task Incremental_reads_merge_reused_slots_and_older_cursors_get_a_snapshot()
    {
        var (repository, head) = await CreateDocumentAsync();
        var writer = new OcsRoom();
        var participant = Join(writer, head, "writer");
        await CommitAsync(repository, head, writer);
        var reader = new OcsRoom();
        var budget = new OcsBlobBudget();
        var revision = writer.Revision;
        var requests = Enumerable.Range(0, 291).Select(i => Update(revision, i)).ToArray();

        for (int i = 0; i < 61; i++) await AppendAsync(writer, i);
        reader.Refresh(await repository.ReadCollaborationAsync(head.ResourceId, after: null), budget, default);
        for (int i = 61; i < 71; i++)
        {
            if (i == 64)
            {
                var ticket = Ticket(head);
                Assert.True(writer.TryRenew(participant, ticket));
                await CommitAsync(repository, head, writer);
            }
            await AppendAsync(writer, i);
        }

        var skipped = await repository.ReadCollaborationAsync(head.ResourceId, reader.Cursor);
        Assert.False(skipped.IsSnapshot);
        Assert.Equal(11, skipped.Records.Count);
        reader.Refresh(skipped with { Records = skipped.Records.Reverse().ToArray() }, budget, default);
        AssertWindow(reader, participant, requests[..71]);

        // A peer can take over writes using only the slot records it refreshed.
        await AppendAsync(reader, 71);
        writer.Refresh(await repository.ReadCollaborationAsync(head.ResourceId, writer.Cursor), budget, default);
        for (int i = 72; i < 160; i++) await AppendAsync(writer, i);
        var wrapped = await repository.ReadCollaborationAsync(head.ResourceId, reader.Cursor);
        Assert.False(wrapped.IsSnapshot);
        Assert.Equal(64, wrapped.Records.Count);
        Assert.Empty(wrapped.Removed);
        reader.Refresh(wrapped, budget, default);
        AssertWindow(reader, participant, requests[..160]);

        var unchanged = new OcsValue("unchanged", 8, "");
        reader.InstallManifest(new(new() { ["main/keep"] = unchanged }, null));
        for (int i = 160; i < requests.Length; i++) await AppendAsync(writer, i);
        var snapshot = await repository.ReadCollaborationAsync(head.ResourceId, reader.Cursor);
        Assert.True(snapshot.IsSnapshot);
        Assert.Equal(66, snapshot.Records.Count);
        reader.Refresh(snapshot, budget, default);
        Assert.Same(unchanged, reader.Main["main/keep"]);
        AssertWindow(reader, participant, requests);
        Assert.Equal(revision, reader.Revision);

        async Task AppendAsync(OcsRoom room, int index)
        {
            room.Apply(participant, requests[index], [], null, null, null, []);
            var change = await CommitAsync(repository, head, room);
            var row = Assert.Single(change.Records);
            Assert.Equal($"r:{participant}:{index % 64:D2}", row.Key);
            Assert.InRange(row.Header.Length, 1, 900);
            Assert.Empty(row.Pages);
            Assert.Empty(change.Removed);
        }
    }

    [Fact]
    public async Task An_evicted_request_id_can_be_reused_with_a_new_fingerprint()
    {
        var (repository, head) = await CreateDocumentAsync();
        var writer = new OcsRoom();
        var participant = Join(writer, head, "writer");
        var original = Update(writer.Revision, 0);
        var reused = original with { Fingerprint = new string('B', 64) };
        writer.Apply(participant, original, [], null, null, null, []);
        await CommitAsync(repository, head, writer);
        Assert.True(writer.IsReplay(participant, reused, out long mismatch));
        Assert.Equal(0, mismatch);
        for (int i = 1; i <= 64; i++)
        {
            writer.Apply(participant, Update(writer.Revision, i), [], null, null, null, []);
            await CommitAsync(repository, head, writer);
        }
        Assert.False(writer.IsReplay(participant, reused, out _));
        writer.Apply(participant, reused, [], null, null, null, []);
        await CommitAsync(repository, head, writer);

        var restarted = new OcsRoom();
        restarted.Refresh(await repository.ReadCollaborationAsync(head.ResourceId, after: null), new(), default);
        Assert.True(restarted.IsReplay(participant, reused, out long sequence));
        Assert.Equal(writer.Sequence, sequence);
        Assert.True(restarted.IsReplay(participant, original, out mismatch));
        Assert.Equal(0, mismatch);
    }

    [Theory]
    [InlineData(2)]
    [InlineData(64)]
    public async Task Old_queues_age_out_across_restarts_and_incremental_reads(int legacyCount)
    {
        var (repository, head) = await CreateDocumentAsync();
        var writer = new OcsRoom();
        var participant = Join(writer, head, "writer");
        var leaver = Join(writer, head, "leaver");
        var legacyKey = "r:" + participant;
        var leaverKey = "r:" + leaver;
        var requests = Enumerable.Range(0, legacyCount + 65).Select(i => Update(writer.Revision, i)).ToArray();
        var legacy = JsonSerializer.SerializeToUtf8Bytes(requests.Take(legacyCount)
            .Select(request => new { request.RequestId, request.Fingerprint, Sequence = writer.Sequence }).ToArray());
        var join = writer.PrepareChange();
        Assert.True(await repository.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion, join with
        {
            Records = [.. join.Records, new(legacyKey, legacy, []), new(leaverKey, legacy, [])],
        }));

        var budget = new OcsBlobBudget();
        var old = await repository.ReadCollaborationAsync(head.ResourceId, after: null);
        writer.Refresh(old, budget, default);
        var reader = new OcsRoom();
        reader.Refresh(old, budget, default);
        Assert.False(writer.Modified);
        AssertWindow(writer, participant, requests[..legacyCount]);

        for (int i = 0; i < 3; i++) await AppendAsync(i);
        writer.Apply(leaver, requests[legacyCount], [], null, null, null, []);
        await CommitAsync(repository, head, writer);
        writer.Leave(leaver);
        var departure = await CommitAsync(repository, head, writer);
        Assert.Equal(new[] { $"m:{leaver}", leaverKey, $"{leaverKey}:00" }.Order(), departure.Removed.Order());

        var mixed = await repository.ReadCollaborationAsync(head.ResourceId, after: null);
        writer = new OcsRoom();
        writer.Refresh(mixed with { Records = mixed.Records.Reverse().ToArray() }, budget, default);
        Assert.Contains(mixed.Records, row => row.Key == legacyKey);
        AssertWindow(writer, participant, requests[..(legacyCount + 3)]);
        for (int i = 3; i < 65; i++) await AppendAsync(i);

        var incremental = await repository.ReadCollaborationAsync(head.ResourceId, reader.Cursor);
        Assert.False(incremental.IsSnapshot);
        Assert.Contains(legacyKey, incremental.Removed);
        reader.Refresh(incremental, budget, default);
        AssertWindow(reader, participant, requests);
        Assert.False(reader.IsReplay(leaver, requests[0], out _));
        var current = await repository.ReadCollaborationAsync(head.ResourceId, after: null);
        Assert.Equal(66, current.Records.Count);
        Assert.DoesNotContain(current.Records, row => row.Key == legacyKey);

        async Task AppendAsync(int index)
        {
            writer.Apply(participant, requests[legacyCount + index], [], null, null, null, []);
            var change = await CommitAsync(repository, head, writer);
            var row = Assert.Single(change.Records);
            Assert.Equal($"{legacyKey}:{index % 64:D2}", row.Key);
            Assert.InRange(row.Header.Length, 1, 900);
            Assert.Equal(index == 63 ? [legacyKey] : Array.Empty<string>(), change.Removed);
        }
    }

    private static void AssertWindow(OcsRoom room, string participant, OcsUpdate[] accepted)
    {
        var first = Math.Max(0, accepted.Length - 64);
        for (int i = 0; i < accepted.Length; i++)
        {
            Assert.Equal(i >= first, room.IsReplay(participant, accepted[i], out long sequence));
            Assert.Equal(i >= first ? accepted[i].Base.SequenceNumber : 0, sequence);
        }
    }

    private static OcsUpdate Update(OcsRevision revision, int id) => new(
        new string('漢', 124) + id.ToString("D4", CultureInfo.InvariantCulture),
        revision, [], null, false, new string('A', 64));

    private static async Task<(ICollaborationRepository Repository, DocumentHead Head)> CreateDocumentAsync()
    {
        var storage = TestStorage.Memory();
        var head = Assert.IsType<DocumentHead>(await new CellBridgeDocumentService(storage)
            .CreateAsync("/receipt.xlsx", [1, 2, 3], TestActor.Value));
        return (Assert.IsAssignableFrom<ICollaborationRepository>(storage.Documents), head);
    }

    private static OcsTicket Ticket(DocumentHead head) => new(Guid.NewGuid(), head.ResourceId,
        head.LifecycleGeneration, TestActor.Value, head.Security.AuthorizationPolicy, "", "", DateTimeOffset.UtcNow.AddHours(1));

    private static string Join(OcsRoom room, DocumentHead head, string client) =>
        Assert.IsType<string>(room.Join(head, Ticket(head), client, requestedSession: null, existing: false));

    private static async Task<CollaborationChange> CommitAsync(ICollaborationRepository repository, DocumentHead head,
        OcsRoom room)
    {
        var change = room.PrepareChange();
        Assert.True(await repository.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion, change));
        room.Committed(change);
        return change;
    }
}
