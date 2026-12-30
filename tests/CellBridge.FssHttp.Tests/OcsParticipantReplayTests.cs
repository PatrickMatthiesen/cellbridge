using System.Globalization;
using System.Net;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    [Fact]
    public async Task More_than_64_peer_updates_preserve_a_writers_reply_on_both_hosts_and_after_restart()
    {
        await using var observingHost = await Fixture.StartAsync();
        using var owner = observingHost.Client("writer");
        using var observingOcs = observingHost.Client();
        await using var nativeWriter = await OpenExcelWriterAsync(owner);
        var clientId = nativeWriter.ClientId.ToString("B");
        var ticket = await observingHost.GetTicketAsync(owner);
        var clockPrefix = Guid.NewGuid();
        var parts = CreateRevisionParts();
        Session writer;
        JsonElement baseline;
        JsonElement edited;
        string original;
        await using (var updateHost = await Fixture.StartAsync(shared: observingHost))
        {
            using var updateOcs = updateHost.Client();
            writer = await JoinAsync(updateOcs, ticket, clientId);
            var (initial, _) = await GetRevisionAsync(updateOcs, ticket, writer);
            baseline = initial.GetProperty("NewRevisionId");
            original = UpdateControl(baseline, clientId, clockPrefix, 1, "shared-id", parts);
            await StageAsync(updateOcs, ticket, writer, parts);
            edited = AssertNextRevision(baseline, await AcceptUpdateAsync(updateOcs, ticket, writer, original));

            var participants = new HashSet<string>(StringComparer.Ordinal) { writer.ParticipantId };
            for (int i = 0; i < 65; i++)
            {
                // Distinct grants create distinct participants while sharing the native write lock.
                var peerTicket = await observingHost.GetTicketAsync(owner);
                var peer = await JoinAsync(updateOcs, peerTicket, clientId);
                Assert.True(participants.Add(peer.ParticipantId));
                var noChange = UpdateControl(edited, clientId, clockPrefix, 2, "shared-id", parts);
                var accepted = await AcceptUpdateAsync(updateOcs, peerTicket, peer, noChange);
                Assert.True(JsonElement.DeepEquals(edited, accepted.GetProperty("NewRevisionId")));
                // Keep the observing host within the repository's incremental read window.
                if (i == 32) await GetRevisionAsync(observingOcs, ticket, writer, PollControl(edited));
            }
            var sameHost = await AcceptUpdateAsync(updateOcs, ticket, writer, original, replay: true);
            Assert.True(JsonElement.DeepEquals(edited, sameHost.GetProperty("NewRevisionId")));
        }

        var warmHost = await AcceptUpdateAsync(observingOcs, ticket, writer, original, replay: true);
        Assert.True(JsonElement.DeepEquals(edited, warmHost.GetProperty("NewRevisionId")));

        await using var restarted = await Fixture.StartAsync(shared: observingHost);
        using var restartedOcs = restarted.Client();
        var recovered = await AcceptUpdateAsync(restartedOcs, ticket, writer, original, replay: true);
        Assert.True(JsonElement.DeepEquals(edited, recovered.GetProperty("NewRevisionId")));
        var mismatch = UpdateControl(baseline, clientId, clockPrefix, 2, "shared-id", parts);
        using var request = SessionRequest(ticket, writer, "UPDATE", mismatch);
        await AssertRejectedAsync(restartedOcs, request, HttpStatusCode.Conflict);
    }
}

public sealed class OcsParticipantReplayTests
{
    [Fact]
    public async Task A_member_keeps_only_64_receipts_through_renewal_and_loses_them_on_expiry_or_leave()
    {
        var storage = TestStorage.Memory();
        var repository = Assert.IsAssignableFrom<ICollaborationRepository>(storage.Documents);
        var head = Assert.IsType<DocumentHead>(await new CellBridgeDocumentService(storage)
            .CreateAsync("/replay.xlsx", [1, 2, 3], TestActor.Value));
        var room = new OcsRoom();
        var budget = new OcsBlobBudget();
        var now = DateTimeOffset.UtcNow;
        var ticket = NewTicket(head, now.AddMinutes(1));
        var participant = Join(room, head, ticket, "writer");
        var other = Join(room, head, NewTicket(head, now.AddHours(1)), "peer");
        await CommitAsync(repository, head, room);

        var revision = room.Revision;
        var requests = Enumerable.Range(0, 65).Select(i => new OcsUpdate(
            new string('漢', 124) + "😀" + i.ToString("D2", CultureInfo.InvariantCulture),
            revision, [], null, false, new string('A', 64))).ToArray();
        var warmRoom = new OcsRoom();
        for (int i = 0; i < requests.Length; i++)
        {
            room.Apply(participant, requests[i], [], null, null, null, []);
            var change = await CommitAsync(repository, head, room);
            var record = Assert.Single(change.Records);
            Assert.Equal($"r:{participant}:{i % 64:D2}", record.Key);
            Assert.InRange(record.Header.Length, 1, 900);
            Assert.Empty(record.Pages);
            Assert.Empty(change.Removed);
            if (i != 63) continue;
            warmRoom.Refresh(await repository.ReadCollaborationAsync(head.ResourceId, after: null), budget, default);
            Assert.True(warmRoom.IsReplay(participant, requests[0], out _));
        }
        Assert.Equal(revision, room.Revision);
        Assert.False(room.IsReplay(participant, requests[0], out _));
        var replacement = await repository.ReadCollaborationAsync(head.ResourceId, warmRoom.Cursor);
        Assert.False(replacement.IsSnapshot);
        Assert.Single(replacement.Records);
        warmRoom.Refresh(replacement, budget, default);
        Assert.False(warmRoom.IsReplay(participant, requests[0], out _));
        Assert.True(warmRoom.IsReplay(participant, requests[^1], out _));

        var renewed = NewTicket(head, now.AddMinutes(2));
        Assert.True(room.TryRenew(participant, renewed));
        Assert.Equal("m:" + participant, Assert.Single((await CommitAsync(repository, head, room)).Records).Key);

        var restarted = new OcsRoom();
        var snapshot = await repository.ReadCollaborationAsync(head.ResourceId, after: null);
        Assert.Equal(67, snapshot.Records.Count);
        restarted.Refresh(snapshot, budget, default);
        Assert.True(restarted.IsMember("writer", room.Id, participant, renewed.Id, ticket.ExpiresUtc));
        Assert.False(restarted.IsReplay(participant, requests[0], out _));
        foreach (var request in requests[1..])
        {
            Assert.True(restarted.IsReplay(participant, request, out long accepted));
            Assert.Equal(revision.SequenceNumber, accepted);
        }
        Assert.False(restarted.IsReplay(other, requests[^1], out _));

        restarted.Expire(renewed.ExpiresUtc);
        var expired = await CommitAsync(repository, head, restarted);
        var expiredKeys = snapshot.Records.Where(record =>
            record.Key == "m:" + participant || record.Key.StartsWith($"r:{participant}:", StringComparison.Ordinal));
        Assert.Equal(expiredKeys.Select(record => record.Key).Order(), expired.Removed.Order());
        var incremental = await repository.ReadCollaborationAsync(head.ResourceId, room.Cursor);
        Assert.False(incremental.IsSnapshot);
        room.Refresh(incremental, budget, default);
        Assert.False(room.IsReplay(participant, requests[^1], out _));

        room.Apply(other, requests[^1], [], null, null, null, []);
        await CommitAsync(repository, head, room);
        var returned = Join(room, head, NewTicket(head, now.AddHours(1)), "writer");
        Assert.NotEqual(participant, returned);
        Assert.False(room.IsReplay(returned, requests[^1], out _));
        room.Leave(other);
        var departed = await CommitAsync(repository, head, room);
        Assert.Contains($"r:{other}:00", departed.Removed);
        Assert.False(room.IsReplay(other, requests[^1], out _));
        var afterLeave = await repository.ReadCollaborationAsync(head.ResourceId, after: null);
        Assert.DoesNotContain(afterLeave.Records, record => record.Key.StartsWith("r:", StringComparison.Ordinal));
    }

    [Fact]
    public async Task Escaped_delta_that_exceeds_the_page_falls_back_to_the_complete_dictionary()
    {
        var head = Assert.IsType<DocumentHead>(await new CellBridgeDocumentService(TestStorage.Memory())
            .CreateAsync("/delta.xlsx", [1, 2, 3], TestActor.Value));
        var room = new OcsRoom();
        var participant = Join(room, head, NewTicket(head, DateTimeOffset.UtcNow.AddMinutes(1)), "writer");
        var changedKeys = Enumerable.Range(0, 100)
            .Select(i => "main/" + new string('漢', 500) + "😀" + i.ToString(CultureInfo.InvariantCulture)).ToArray();
        foreach (var key in changedKeys) room.Main.Add(key, new("stored", 1, ""));
        var baseline = room.Revision;
        room.Apply(participant, new("fits", baseline, [], null, false, "fits"), [], null, null, null, changedKeys[..20]);
        var fits = room.PrepareChange();
        var delta = Assert.Single(fits.Records, record => record.Key.StartsWith("h:", StringComparison.Ordinal));
        Assert.InRange(delta.Header.Length, 60_000, CollaborationChange.MaxPageBytes);
        Assert.Equal(20, room.Select(baseline.SequenceNumber, out var overlay).Count);
        Assert.True(overlay);
        room.Committed(fits);

        var previous = room.Revision;
        var oversized = new OcsUpdate("oversized", previous, [], null, false, "oversized");
        room.Apply(participant, oversized, [], null, null, null, changedKeys);
        var fallback = room.PrepareChange();
        Assert.DoesNotContain(fallback.Records, record => record.Key.StartsWith("h:", StringComparison.Ordinal));
        Assert.Contains(delta.Key, fallback.Removed);
        Assert.Equal(changedKeys.Length, room.Select(previous.SequenceNumber, out overlay).Count);
        Assert.False(overlay);
        Assert.True(room.IsReplay(participant, oversized, out long accepted));
        Assert.Equal(previous.SequenceNumber + 1, accepted);
    }

    private static OcsTicket NewTicket(DocumentHead head, DateTimeOffset expires) =>
        new(Guid.NewGuid(), head.ResourceId, head.LifecycleGeneration, TestActor.Value,
            head.Security.AuthorizationPolicy, "", "", expires);

    private static string Join(OcsRoom room, DocumentHead head, OcsTicket ticket, string client) =>
        Assert.IsType<string>(room.Join(head, ticket, client, requestedSession: null, existing: false));

    private static async Task<CollaborationChange> CommitAsync(ICollaborationRepository repository, DocumentHead head,
        OcsRoom room)
    {
        var change = room.PrepareChange();
        Assert.True(await repository.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion, change));
        room.Committed(change);
        return change;
    }
}
