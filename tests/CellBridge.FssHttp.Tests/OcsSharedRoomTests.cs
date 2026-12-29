using System.Net;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.Client.Excel;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    [Fact]
    public async Task A_rejected_join_does_not_repeat_the_same_write_when_the_room_has_not_changed()
    {
        var store = new RefusingRepository();
        await using var fixture = await Fixture.StartAsync(rooms: store);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        using var request = JoinRequest(await fixture.GetTicketAsync(owner));
        await AssertRejectedAsync(ocs, request, HttpStatusCode.Conflict);
        Assert.Equal(1, store.Attempts);
    }

    private sealed class RefusingRepository : ICollaborationRepository
    {
        internal int Attempts { get; private set; }

        public ValueTask<PendingCollaborationRead?> ReadPendingCollaborationAsync(Guid resourceId, CancellationToken ct) =>
            ValueTask.FromResult<PendingCollaborationRead?>(null);

        public ValueTask<CollaborationRead> ReadCollaborationAsync(Guid resourceId, CollaborationCursor? after,
            CancellationToken cancellationToken) => ValueTask.FromResult(CollaborationRead.Empty);

        public ValueTask<bool> TryApplyCollaborationAsync(Guid resourceId, long expectedStateVersion,
            CollaborationChange change, CancellationToken cancellationToken)
        {
            Assert.Equal(1, ++Attempts);
            return ValueTask.FromResult(false);
        }

        public ValueTask<int> ExpireCollaborationAsync(DateTime utcNow, int limit,
            CancellationToken cancellationToken) => ValueTask.FromResult(0);
    }

    [Fact]
    public async Task Owner_can_discard_a_crashed_Excel_room_after_its_renewed_ticket_expires()
    {
        var clock = new TicketClock();
        await using var first = await Fixture.StartAsync(clock: clock);
        await using var peer = await Fixture.StartAsync(clock: clock, shared: first);
        using var owner = first.Client("writer");
        using var ocs = first.Client();
        using var remote = peer.Client();
        var documents = peer.Services.GetRequiredService<CellBridgeDocumentService>();
        var ticket = await first.GetTicketAsync(owner);
        Guid resource;
        Session session;
        Ticket replacement;
        await using (var excel = await OpenExcelWriterAsync(owner))
        {
            Assert.True(Guid.TryParse(excel.ResourceId, out resource));
            session = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
            var (initial, _) = await GetRevisionAsync(ocs, ticket, session);
            await AcceptPendingCellEditAsync(ocs, ticket, session, initial.GetProperty("NewRevisionId"));
            var active = await documents.GetPendingCollaborationAsync(resource, TestActor.Value);
            Assert.NotNull(active);
            Assert.Equal(ticket.Expires.UtcDateTime, active.LastParticipantExpiresUtc);
            Assert.False(active.CanDiscard);
            Assert.False(await documents.TryDiscardPendingCollaborationAsync(active, TestActor.Value));
            clock.Now += TimeSpan.FromMinutes(1);
            replacement = await first.GetTicketAsync(owner);
            using var renew = RevisionRequest(replacement, session);
            using var renewed = await remote.SendAsync(renew);
            Assert.Equal(HttpStatusCode.OK, renewed.StatusCode);
            Assert.NotEmpty(ReadResponseHeader(renewed, SessionTokenHeader));
            // Close the native writer without an OCS leave or a main/* checkpoint.
        }

        clock.Now = ticket.Expires;
        var waiting = await documents.GetPendingCollaborationAsync(resource, TestActor.Value);
        Assert.NotNull(waiting);
        Assert.Equal(replacement.Expires.UtcDateTime, waiting.LastParticipantExpiresUtc);
        Assert.False(waiting.CanDiscard);
        Assert.False(await documents.TryDiscardPendingCollaborationAsync(waiting, TestActor.Value));
        clock.Now = replacement.Expires;
        await using var maintenance = await Fixture.StartAsync(enabled: false, shared: peer, clock: clock);
        var recovery = maintenance.Services.GetRequiredService<CellBridgeDocumentService>();
        var behind = new TicketClock { Now = replacement.Expires.AddSeconds(-1) };
        var lagging = new CellBridgeDocumentService(recovery.Provider, authorizationTimeProvider: behind);
        Assert.False((await lagging.GetPendingCollaborationAsync(resource, TestActor.Value))!.CanDiscard);
        await using (var activeEditor = await OpenExcelWriterAsync(owner))
        {
            var held = await recovery.GetPendingCollaborationAsync(resource, TestActor.Value);
            Assert.NotNull(held);
            Assert.False(held.CanDiscard);
            Assert.False(await recovery.TryDiscardPendingCollaborationAsync(held, TestActor.Value));
        }
        var abandoned = await recovery.GetPendingCollaborationAsync(resource, TestActor.Value);
        Assert.NotNull(abandoned);
        Assert.True(abandoned.CanDiscard);
        var knowledge = await first.FileKnowledgeAsync();
        Assert.True(await recovery.TryDiscardPendingCollaborationAsync(abandoned, TestActor.Value));
        Assert.Equal(knowledge, await first.FileKnowledgeAsync());
        Assert.Equal(first.Workbook, await owner.GetByteArrayAsync(WorkbookPath));

        // Both hosts had the pending edit cached. Rejoining must select the published workbook.
        var freshTicket = await first.GetTicketAsync(owner);
        var fresh = await JoinAsync(ocs, freshTicket);
        Assert.NotEqual(session.SessionId, fresh.SessionId);
        var (snapshot, blobs) = await GetRevisionAsync(remote, freshTicket, fresh);
        AssertWorkbookBlob(snapshot, blobs, ReadZipMember(first.Workbook, WorkbookPart));
        Assert.Null(await recovery.GetPendingCollaborationAsync(resource, TestActor.Value));
        await using var reopened = await OpenExcelWriterAsync(owner);
        var before = reopened.GetSnapshot();
        var change = EditCell(before.Package, "C2", 73);
        Assert.Equal(CellBridgeCommitStatus.Committed, (await reopened.TryCommitAsync(before.Revision, change)).Status);
        Assert.Equal(change, await owner.GetByteArrayAsync(WorkbookPath));
    }

    [Fact]
    public async Task Pending_Excel_edit_survives_the_last_leave_and_a_complete_host_restart()
    {
        var clock = new TicketClock();
        Fixture first;
        Session departed;
        JsonElement baseline;
        JsonElement pending;
        UpdatePart[] parts;
        await using (first = await Fixture.StartAsync(clock: clock))
        {
            await first.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
            using var owner = first.Client("writer");
            using var ocs = first.Client();
            await using var excel = await OpenExcelWriterAsync(owner);
            var ticket = await first.GetTicketAsync(owner);
            departed = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
            var (initial, _) = await GetRevisionAsync(ocs, ticket, departed);
            baseline = initial.GetProperty("NewRevisionId");
            (pending, parts) = await AcceptPendingCellEditAsync(ocs, ticket, departed, baseline);

            using var leave = SessionRequest(ticket, departed, "LEAVE_SESSION", """{"LastKnownHostStateRequired":true}""");
            await AssertRejectedAsync(ocs, leave, HttpStatusCode.Conflict);
            using var poll = RevisionRequest(ticket, departed);
            await AssertRejectedAsync(ocs, poll, HttpStatusCode.Conflict);
        }

        clock.Now += TimeSpan.FromMinutes(6);
        await using var restarted = await Fixture.StartAsync(clock: clock, shared: first);
        var storage = restarted.Services.GetRequiredService<ICollaborationRepository>();
        Assert.Equal(0, await storage.ExpireCollaborationAsync(clock.Now.UtcDateTime, limit: 1));
        using var ownerAfterRestart = restarted.Client("writer");
        using var externalClient = restarted.Client("editor");
        using var recoveredOcs = restarted.Client();

        await using (var external = await OpenExcelWriterAsync(externalClient))
        {
            var unchanged = external.GetSnapshot();
            Assert.Equal(first.Workbook, unchanged.Package);
            var blocked = await external.TryCommitAsync(unchanged.Revision, EditCell(unchanged.Package, "B2", 99));
            Assert.Equal(CellBridgeCommitStatus.Conflict, blocked.Status);
            Assert.False(blocked.HasPendingCommit);
            Assert.Equal(unchanged.Revision, blocked.Revision);
        }
        Assert.Equal(first.Workbook, await ownerAfterRestart.GetByteArrayAsync(WorkbookPath));

        await using (var excel = await OpenExcelWriterAsync(ownerAfterRestart))
        {
            var ticket = await restarted.GetTicketAsync(ownerAfterRestart);
            var recovered = await JoinAsync(recoveredOcs, ticket, excel.ClientId.ToString("B"));
            Assert.Equal(departed.SessionId, recovered.SessionId);
            Assert.NotEqual(departed.ParticipantId, recovered.ParticipantId);
            var (overlay, recoveredBlobs) = await GetRevisionAsync(recoveredOcs, ticket, recovered, PollControl(baseline));
            AssertOverlay(pending, overlay, parts);
            AssertBlobs(recoveredBlobs, parts);

            var saved = await SendPendingCellCheckpointAsync(recoveredOcs, ticket, recovered, pending, Guid.NewGuid(), clock: 1);
            var (afterSave, blobs) = await GetRevisionAsync(recoveredOcs, ticket, recovered, PollControl(saved));
            AssertOverlay(saved, afterSave, []);
            Assert.Empty(blobs);
        }

        await using var externalAfterCheckpoint = await OpenExcelWriterAsync(externalClient);
        var checkpointed = externalAfterCheckpoint.GetSnapshot();
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(checkpointed.Package, 1, "B2")).Value);
        var replacement = EditCell(checkpointed.Package, "C2", 7);
        var committed = await externalAfterCheckpoint.TryCommitAsync(checkpointed.Revision, replacement);
        Assert.Equal(CellBridgeCommitStatus.Committed, committed.Status);
        Assert.Equal(replacement, await ownerAfterRestart.GetByteArrayAsync(WorkbookPath));
    }

    [Fact]
    public async Task Staged_blobs_and_a_stale_writers_retry_survive_the_update_hosts_loss()
    {
        await using var liveHost = await Fixture.StartAsync();
        await liveHost.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
        using var owner = liveHost.Client("writer");
        using var editor = liveHost.Client("editor");
        using var liveOcs = liveHost.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        await using var secondExcel = await OpenExcelWriterAsync(editor);
        var ticket = await liveHost.GetTicketAsync(owner);
        var peerTicket = await liveHost.GetTicketAsync(editor);
        var firstParts = CreateRevisionParts();
        var changes = AppendSecondEdit();
        Session writer;
        Session peer;
        JsonElement winner;
        string firstEdit;
        string rebased;
        await using (var updateHost = await Fixture.StartAsync(shared: liveHost))
        {
            using var updateOcs = updateHost.Client();
            writer = await JoinAsync(updateOcs, ticket, excel.ClientId.ToString("B"));
            peer = await JoinAsync(liveOcs, peerTicket, secondExcel.ClientId.ToString("B"));
            Assert.Equal(writer.SessionId, peer.SessionId);
            var (baseline, _) = await GetRevisionAsync(liveOcs, ticket, writer);
            var start = baseline.GetProperty("NewRevisionId");

            await StageAsync(liveOcs, ticket, writer, firstParts);
            firstEdit = UpdateControl(start, writer.ClientId, Guid.NewGuid(), 1, "first", firstParts);
            var accepted = await AcceptUpdateAsync(updateOcs, ticket, writer, firstEdit);
            winner = AssertNextRevision(start, accepted);

            var prefix = Guid.NewGuid();
            var proposed = CreateRevisionParts(operation: """<c r="C3"><c t="b"><v>1</v></c></c>""");
            var stale = UpdateControl(start, peer.ClientId, prefix, 1, "second", proposed, getNewRevisionContent: true);
            using (var request = SessionRequestWithBlobs(peerTicket, peer, "UPDATE", stale, proposed))
            using (var response = await liveOcs.SendAsync(request))
            {
                var (control, blobs) = await ReadReplyAsync(response);
                Assert.False(control.GetProperty("ChangeAccepted").GetBoolean());
                Assert.False(control.GetProperty("UpdateSkippedDueToReplay").GetBoolean());
                var overlay = new
                {
                    NewRevisionId = control.GetProperty("NewRevisionId"),
                    RevisionContentFormat = control.GetProperty("NewRevisionContentFormat"),
                    RevisionContent = Assert.Single(control.GetProperty("NewRevisionContent").EnumerateArray()),
                };
                AssertOverlay(winner, JsonSerializer.SerializeToElement(overlay), firstParts);
                AssertBlobs(blobs, firstParts);
            }

            await StageAsync(updateOcs, peerTicket, peer, changes);
            rebased = UpdateControl(winner, peer.ClientId, prefix, 1, "rebased", changes);
        }

        await using var replacementHost = await Fixture.StartAsync(shared: liveHost);
        using var replacementOcs = replacementHost.Client();
        var replay = await AcceptUpdateAsync(replacementOcs, ticket, writer, firstEdit, replay: true);
        Assert.True(JsonElement.DeepEquals(winner, replay.GetProperty("NewRevisionId")));
        var merged = AssertNextRevision(winner, await AcceptUpdateAsync(replacementOcs, peerTicket, peer, rebased));
        var (observed, payloads) = await GetRevisionAsync(liveOcs, ticket, writer, PollControl(winner));
        AssertOverlay(merged, observed, changes);
        AssertBlobs(payloads, changes);
        Assert.Equal(liveHost.Workbook, await owner.GetByteArrayAsync(WorkbookPath));
    }

    [Fact]
    public async Task Two_hosts_join_more_than_128_distinct_readers_and_writers_into_one_room()
    {
        const int clientCount = 130;
        static string User(int index) => $"room-client-{index}";
        static bool Reader(int index) => index % 2 == 0;
        await using var first = await Fixture.StartAsync();
        await using var second = await Fixture.StartAsync(shared: first);
        await first.SetAccessAsync(Enumerable.Range(0, clientCount).Select(index =>
            KeyValuePair.Create("tests:" + User(index), Reader(index) ? DocumentAccess.Read : DocumentAccess.Read | DocumentAccess.Write)));
        using var firstOcs = first.Client();
        using var secondOcs = second.Client();
        var members = new (Ticket Ticket, Session Session, int Count)[clientCount];
        for (int i = 0; i < members.Length; i += 2)
        {
            using var readerClient = first.Client(User(i));
            using var writerClient = second.Client(User(i + 1));
            var tickets = await Task.WhenAll(first.GetTicketAsync(readerClient), second.GetTicketAsync(writerClient));
            var joined = await Task.WhenAll(
                JoinWithCountAsync(secondOcs, tickets[0], $"office-client-{i}", SharedReadOnlyJoin(readOnlyFormats: i % 4 == 0)),
                JoinWithCountAsync(firstOcs, tickets[1], $"office-client-{i + 1}", JoinControl));
            members[i] = (tickets[0], joined[0].Session, joined[0].Count);
            members[i + 1] = (tickets[1], joined[1].Session, joined[1].Count);
        }

        var room = members[0].Session.SessionId;
        Assert.All(members, member => Assert.Equal(room, member.Session.SessionId));
        Assert.Equal(clientCount, members.Select(member => member.Session.ParticipantId).Distinct().Count());
        Assert.Equal(Enumerable.Range(1, clientCount), members.Select(member => member.Count).Order());

        var (readTicket, reader, _) = members[0];
        var (otherReadTicket, otherReader, _) = members[2];
        var (writeTicket, writer, _) = members[1];
        var (snapshot, blobs) = await GetRevisionAsync(firstOcs, readTicket, reader);
        var baseline = snapshot.GetProperty("NewRevisionId");
        AssertWorkbookBlob(snapshot, blobs, ReadZipMember(first.Workbook, WorkbookPart));
        var workbookBlob = Assert.Single(blobs, blob => blob.Reference == GetWorkbookValue(snapshot).GetProperty("BlobReference").GetString());
        var get = JsonSerializer.Serialize(new { Blobs = new[] { workbookBlob.Reference } });
        using (var request = SessionRequest(readTicket, reader, "GET_BLOBS", get))
        using (var response = await secondOcs.SendAsync(request))
        {
            var (_, fetched) = await ReadReplyAsync(response);
            var actual = Assert.Single(fetched);
            Assert.Equal(workbookBlob.Reference, actual.Reference);
            Assert.Equal(workbookBlob.Payload.ToArray(), actual.Payload.ToArray());
        }
        await AssertSharedReadOnlyAsync(secondOcs, readTicket, reader, baseline);
        await AssertSharedReadOnlyAsync(firstOcs, otherReadTicket, otherReader, baseline);
        var (unchanged, unchangedBlobs) = await GetRevisionAsync(secondOcs, writeTicket, writer, PollControl(baseline));
        AssertOverlay(baseline, unchanged, []);
        Assert.Empty(unchangedBlobs);

        using (var leave = SessionRequest(readTicket, reader, "LEAVE_SESSION", "{}"))
        using (var response = await firstOcs.SendAsync(leave))
        {
            var (left, finalBlobs) = await ReadReplyAsync(response);
            Assert.True(JsonElement.DeepEquals(baseline, SavedRevision(left)));
            Assert.Empty(finalBlobs);
        }
        using (var departed = RevisionRequest(readTicket, reader))
            await AssertRejectedAsync(secondOcs, departed, HttpStatusCode.Conflict);
        var (_, returned) = await JoinWithCountAsync(secondOcs, readTicket, reader.ClientId, SharedReadOnlyJoin(readOnlyFormats: true));
        Assert.Equal(clientCount, returned);

        await second.SetAccessAsync([KeyValuePair.Create("tests:" + User(2), DocumentAccess.None)]);
        using (var revoked = RevisionRequest(otherReadTicket, otherReader))
            await AssertRejectedAsync(firstOcs, revoked, HttpStatusCode.Forbidden);
        using (var rejoin = JoinRequest(otherReadTicket, otherReader.ClientId, Frame(SharedReadOnlyJoin(readOnlyFormats: false))))
            await AssertRejectedAsync(secondOcs, rejoin, HttpStatusCode.Forbidden);
        var (remaining, remainingBlobs) = await GetRevisionAsync(firstOcs, writeTicket, writer, PollControl(baseline));
        AssertOverlay(baseline, remaining, []);
        Assert.Empty(remainingBlobs);
        using var owner = second.Client("writer");
        Assert.Equal(first.Workbook, await owner.GetByteArrayAsync(WorkbookPath));
    }

    [Fact]
    public async Task A_writable_ticket_with_a_native_lock_cannot_modify_a_read_only_session_on_either_host()
    {
        await using var first = await Fixture.StartAsync();
        await using var second = await Fixture.StartAsync(shared: first);
        using var owner = first.Client("writer");
        using var firstOcs = first.Client();
        using var secondOcs = second.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await first.GetTicketAsync(owner);
        var (reader, _) = await JoinWithCountAsync(secondOcs, ticket, excel.ClientId.ToString("B"),
            SharedReadOnlyJoin(readOnlyFormats: false));
        var (snapshot, _) = await GetRevisionAsync(firstOcs, ticket, reader);
        var baseline = snapshot.GetProperty("NewRevisionId");
        var storage = first.Services.GetRequiredService<ICollaborationRepository>();
        Assert.True(Guid.TryParse(excel.ResourceId, out var resource));
        var before = await storage.ReadCollaborationAsync(resource, after: null);
        Assert.NotNull(before.State);
        await AssertSharedReadOnlyAsync(firstOcs, ticket, reader, baseline);
        await AssertSharedReadOnlyAsync(secondOcs, ticket, reader, baseline);
        var after = await storage.ReadCollaborationAsync(resource, before.State.Cursor);
        Assert.Equal(before.State, after.State);
        Assert.Empty(after.Records);
        Assert.Empty(after.Removed);
        var (unchanged, blobs) = await GetRevisionAsync(secondOcs, ticket, reader, PollControl(baseline));
        AssertOverlay(baseline, unchanged, []);
        Assert.Empty(blobs);
        Assert.Equal(first.Workbook, await owner.GetByteArrayAsync(WorkbookPath));

        using (var leave = SessionRequest(ticket, reader, "LEAVE_SESSION", "{}"))
        using (var response = await secondOcs.SendAsync(leave))
            await ReadReplyAsync(response);
        var writer = await JoinAsync(firstOcs, ticket, excel.ClientId.ToString("B"));
        var (fresh, _) = await GetRevisionAsync(secondOcs, ticket, writer);
        await AcceptPendingCellEditAsync(secondOcs, ticket, writer, fresh.GetProperty("NewRevisionId"));
    }

    [Fact]
    public async Task PowerPoint_recovers_the_saved_native_revision_after_a_complete_host_restart()
    {
        Fixture first;
        Ticket ticket;
        Session writer;
        JsonElement start;
        JsonElement saved;
        UpdatePart[] changes;
        byte[] published;
        await using (first = await Fixture.StartAsync(originalWorkbook: CreateOcsPresentation(), documentPath: PresentationPath))
        {
            using var owner = first.Client("writer");
            using var ocs = first.Client();
            await using var nativeWriter = await OpenPresentationWriterAsync(owner);
            ticket = await first.GetTicketAsync(owner);
            writer = await JoinPresentationAsync(ocs, ticket, nativeWriter.ClientId.ToString("B"));
            var (snapshot, blobs) = await GetRevisionAsync(ocs, ticket, writer, PresentationPoll());
            start = snapshot.GetProperty("NewRevisionId");
            var slide = ReadPresentationBlob(PresentationParts(snapshot)[WireSlide], blobs);
            Assert.Single(slide.Descendants(DrawingXml + "t")).Value = UpdatedTitle;
            changes = [CreatePart(WireSlide, slide.ToString(SaveOptions.DisableFormatting))];
            await StageAsync(ocs, ticket, writer, changes);
            var update = PresentationUpdate(start, changes);
            var accepted = await AcceptUpdateAsync(ocs, ticket, writer, update);
            saved = AssertNextRevision(start, accepted);
            Assert.True(JsonElement.DeepEquals(saved, SavedRevision(accepted)));
            published = await owner.GetByteArrayAsync(PresentationPath);
            AssertPresentationTitle(published, UpdatedTitle);
        }

        await using var restarted = await Fixture.StartAsync(shared: first);
        using var restartedOwner = restarted.Client("writer");
        using var restartedOcs = restarted.Client();
        var (overlay, recoveredBlobs) = await GetRevisionAsync(restartedOcs, ticket, writer, PresentationPoll(start));
        AssertOverlay(saved, overlay, changes);
        AssertBlobs(recoveredBlobs, changes);
        Assert.Equal(published, await restartedOwner.GetByteArrayAsync(PresentationPath));
    }

    private static string SharedReadOnlyJoin(bool readOnlyFormats) => readOnlyFormats
        ? """{"SupportedFormats":[],"SupportedReadOnlyFormats":["revStream"],"ReadOnlyScenarioType":[1]}"""
        : """{"SupportedFormats":["revStream"],"ReadOnlyScenarioType":[1]}""";

    private static async Task<(Session Session, int Count)> JoinWithCountAsync(HttpClient client, Ticket ticket, string clientId,
        string control)
    {
        using var request = JoinRequest(ticket, clientId, Frame(control));
        using var response = await client.SendAsync(request);
        var (reply, blobs) = await ReadReplyAsync(response);
        Assert.Empty(blobs);
        Assert.Equal("revStream", reply.GetProperty("SessionFormat").GetString());
        var session = new Session(clientId, ReadResponseHeader(response, SessionHeader), ReadResponseHeader(response, ParticipantHeader),
            ReadResponseHeader(response, SessionTokenHeader));
        return (session, reply.GetProperty("ConnectedClientCount").GetInt32());
    }

    private static async Task AssertSharedReadOnlyAsync(HttpClient client, Ticket ticket, Session reader, JsonElement revision)
    {
        var parts = CreateRevisionParts();
        using (var put = BlobRequest(ticket, reader, "PUT_BLOBS", parts))
            await AssertRejectedAsync(client, put, HttpStatusCode.Forbidden);
        var control = UpdateControl(revision, reader.ClientId, Guid.NewGuid(), 1, "read-only-edit", parts);
        using var update = SessionRequestWithBlobs(ticket, reader, "UPDATE", control, parts);
        await AssertRejectedAsync(client, update, HttpStatusCode.Forbidden);
    }
}
