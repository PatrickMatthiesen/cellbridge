using System.Buffers.Binary;
using System.IO.Compression;
using System.Net;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    private const string WordPath = "/shared/mini.docx";
    private const string WordFormat = "ocsb2";
    private const string WordDocumentPart = "word/document.xml";
    private const string WordWireDocumentPart = "pkg/" + WordDocumentPart;
    private const string WordDocumentStream = "stg/WordDocument";
    private const string WordTableStream = "stg/1Table";
    private const string WordDataStream = "stg/Data";
    private const string WordJoinControl = """{"SupportedFormats":["WPMv11:16.0.20527","ocsb2"]}""";
    private const string OriginalWordText = "Original Word text";
    private const string EditedWordText = "Pending Word edit & formatting";
    private static readonly XNamespace WordXml = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private static Task<Fixture> StartWordAsync(byte[]? document = null, TimeProvider? clock = null, Fixture? shared = null) =>
        Fixture.StartAsync(documentPath: WordPath,
            originalWorkbook: shared is null ? document ?? MinimalDocx.Create(OriginalWordText) : null,
            clock: clock, shared: shared);

    [Fact]
    public async Task Disabled_Word_OCS_rejects_live_tickets_and_preserves_native_editing()
    {
        await using var enabled = await StartWordAsync();
        using var owner = enabled.Client("writer");
        using var ocs = enabled.Client();
        var ticket = await enabled.GetTicketAsync(owner);
        var member = await JoinWordAsync(ocs, ticket, "existing-word-client");

        await using var disabled = await Fixture.StartAsync(enabled: false, shared: enabled);
        using var native = disabled.Client("writer");
        using var disabledOcs = disabled.Client();
        AssertDiscoveryOmitted(await disabled.DiscoverAsync(native));
        using (var join = JoinRequest(ticket, "new-word-client", Frame(WordJoinControl)))
        using (var response = await disabledOcs.SendAsync(join))
            Assert.Equal(HttpStatusCode.NotFound, response.StatusCode);
        using (var poll = SessionRequest(ticket, member, "GET_REVISION", WordPoll()))
        using (var response = await disabledOcs.SendAsync(poll))
            Assert.Equal(HttpStatusCode.NotFound, response.StatusCode);

        await using var writer = await OpenWordWriterAsync(native);
        var snapshot = writer.GetSnapshot();
        Assert.Equal(enabled.Workbook, snapshot.Package);
        var replacement = MinimalDocx.Create("Saved through MS-FSSHTTP");
        var commit = await writer.TryCommitAsync(snapshot.Revision, replacement);
        Assert.Equal(CellBridgeCommitStatus.Committed, commit.Status);
        Assert.Equal(replacement, await native.GetByteArrayAsync(WordPath));
    }

    [Fact]
    public async Task Word_discovery_serves_a_binary_baseline_and_peers_observe_a_pending_update_on_either_host()
    {
        var clock = new TicketClock();
        await using var first = await StartWordAsync(clock: clock);
        await using var second = await StartWordAsync(shared: first, clock: clock);
        await first.SetAccessAsync([
            KeyValuePair.Create("tests:editor", DocumentAccess.Read | DocumentAccess.Write),
            KeyValuePair.Create("tests:reader", DocumentAccess.Read),
        ]);
        using var owner = first.Client("writer");
        using var editor = second.Client("editor");
        using var readerClient = second.Client("reader");
        using var firstOcs = first.Client();
        using var secondOcs = second.Client();
        await using var nativeWriter = await OpenWordWriterAsync(owner);
        await using var nativePeer = await OpenWordWriterAsync(editor);
        var ticket = await first.GetTicketAsync(owner);
        Assert.Equal(Origin + WordPath, ticket.Source);
        var writer = await JoinWordAsync(firstOcs, ticket, nativeWriter.ClientId.ToString("B"));
        var peerTicket = await second.GetTicketAsync(editor);
        var peer = await JoinWordAsync(secondOcs, peerTicket, nativePeer.ClientId.ToString("B"));
        var readerTicket = await second.GetTicketAsync(readerClient);
        var reader = await JoinWordAsync(secondOcs, readerTicket, "word-reader", readOnly: true);
        Assert.Equal(writer.SessionId, peer.SessionId);
        Assert.Equal(writer.SessionId, reader.SessionId);
        Assert.NotEqual(writer.ParticipantId, reader.ParticipantId);

        var (snapshot, blobs) = await GetRevisionAsync(secondOcs, readerTicket, reader, WordPoll());
        var baseline = snapshot.GetProperty("NewRevisionId");
        Assert.Equal(WordFormat, snapshot.GetProperty("RevisionFormat").GetString());
        Assert.Equal(2, snapshot.GetProperty("RevisionContentFormat").GetInt32());
        var values = PresentationParts(snapshot);
        Assert.Equal(["pkg/[Content_Types].xml", "pkg/_rels/.rels", WordWireDocumentPart],
            values.Keys.Where(key => key.StartsWith("pkg/", StringComparison.Ordinal)).Order(StringComparer.Ordinal));
        var wireDocument = ReadPresentationBlob(values[WordWireDocumentPart], blobs);
        Assert.Equal(WordXml + "document", wireDocument.Root!.Name);
        Assert.Empty(wireDocument.Root.Nodes());
        AssertPresentationTarget(values, blobs, "pkg/_rels/.rels", "officeDocument", WordDocumentPart);
        XNamespace types = "http://schemas.openxmlformats.org/package/2006/content-types";
        var manifest = ReadPresentationBlob(values["pkg/[Content_Types].xml"], blobs);
        Assert.Equal("/" + WordDocumentPart, (string?)Assert.Single(manifest.Descendants(types + "Override")).Attribute("PartName"));
        using var sessionFormat = ReadWordBlob(values["SessionFormat"], blobs);
        using var format = JsonDocument.Parse(Encoding.Unicode.GetString(sessionFormat.ToArray()).TrimEnd('\0'));
        Assert.Equal(WordFormat, format.RootElement.GetProperty("OcsFormat").GetString());
        Assert.Equal(0, format.RootElement.GetProperty("OriginalFtyp").GetInt32());
        var original = ReadWordDocument(values, blobs);
        Assert.Equal(new OcsWordRun(OriginalWordText), Assert.Single(Assert.Single(original.Paragraphs).Runs));

        var parts = CreateWordStreams(EditWord(original), includeData: true);
        var update = WordUpdate(baseline, parts);
        using (var readOnlyEdit = SessionRequestWithBlobs(readerTicket, reader, "UPDATE", update, parts))
            await AssertRejectedAsync(secondOcs, readOnlyEdit, HttpStatusCode.Forbidden);
        await StageAsync(firstOcs, ticket, writer, parts);
        var accepted = await AcceptUpdateAsync(secondOcs, ticket, writer, update);
        Assert.Equal(WordFormat, accepted.GetProperty("RevisionFormat").GetString());
        var pending = AssertNextRevision(baseline, accepted);
        Assert.True(JsonElement.DeepEquals(baseline, SavedRevision(accepted)));

        var (overlay, payloads) = await GetRevisionAsync(secondOcs, readerTicket, reader, WordPoll(baseline));
        AssertWordOverlay(pending, overlay, payloads, parts);
        Assert.True(JsonElement.DeepEquals(baseline, overlay.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));
        var replay = await AcceptUpdateAsync(firstOcs, ticket, writer, update, replay: true);
        Assert.True(JsonElement.DeepEquals(pending, replay.GetProperty("NewRevisionId")));

        var stale = WordUpdate(baseline, parts, returnContent: true);
        using (var request = SessionRequest(peerTicket, peer, "UPDATE", stale))
        using (var response = await firstOcs.SendAsync(request))
        {
            var (conflict, conflictBlobs) = await ReadReplyAsync(response);
            Assert.False(conflict.GetProperty("ChangeAccepted").GetBoolean());
            Assert.False(conflict.GetProperty("UpdateSkippedDueToReplay").GetBoolean());
            var revision = JsonSerializer.SerializeToElement(new
            {
                NewRevisionId = conflict.GetProperty("NewRevisionId"),
                RevisionFormat = conflict.GetProperty("RevisionFormat"),
                RevisionContentFormat = conflict.GetProperty("NewRevisionContentFormat"),
                RevisionContent = Assert.Single(conflict.GetProperty("NewRevisionContent").EnumerateArray()),
            });
            AssertWordOverlay(pending, revision, conflictBlobs, parts);
        }

        Assert.Equal(first.Workbook, await owner.GetByteArrayAsync(WordPath));
        Assert.Equal(first.Workbook, await readerClient.GetByteArrayAsync(WordPath));
    }

    [Fact]
    public async Task Word_can_move_a_shared_clock_blob_even_when_the_old_key_is_deleted_first()
    {
        await using var first = await StartWordAsync();
        await using var second = await StartWordAsync(shared: first);
        using var owner = first.Client("writer");
        using var ocs = first.Client();
        using var other = second.Client();
        await using var native = await OpenWordWriterAsync(owner);
        var ticket = await first.GetTicketAsync(owner);
        var writer = await JoinWordAsync(ocs, ticket, native.ClientId.ToString("B"));
        var (snapshot, _) = await GetRevisionAsync(ocs, ticket, writer, WordPoll());
        var baseline = snapshot.GetProperty("NewRevisionId");
        var original = CreateWordRawPart("wocs/vclok/" + Guid.NewGuid(), [1, 0, 0, 0]);
        var moved = original with { Key = "wocs/vclok/" + Guid.NewGuid() };
        using var create = SessionRequestWithBlobs(ticket, writer, "UPDATE", WordUpdate(baseline, [original]), [original]);
        using var created = await ocs.SendAsync(create);
        var (accepted, _) = await ReadReplyAsync(created);
        var revision = AssertNextRevision(baseline, accepted);

        // The second host has to rebuild the lookup from the journal. Only the
        // original update included a frame for this clock value.
        var control = JsonNode.Parse(WordUpdate(revision, [original, moved]))!;
        control["UpdateDictionary"]!["Items"]![0]!.AsObject().Remove("Value");
        using var change = SessionRequest(ticket, writer, "UPDATE", control.ToJsonString());
        using var changed = await other.SendAsync(change);
        var (reply, _) = await ReadReplyAsync(changed);
        var next = AssertNextRevision(revision, reply);
        foreach (var host in new[] { other, ocs })
        {
            var (after, blobs) = await GetRevisionAsync(host, ticket, writer, WordPoll());
            var parts = PresentationParts(after);
            Assert.False(parts.ContainsKey(original.Key));
            Assert.True(JsonElement.DeepEquals(next, after.GetProperty("NewRevisionId")));
            using var stream = ReadWordBlob(parts[moved.Key], blobs);
            Assert.Equal(original.Payload, stream.ToArray());
        }
    }

    [Fact]
    public async Task Last_Word_writer_can_close_a_pending_room_only_with_its_checkpoint()
    {
        await using var fixture = await StartWordAsync();
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var native = await OpenWordWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinWordAsync(ocs, ticket, native.ClientId.ToString("B"));
        var (snapshot, blobs) = await GetRevisionAsync(ocs, ticket, writer, WordPoll());
        var baseline = snapshot.GetProperty("NewRevisionId");
        var parts = CreateWordStreams(EditWord(ReadWordDocument(PresentationParts(snapshot), blobs)));
        await StageAsync(ocs, ticket, writer, parts);
        var accepted = await AcceptUpdateAsync(ocs, ticket, writer, WordUpdate(baseline, parts));
        var pending = AssertNextRevision(baseline, accepted);

        var repository = fixture.Services.GetRequiredService<ICollaborationRepository>();
        Assert.True(Guid.TryParse(native.ResourceId, out var resource));
        var before = await repository.ReadCollaborationAsync(resource, after: null);
        Assert.True(before.State!.Pending);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WordPath));
        using var leave = SessionRequest(ticket, writer, "LEAVE_SESSION", "{}");
        using var response = await ocs.SendAsync(leave);
        var (saved, _) = await ReadReplyAsync(response);
        Assert.True(JsonElement.DeepEquals(pending, SavedRevision(saved)));
        Assert.Null((await repository.ReadCollaborationAsync(resource, after: null)).State);
        AssertSavedWordPackage(fixture.Workbook, await owner.GetByteArrayAsync(WordPath));
    }

    [Theory]
    [InlineData("force", false)]
    [InlineData("idle", false)]
    [InlineData("leave", false)]
    [InlineData("force", true)]
    public async Task Pending_Word_edit_survives_host_restart_and_checkpoints_through_the_native_writer(
        string checkpoint, bool explicitWireDocument)
    {
        var clock = new TicketClock();
        Fixture first;
        Guid resource;
        Session departed;
        JsonElement baseline;
        JsonElement pending;
        UpdatePart[] parts;
        CollaborationState pendingState;
        await using (first = await StartWordAsync(document: CreateWordPackageWithDirectFont(), clock: clock))
        {
            await first.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
            using var owner = first.Client("writer");
            using var ocs = first.Client();
            await using var nativeWriter = await OpenWordWriterAsync(owner);
            Assert.True(Guid.TryParse(nativeWriter.ResourceId, out resource));
            var ticket = await first.GetTicketAsync(owner);
            departed = await JoinWordAsync(ocs, ticket, nativeWriter.ClientId.ToString("B"));
            var (snapshot, blobs) = await GetRevisionAsync(ocs, ticket, departed, WordPoll());
            baseline = snapshot.GetProperty("NewRevisionId");
            var values = PresentationParts(snapshot);
            parts = CreateWordStreams(EditWord(ReadWordDocument(values, blobs)));
            // The edit removes the direct font from the text but retains the existing font table.
            const int fontTableLengthOffset = 154 + 15 * 8 + sizeof(int);
            var body = parts[0].Payload;
            BinaryPrimitives.WriteInt32LittleEndian(body.AsSpan(fontTableLengthOffset),
                values["Sttbfffn"].GetProperty("BlobSize").GetInt32());
            parts[0] = CreateWordRawPart(WordDocumentStream, body);
            if (explicitWireDocument)
                parts = [.. parts, CreatePart(WordWireDocumentPart, $"<w:document xmlns:w='{WordXml}'/>")];
            using var update = SessionRequestWithBlobs(ticket, departed, "UPDATE", WordUpdate(baseline, parts), parts);
            using var response = await ocs.SendAsync(update);
            var (accepted, returnedBlobs) = await ReadReplyAsync(response);
            Assert.True(accepted.GetProperty("ChangeAccepted").GetBoolean());
            Assert.Empty(returnedBlobs);
            pending = AssertNextRevision(baseline, accepted);
            Assert.True(JsonElement.DeepEquals(baseline, SavedRevision(accepted)));
            var journal = await first.Services.GetRequiredService<ICollaborationRepository>()
                .ReadCollaborationAsync(resource, after: null);
            Assert.NotNull(journal.State);
            pendingState = journal.State;
            Assert.True(pendingState.Pending);
            AssertJournaledWordStreams(journal, parts);
            Assert.Equal(first.Workbook, await owner.GetByteArrayAsync(WordPath));
        }

        await using var restarted = await StartWordAsync(shared: first, clock: clock);
        await using var peer = await StartWordAsync(shared: restarted, clock: clock);
        var repository = restarted.Services.GetRequiredService<ICollaborationRepository>();
        var recoveredJournal = await repository.ReadCollaborationAsync(resource, after: null);
        Assert.Equal(pendingState, recoveredJournal.State);
        AssertJournaledWordStreams(recoveredJournal, parts);
        using var externalClient = restarted.Client("editor");
        using var ownerAfterRestart = restarted.Client("writer");
        using var resumedOcs = restarted.Client();
        using var peerOcs = peer.Client();
        await using (var external = await OpenWordWriterAsync(externalClient))
        {
            var unchanged = external.GetSnapshot();
            var blocked = await external.TryCommitAsync(unchanged.Revision, MinimalDocx.Create("Unrelated replacement"));
            Assert.Equal(CellBridgeCommitStatus.Conflict, blocked.Status);
            Assert.False(blocked.HasPendingCommit);
            Assert.Equal(unchanged.Revision, blocked.Revision);
        }
        Assert.Equal(first.Workbook, await ownerAfterRestart.GetByteArrayAsync(WordPath));

        var resumedTicket = await restarted.GetTicketAsync(ownerAfterRestart);
        var withoutLock = await JoinWordAsync(resumedOcs, resumedTicket, Guid.NewGuid().ToString("B"));
        Assert.Equal(departed.SessionId, withoutLock.SessionId);
        var (overlay, overlayBlobs) = await GetRevisionAsync(resumedOcs, resumedTicket, withoutLock, WordPoll(baseline));
        AssertWordOverlay(pending, overlay, overlayBlobs, parts);
        Assert.Equal(first.Workbook, await ownerAfterRestart.GetByteArrayAsync(WordPath));
        var (beforeSave, beforeBlobs) = await GetRevisionAsync(resumedOcs, resumedTicket, withoutLock, WordPoll());
        AssertFullRevision(pending, beforeSave, beforeBlobs,
            await GetRevisionAsync(peerOcs, resumedTicket, withoutLock, WordPoll()));

        await using (var nativeWriter = await OpenWordWriterAsync(ownerAfterRestart))
        {
            var resumed = await JoinWordAsync(resumedOcs, resumedTicket, nativeWriter.ClientId.ToString("B"));
            Assert.Equal(departed.SessionId, resumed.SessionId);
            Assert.NotEqual(departed.ParticipantId, resumed.ParticipantId);
            if (checkpoint == "idle")
            {
                clock.Now += TimeSpan.FromSeconds(3);
                // This member may edit but cannot publish. Even after the idle
                // deadline its poll must finish while a local writer is busy.
                using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
                using var busy = await restarted.Services.GetRequiredService<OcsRoomRegistry>().EnterAsync(resource, timeout.Token);
                var (polled, polledBlobs) = await GetRevisionAsync(resumedOcs, resumedTicket, withoutLock, WordPoll(pending))
                    .WaitAsync(timeout.Token);
                AssertWordOverlay(pending, polled, polledBlobs, []);
                Assert.True(JsonElement.DeepEquals(baseline, polled.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));
            }
            using (var noLock = RevisionRequest(resumedTicket, withoutLock, WordPoll(pending, synchronize: true)))
                await AssertRejectedAsync(resumedOcs, noLock, HttpStatusCode.Conflict);
            Assert.Equal(first.Workbook, await ownerAfterRestart.GetByteArrayAsync(WordPath));

            JsonElement hostState;
            if (checkpoint == "leave")
            {
                var beforeLeave = await repository.ReadCollaborationAsync(resource, after: null);
                using var leave = SessionRequest(resumedTicket, resumed, "LEAVE_SESSION", "{}");
                using var response = await resumedOcs.SendAsync(leave);
                var (saved, savedBlobs) = await ReadReplyAsync(response);
                Assert.Empty(savedBlobs);
                hostState = Assert.Single(saved.GetProperty("LastKnownHostState").EnumerateArray());
                var departure = await repository.ReadCollaborationAsync(resource, beforeLeave.State!.Cursor);
                Assert.Equal(beforeLeave.State.Cursor.Version + 1, departure.State!.Cursor.Version);
                Assert.False(departure.State.Pending);
                Assert.Contains("m:" + resumed.ParticipantId, departure.Removed);
            }
            else
            {
                var (saved, savedBlobs) = await GetRevisionAsync(resumedOcs, resumedTicket, resumed,
                    WordPoll(pending, synchronize: checkpoint == "force"));
                AssertWordOverlay(pending, saved, savedBlobs, []);
                hostState = saved.GetProperty("LastKnownHostState");
            }
            Assert.True(JsonElement.DeepEquals(pending, hostState.GetProperty("OCSRevisionId")));
            var savedJournal = await repository.ReadCollaborationAsync(resource, pendingState.Cursor);
            Assert.NotNull(savedJournal.State);
            Assert.False(savedJournal.State.Pending);
            Assert.Equal(pendingState.ContentVersion + 1, savedJournal.State.ContentVersion);
            Assert.Equal(pendingState.Cursor.Epoch, savedJournal.State.Cursor.Epoch);
            Assert.True(savedJournal.State.Cursor.Version > pendingState.Cursor.Version);
            foreach (var host in new[] { resumedOcs, peerOcs })
                AssertFullRevision(pending, beforeSave, beforeBlobs,
                    await GetRevisionAsync(host, resumedTicket, withoutLock, WordPoll()));
        }

        var downloaded = await ownerAfterRestart.GetByteArrayAsync(WordPath);
        AssertSavedWordPackage(first.Workbook, downloaded);
        await using var externalAfterCheckpoint = await OpenWordWriterAsync(externalClient);
        var checkpointed = externalAfterCheckpoint.GetSnapshot();
        Assert.Equal(downloaded, checkpointed.Package);
        var replacement = MinimalDocx.Create("Replacement after checkpoint");
        var committed = await externalAfterCheckpoint.TryCommitAsync(checkpointed.Revision, replacement);
        Assert.Equal(CellBridgeCommitStatus.Committed, committed.Status);
        Assert.Equal(replacement, await ownerAfterRestart.GetByteArrayAsync(WordPath));
    }

    [Fact]
    public async Task Word_rejects_an_invalid_projection_before_acknowledgement_and_flushes_the_prior_edit()
    {
        var package = RewriteWordDocument(document =>
            Assert.Single(document.Descendants(WordXml + "body")).AddFirst(new XElement(WordXml + "p",
                Enumerable.Range(1, OcsWordDocument.MaxRuns - 1).Select(_ => new XElement(WordXml + "r")))));
        await using var fixture = await StartWordAsync(document: package, clock: new TicketClock());
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var native = await OpenWordWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinWordAsync(ocs, ticket, native.ClientId.ToString("B"));
        var (snapshot, blobs) = await GetRevisionAsync(ocs, ticket, writer, WordPoll());
        var baseline = snapshot.GetProperty("NewRevisionId");
        var model = ReadWordDocument(PresentationParts(snapshot), blobs);
        model.Paragraphs[1] = model.Paragraphs[1] with { Runs = [new(EditedWordText)] };
        var parts = CreateWordStreams(model);
        await StageAsync(ocs, ticket, writer, parts);
        var pending = AssertNextRevision(baseline, await AcceptUpdateAsync(ocs, ticket, writer, WordUpdate(baseline, parts)));

        // The extra run fits in the binary model. It exceeds the XML run limit
        // when combined with the empty runs preserved in the first paragraph.
        var invalid = CreateWordStreams(model with { Paragraphs = [.. model.Paragraphs, new([new("Rejected text")])] });
        using (var request = SessionRequestWithBlobs(ticket, writer, "UPDATE", WordUpdate(pending, invalid), invalid))
            await AssertRejectedAsync(ocs, request, HttpStatusCode.BadRequest);

        Assert.Equal(package, await owner.GetByteArrayAsync(WordPath));
        var (saved, _) = await GetRevisionAsync(ocs, ticket, writer, WordPoll(pending, synchronize: true));
        Assert.True(JsonElement.DeepEquals(pending, saved.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));
        var downloaded = await owner.GetByteArrayAsync(WordPath);
        using var archive = new ZipArchive(new MemoryStream(downloaded));
        using var input = archive.GetEntry(WordDocumentPart)!.Open();
        var published = XDocument.Load(input);
        Assert.Equal(EditedWordText, Assert.Single(published.Descendants(WordXml + "t")).Value);
        Assert.Equal(OcsWordDocument.MaxRuns, published.Descendants(WordXml + "r").Count());
    }

    [Fact]
    public async Task Undoing_an_edit_before_the_checkpoint_releases_the_fence_without_publishing_a_copy()
    {
        await using var fixture = await StartWordAsync(clock: new TicketClock());
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var nativeWriter = await OpenWordWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinWordAsync(ocs, ticket, nativeWriter.ClientId.ToString("B"));
        var repository = fixture.Services.GetRequiredService<ICollaborationRepository>();
        Assert.True(Guid.TryParse(nativeWriter.ResourceId, out var resource));
        var (snapshot, blobs) = await GetRevisionAsync(ocs, ticket, writer, WordPoll());
        var baseline = snapshot.GetProperty("NewRevisionId");
        var values = PresentationParts(snapshot);
        var original = ReadWordDocument(values, blobs);
        var edit = CreateWordStreams(EditWord(original));
        await StageAsync(ocs, ticket, writer, edit);
        var applied = await AcceptUpdateAsync(ocs, ticket, writer, WordUpdate(baseline, edit));
        var pending = AssertNextRevision(baseline, applied);
        var before = (await repository.ReadCollaborationAsync(resource, null)).State!;
        Assert.True(before.Pending);

        var undo = CreateWordStreams(original);
        await StageAsync(ocs, ticket, writer, undo);
        var undone = await AcceptUpdateAsync(ocs, ticket, writer, WordUpdate(pending, undo));
        var current = AssertNextRevision(pending, undone);
        Assert.True(JsonElement.DeepEquals(current, SavedRevision(undone)));
        var after = (await repository.ReadCollaborationAsync(resource, before.Cursor)).State!;
        Assert.False(after.Pending);
        Assert.Equal(before.ContentVersion, after.ContentVersion);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WordPath));
    }

    [Theory]
    [InlineData(false, false, WordDataStream)]
    [InlineData(true, false, WordDataStream)]
    [InlineData(true, true, WordDataStream)]
    [InlineData(true, false, "pkg/word/commentsExtensible.xml")]
    [InlineData(true, false, WordDataStream, true)]
    public async Task Word_recovers_from_rich_content_without_acknowledging_or_losing_edits(
        bool priorEdit, bool alreadyPublished, string key, bool supportedRetry = false)
    {
        var clock = new TicketClock();
        await using var first = await StartWordAsync(clock: clock);
        await using var second = await StartWordAsync(shared: first, clock: clock);
        using var owner = first.Client("writer");
        using var local = first.Client();
        using var remote = second.Client();
        await using var nativeWriter = await OpenWordWriterAsync(owner);
        var ticket = await first.GetTicketAsync(owner);
        var writer = await JoinWordAsync(local, ticket, nativeWriter.ClientId.ToString("B"));
        var reader = await JoinWordAsync(remote, ticket, "observer", readOnly: true);
        var (snapshot, blobs) = await GetRevisionAsync(local, ticket, writer, WordPoll());
        var baseline = snapshot.GetProperty("NewRevisionId");
        var original = ReadWordDocument(PresentationParts(snapshot), blobs);
        var current = baseline;
        if (priorEdit)
        {
            var edit = CreateWordStreams(EditWord(original));
            await StageAsync(local, ticket, writer, edit);
            current = AssertNextRevision(baseline, await AcceptUpdateAsync(local, ticket, writer, WordUpdate(baseline, edit)));
        }
        Assert.Equal(first.Workbook, await owner.GetByteArrayAsync(WordPath));
        if (alreadyPublished)
            await GetRevisionAsync(remote, ticket, writer, WordPoll(current, synchronize: true));
        var data = key == WordDataStream ? CreateWordRawPart(key, [1, 2, 3]) : CreatePart(key, "<commentsExtensible/>");
        var candidate = original with { Paragraphs = [new([new("Save this through CellStorage")])] };
        UpdatePart[] changes = [.. CreateWordStreams(candidate), data];
        if (priorEdit)
        {
            // Repeat the same request on the other host as if the first reply went missing.
            var control = WordUpdate(current, changes, returnContent: true);
            foreach (var host in new[] { remote, local })
            {
                using var attempt = SessionRequestWithBlobs(ticket, writer, "UPDATE", control, changes);
                using var response = await host.SendAsync(attempt);
                var (declined, frames) = await ReadReplyAsync(response);
                Assert.False(declined.GetProperty("ChangeAccepted").GetBoolean());
                Assert.True(JsonElement.DeepEquals(current, declined.GetProperty("NewRevisionId")));
                Assert.True(JsonElement.DeepEquals(current, SavedRevision(declined)));
                Assert.Empty(Assert.Single(declined.GetProperty("NewRevisionContent").EnumerateArray())
                    .GetProperty("Items").EnumerateArray());
                Assert.Empty(frames);
            }
        }
        await using var restarted = await StartWordAsync(shared: first, clock: clock);
        using var fresh = restarted.Client();
        if (supportedRetry)
        {
            // Word resends the text without the unsupported part. No idle poll or leave is needed.
            var replacement = CreateWordStreams(candidate);
            await StageAsync(fresh, ticket, writer, replacement);
            var accepted = await AcceptUpdateAsync(fresh, ticket, writer, WordUpdate(current, replacement));
            var recovered = AssertNextRevision(current, accepted);
            Assert.True(JsonElement.DeepEquals(recovered, SavedRevision(accepted)));
            using var archive = new ZipArchive(new MemoryStream(await owner.GetByteArrayAsync(WordPath)));
            using var input = archive.GetEntry(WordDocumentPart)!.Open();
            Assert.Equal("Save this through CellStorage", Assert.Single(XDocument.Load(input).Descendants(WordXml + "t")).Value);
            return;
        }
        using (var request = SessionRequestWithBlobs(ticket, writer, "UPDATE", WordUpdate(current, changes), changes))
            await AssertRejectedAsync(fresh, request, HttpStatusCode.Gone);

        using (var request = SessionRequest(ticket, writer, "GET_REVISION", WordPoll()))
            await AssertRejectedAsync(local, request, HttpStatusCode.Conflict);
        var (poll, contents) = await GetRevisionAsync(local, ticket, reader, WordPoll(current));
        AssertWordOverlay(current, poll, contents, []);
        Assert.True(JsonElement.DeepEquals(current, poll.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));
        var download = await owner.GetByteArrayAsync(WordPath);
        if (priorEdit) AssertSavedWordPackage(first.Workbook, download);
        else Assert.Equal(first.Workbook, download);
    }

    [Fact]
    public void Word_accepts_only_the_skeletal_package_from_the_client()
    {
        const string main = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string links = "http://schemas.openxmlformats.org/package/2006/relationships";
        const string office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
        const string rels = $"<Relationships xmlns='{links}'><Relationship Id='rId1' Type='{office}' " +
            "Target='word/document.xml'/></Relationships>";
        const string key = "pkg/word/document.xml";
        Validate(key, $"<w:document xmlns:w='{main}'/>");
        Validate("pkg/_rels/.rels", rels);
        Assert.Throws<OcsUnsupportedException>(() => Validate(key, "<document xmlns='urn:unknown'/>"));
        Assert.Throws<OcsUnsupportedException>(() => Validate(key, $"<document xmlns='{main}'><body/></document>"));
        Assert.Throws<OcsUnsupportedException>(() => Validate("pkg/_rels/.rels",
            rels.Replace("Id='rId1'", "Id='rId1' TargetMode='External'")));
        Assert.Throws<OcsUnsupportedException>(() => Validate("pkg/_rels/.rels",
            rels.Replace("Id='rId1'", "Id='rId1' xml:base='https://invalid.example/'")));

        static void Validate(string key, string xml)
        {
            using var buffer = new OcsPartBuffer(new OcsBlobBudget());
            buffer.Write(Encoding.UTF8.GetBytes(xml));
            var part = buffer.Finish();
            using var lease = part.Blob;
            OcsWord.ValidatePart(key, part, null, default);
        }
    }

    [Fact]
    public async Task Invalid_Word_dictionary_entries_leave_the_host_and_room_revision_unchanged()
    {
        await using var fixture = await StartWordAsync(clock: new TicketClock());
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var nativeWriter = await OpenWordWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinWordAsync(ocs, ticket, nativeWriter.ClientId.ToString("B"));
        var (snapshot, blobs) = await GetRevisionAsync(ocs, ticket, writer, WordPoll());
        var baseline = snapshot.GetProperty("NewRevisionId");
        var repository = fixture.Services.GetRequiredService<ICollaborationRepository>();
        Assert.True(Guid.TryParse(nativeWriter.ResourceId, out var resource));
        var before = await repository.ReadCollaborationAsync(resource, after: null);
        Assert.NotNull(before.State);

        var values = PresentationParts(snapshot);
        using var properties = ReadWordBlob(values["Dop"], blobs);
        var changed = properties.ToArray();
        changed[674] ^= 0x40;
        var wrongDocument = CreateWordRawPart("Dop", changed);
        using (var request = SessionRequestWithBlobs(ticket, writer, "UPDATE",
            WordUpdate(baseline, [wrongDocument]), [wrongDocument]))
            await AssertRejectedAsync(ocs, request, HttpStatusCode.BadRequest);

        var truncated = CreateWordRawPart(WordDocumentStream, [0xec, 0xa5]);
        var unknown = truncated with { Key = "stg/UnknownStream" };
        using (var request = SessionRequestWithBlobs(ticket, writer, "UPDATE", WordUpdate(baseline, [unknown]), [unknown]))
            await AssertRejectedAsync(ocs, request, HttpStatusCode.NotImplemented);
        using (var request = SessionRequestWithBlobs(ticket, writer, "UPDATE", WordUpdate(baseline, [truncated]), [truncated]))
            await AssertRejectedAsync(ocs, request, HttpStatusCode.BadRequest);

        var orphanData = CreateWordRawPart(WordDataStream, [1, 2, 3]);
        using (var request = SessionRequestWithBlobs(ticket, writer, "UPDATE", WordUpdate(baseline, [orphanData]), [orphanData]))
            await AssertRejectedAsync(ocs, request, HttpStatusCode.BadRequest);

        var attributes = CreatePart(WordDocumentStream, "<raw />");
        var control = JsonNode.Parse(WordUpdate(baseline, [attributes]))!;
        control["UpdateDictionary"]!["Items"]![0]!["Value"]![0]!["Attributes"] = attributes.Attributes;
        using (var request = SessionRequestWithBlobs(ticket, writer, "UPDATE", control.ToJsonString(), [attributes]))
            await AssertRejectedAsync(ocs, request, HttpStatusCode.BadRequest);

        // The physical settings part belongs to the DOCX. The empty document
        // belongs to the wire package. Neither can be deleted by an OCS edit.
        Assert.False(ReadZipMember(fixture.Workbook, "word/settings.xml").Payload.IsEmpty);
        var edit = CreateWordStreams(EditWord(ReadWordDocument(values, blobs)));
        foreach (var key in new[] { "pkg/word/settings.xml", WordWireDocumentPart })
        foreach (var parts in new[] { Array.Empty<UpdatePart>(), edit })
        {
            var deletion = JsonNode.Parse(WordUpdate(baseline, parts))!;
            deletion["UpdateDictionary"]!["Items"]!.AsArray().Add(new JsonObject { ["Key"] = key });
            using var request = SessionRequestWithBlobs(ticket, writer, "UPDATE", deletion.ToJsonString(), parts);
            await AssertRejectedAsync(ocs, request, HttpStatusCode.NotImplemented);
        }

        var after = await repository.ReadCollaborationAsync(resource, before.State.Cursor);
        Assert.Equal(before.State, after.State);
        Assert.Empty(after.Records);
        Assert.Empty(after.Removed);
        var (unchanged, payloads) = await GetRevisionAsync(ocs, ticket, writer, WordPoll(baseline));
        AssertWordOverlay(baseline, unchanged, payloads, []);
        AssertFullRevision(baseline, snapshot, blobs, await GetRevisionAsync(ocs, ticket, writer, WordPoll()));
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WordPath));
    }

    [Theory]
    [InlineData("<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>")]
    [InlineData("<w:p><w:ins w:id=\"1\" w:author=\"Editor\"><w:r><w:t>Tracked insert</w:t></w:r></w:ins></w:p>")]
    public async Task Word_discovery_falls_back_to_native_file_access_for_unsupported_document_markup(string markup)
    {
        using var stream = new MemoryStream();
        stream.Write(MinimalDocx.Create(OriginalWordText));
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = zip.GetEntry(WordDocumentPart)!;
            XDocument document;
            using (var input = entry.Open()) document = XDocument.Load(input);
            var body = document.Root!.Element(WordXml + "body")!;
            var fragment = XElement.Parse($"""<root xmlns:w="{WordXml}">{markup}</root>""");
            body.Element(WordXml + "sectPr")!.AddBeforeSelf(fragment.Elements());
            using var output = entry.Open();
            output.SetLength(0);
            document.Save(output);
        }
        var original = stream.ToArray();
        await using var fixture = await StartWordAsync();
        using var owner = fixture.Client("writer");
        var oldTicket = await fixture.GetTicketAsync(owner);
        await fixture.PublishAsync(original);
        using var ocs = fixture.Client();
        using (var request = JoinRequest(oldTicket, "returning-client", Frame(WordJoinControl)))
            await AssertRejectedAsync(ocs, request, HttpStatusCode.NotImplemented);
        AssertDiscoveryOmitted(await fixture.DiscoverAsync(owner));
        await using var nativeWriter = await OpenWordWriterAsync(owner);
        Assert.Equal(original, nativeWriter.GetSnapshot().Package);
    }

    private static Task<CellBridgeDocumentSession> OpenWordWriterAsync(HttpClient client) =>
        CellBridgeDocumentSession.OpenAsync(new HttpCellBridgeTransport(client, new Uri(Origin)),
            new Uri(Origin + WordPath), new CellBridgeDocumentSessionOptions
            {
                Mode = CellBridgeDocumentSessionMode.EagerWriter,
                EnableRealTime = false,
                AutomaticallyRenewParticipation = false,
            });

    private static async Task<Session> JoinWordAsync(HttpClient client, Ticket ticket, string clientId, bool readOnly = false)
    {
        var offer = readOnly
            ? """{"SupportedFormats":[],"SupportedReadOnlyFormats":["ocsb2"],"ReadOnlyScenarioType":[1]}"""
            : WordJoinControl;
        using var request = JoinRequest(ticket, clientId, Frame(offer));
        using var response = await client.SendAsync(request);
        var (control, blobs) = await ReadReplyAsync(response);
        Assert.Equal(WordFormat, control.GetProperty("SessionFormat").GetString());
        Assert.Empty(blobs);
        return new(clientId, ReadResponseHeader(response, SessionHeader), ReadResponseHeader(response, ParticipantHeader),
            ReadResponseHeader(response, SessionTokenHeader));
    }

    private static string WordPoll(JsonElement? revision = null, bool synchronize = false)
    {
        var control = JsonSerializer.SerializeToNode(new
        {
            BaseRevisionId = revision is { } value ? new[] { value } : [],
            BaseFormat = WordFormat,
            RequestedFormat = WordFormat,
        })!.AsObject();
        if (synchronize)
            control["ForceSynchronizeIfConditions"] = JsonSerializer.SerializeToNode(new[]
            {
                new { OcsRevisionNotOnHost = new[] { revision!.Value } },
            });
        return control.ToJsonString();
    }

    private static string WordUpdate(JsonElement revision, UpdatePart[] parts, bool returnContent = false) => JsonSerializer.Serialize(new
    {
        RequestId = Guid.NewGuid().ToString("D"),
        RequestedFormat = WordFormat,
        BaseFormat = WordFormat,
        UpdateFormat = WordFormat,
        BaseRevisionId = new[] { revision },
        GetNewRevisionContent = returnContent,
        UpdateDictionaryFormat = 1,
        UpdateDictionary = new
        {
            Items = parts.Select(part => new
            {
                part.Key,
                Value = new[]
                {
                    part.Key.StartsWith("pkg/", StringComparison.Ordinal)
                        ? (object)new { part.BlobReference, BlobSize = part.Payload.Length, part.Attributes }
                        : part.Key == WordDataStream && part.Payload.Length == 0
                            ? (object)new { part.BlobReference }
                            : new { part.BlobReference, BlobSize = part.Payload.Length },
                },
            }),
        },
    });

    private static OcsWordDocument ReadWordDocument(Dictionary<string, JsonElement> values, List<Blob> blobs)
    {
        using var body = ReadWordBlob(values[WordDocumentStream], blobs);
        using var table = ReadWordBlob(values[WordTableStream], blobs);
        return OcsWordBinaryReader.Read(body, table, CancellationToken.None,
            key => values.TryGetValue(key, out var value) ? ReadWordBlob(value, blobs) : null);
    }

    private static OcsWordDocument EditWord(OcsWordDocument original) => original with
    {
        Paragraphs = [new([new(EditedWordText, new(Bold: true, Italic: true, HalfPoints: 28, ColorRgb: 0x3271B2))],
            Alignment: OcsWordAlignment.Center)],
    };

    private static UpdatePart[] CreateWordStreams(OcsWordDocument edited, bool includeData = false)
    {
        using var body = new MemoryStream();
        using var table = new MemoryStream();
        using var paragraphs = new MemoryStream();
        var output = OcsWordOutput.Discard with { Body = body, Table = table, Paragraphs = paragraphs };
        OcsWordBinaryWriter.Write(edited, output, CancellationToken.None);
        UpdatePart[] parts =
        [
            CreateWordRawPart(WordDocumentStream, body.ToArray()),
            CreateWordRawPart(WordTableStream, table.ToArray()),
            CreateWordRawPart("Parids", paragraphs.ToArray()),
        ];
        return includeData ? [.. parts, CreateWordRawPart(WordDataStream, [])] : parts;
    }

    private static UpdatePart CreateWordRawPart(string key, byte[] payload) => new(key, BlobChecksum(payload), "", payload);

    private static byte[] CreateWordPackageWithDirectFont() => RewriteWordDocument(document =>
        Assert.Single(document.Descendants(WordXml + "r")).AddFirst(new XElement(WordXml + "rPr",
            new XElement(WordXml + "rFonts", new XAttribute(WordXml + "ascii", "Courier New")))));

    private static byte[] RewriteWordDocument(Action<XDocument> edit)
    {
        using var stream = new MemoryStream();
        stream.Write(MinimalDocx.Create(OriginalWordText));
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        using (var entry = zip.GetEntry(WordDocumentPart)!.Open())
        {
            var document = XDocument.Load(entry);
            edit(document);
            entry.SetLength(0);
            document.Save(entry);
        }
        return stream.ToArray();
    }

    private static MemoryStream ReadWordBlob(JsonElement value, List<Blob> blobs)
    {
        Assert.False(value.TryGetProperty("Attributes", out _));
        var reference = value.GetProperty("BlobReference").GetString();
        var blob = Assert.Single(blobs, blob => blob.Reference == reference);
        var payload = blob.Payload.ToArray();
        Assert.Equal(payload.Length, value.GetProperty("BlobSize").GetInt32());
        Assert.Equal(reference, BlobChecksum(payload));
        return new MemoryStream(payload);
    }

    private static void AssertWordOverlay(JsonElement revision, JsonElement control, List<Blob> blobs, UpdatePart[] parts)
    {
        Assert.Equal(WordFormat, control.GetProperty("RevisionFormat").GetString());
        Assert.Equal(1, control.GetProperty("RevisionContentFormat").GetInt32());
        Assert.True(JsonElement.DeepEquals(revision, control.GetProperty("NewRevisionId")));
        var values = PresentationParts(control);
        Assert.Equal(parts.Length, values.Count);
        foreach (var part in parts)
        {
            var value = values[part.Key];
            Assert.Equal(part.BlobReference, value.GetProperty("BlobReference").GetString());
            Assert.Equal(part.Payload.Length, value.GetProperty("BlobSize").GetInt32());
            Assert.Equal(part.Payload, Assert.Single(blobs, blob => blob.Reference == part.BlobReference).Payload.ToArray());
            if (part.Key.StartsWith("pkg/", StringComparison.Ordinal))
                Assert.Equal(part.Attributes, value.GetProperty("Attributes").GetString());
            else
                Assert.False(value.TryGetProperty("Attributes", out _));
        }
        Assert.Equal(parts.Length, blobs.Count);
    }

    private static void AssertFullRevision(JsonElement revision, JsonElement expected, List<Blob> expectedBlobs,
        (JsonElement Control, List<Blob> Blobs) response)
    {
        var (control, blobs) = response;
        Assert.Equal(expected.GetProperty("RevisionFormat").GetString(), control.GetProperty("RevisionFormat").GetString());
        Assert.Equal(2, control.GetProperty("RevisionContentFormat").GetInt32());
        Assert.True(JsonElement.DeepEquals(revision, control.GetProperty("NewRevisionId")));
        var expectedValues = PresentationParts(expected);
        var values = PresentationParts(control);
        Assert.Equal(expectedValues.Keys.Order(), values.Keys.Order());
        Assert.Equal(expectedBlobs.Count, blobs.Count);
        foreach (var (key, previous) in expectedValues)
        {
            var value = values[key];
            Assert.True(JsonElement.DeepEquals(previous, value), $"Wire value changed for {key}.");
            var reference = value.GetProperty("BlobReference").GetString();
            var blob = Assert.Single(blobs, item => item.Reference == reference);
            var payload = blob.Payload.ToArray();
            Assert.Equal(value.GetProperty("BlobSize").GetInt32(), payload.Length);
            Assert.Equal(reference, BlobChecksum(payload));
            Assert.Equal(Assert.Single(expectedBlobs, item => item.Reference == reference).Payload.ToArray(), payload);
        }
    }

    private static void AssertJournaledWordStreams(CollaborationRead journal, UpdatePart[] parts)
    {
        Assert.True(journal.IsSnapshot);
        foreach (var part in parts)
            Assert.Contains(journal.Records, record =>
                record.Pages.SelectMany(page => page.ToArray()).SequenceEqual(part.Payload));
    }

    private static void AssertSavedWordPackage(byte[] original, byte[] downloaded)
    {
        using var before = new ZipArchive(new MemoryStream(original));
        using var after = new ZipArchive(new MemoryStream(downloaded));
        Assert.Equal(before.Entries.Select(entry => entry.FullName).Order(), after.Entries.Select(entry => entry.FullName).Order());
        foreach (var entry in before.Entries.Where(entry => entry.FullName != WordDocumentPart))
        {
            var previous = ReadZipMember(original, entry.FullName);
            var saved = ReadZipMember(downloaded, entry.FullName);
            Assert.Equal(previous.Method, saved.Method);
            Assert.Equal(previous.Crc32, saved.Crc32);
            Assert.Equal(previous.Payload.ToArray(), saved.Payload.ToArray());
        }

        using var input = after.GetEntry(WordDocumentPart)!.Open();
        var document = XDocument.Load(input);
        Assert.Equal(EditedWordText, Assert.Single(document.Descendants(WordXml + "t")).Value);
        Assert.Equal("center", (string?)Assert.Single(document.Descendants(WordXml + "jc")).Attribute(WordXml + "val"));
        var style = Assert.Single(document.Descendants(WordXml + "rPr"));
        Assert.NotNull(style.Element(WordXml + "b"));
        Assert.NotNull(style.Element(WordXml + "i"));
        Assert.Equal("28", (string?)style.Element(WordXml + "sz")?.Attribute(WordXml + "val"));
        Assert.Equal("3271B2", (string?)style.Element(WordXml + "color")?.Attribute(WordXml + "val"));
    }
}
