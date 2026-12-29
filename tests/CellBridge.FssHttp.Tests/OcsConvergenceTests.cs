using System.Net;
using System.Text.Json;
using System.Text.Json.Nodes;
using CellBridge.Client.Excel;
using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    private const string SecondEditId = "{33333333-3333-3333-3333-333333333333}";

    [Fact]
    public async Task Stale_writer_receives_the_winning_edit_then_rebases_and_both_clients_see_the_checkpoint()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        await fixture.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var first = await OpenExcelWriterAsync(owner);
        await using var second = await OpenExcelWriterAsync(editor);
        var ticket = await fixture.GetTicketAsync(owner);
        var otherTicket = await fixture.GetTicketAsync(editor);
        var writer = await JoinAsync(ocs, ticket, first.ClientId.ToString("B"));
        var peer = await JoinAsync(ocs, otherTicket, second.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var start = baseline.GetProperty("NewRevisionId");
        var firstParts = CreateRevisionParts();
        await StageAsync(ocs, ticket, writer, firstParts);
        var firstEdit = UpdateControl(start, writer.ClientId, Guid.NewGuid(), 1, "first", firstParts);
        var winner = AssertNextRevision(start, await AcceptUpdateAsync(ocs, ticket, writer, firstEdit));

        var prefix = Guid.NewGuid();
        var otherParts = CreateRevisionParts(operation: """<c r="C3"><c t="b"><v>1</v></c></c>""");
        var noContent = UpdateControl(start, peer.ClientId, prefix, 1, "second", otherParts);
        using (var request = SessionRequest(otherTicket, peer, "UPDATE", noContent))
        using (var response = await ocs.SendAsync(request))
        {
            var (control, blobs) = await ReadReplyAsync(response);
            Assert.False(control.GetProperty("ChangeAccepted").GetBoolean());
            Assert.False(control.GetProperty("UpdateSkippedDueToReplay").GetBoolean());
            Assert.False(Assert.Single(control.GetProperty("ContainsChangeOnlyFromThisUpdate").EnumerateArray()).GetBoolean());
            Assert.True(JsonElement.DeepEquals(winner, control.GetProperty("NewRevisionId")));
            AssertNoUpdateContent(control);
            Assert.Empty(blobs);
        }

        var stale = UpdateControl(start, peer.ClientId, prefix, 1, "second", otherParts, getNewRevisionContent: true);
        using (var request = SessionRequestWithBlobs(otherTicket, peer, "UPDATE", stale, otherParts))
        using (var response = await ocs.SendAsync(request))
        {
            var (control, blobs) = await ReadReplyAsync(response);
            Assert.False(control.GetProperty("ChangeAccepted").GetBoolean());
            Assert.False(control.GetProperty("UpdateSkippedDueToReplay").GetBoolean());
            Assert.False(control.GetProperty("ContainsChangeOnlyFromThisUpdate")[0].GetBoolean());
            Assert.True(JsonElement.DeepEquals(winner, control.GetProperty("NewRevisionId")));
            Assert.Equal(1, control.GetProperty("NewRevisionContentFormat").GetInt32());
            Assert.Equal(firstParts.Length, control.GetProperty("NewRevisionContent")[0].GetProperty("Items").GetArrayLength());
            AssertBlobs(blobs, firstParts);
        }

        var changes = AppendSecondEdit();
        await StageAsync(ocs, otherTicket, peer, changes);
        var existing = Assert.Single(firstParts, part => part.Key == "alt/[Content_Types].xml");
        UpdatePart[] dictionary = [.. changes, existing];
        var rebased = UpdateControl(winner, peer.ClientId, prefix, 1, "rebased", dictionary, getNewRevisionContent: true);
        var merged = AssertNextRevision(winner, await AcceptUpdateAsync(ocs, otherTicket, peer, rebased));
        var (overlay, payloads) = await GetRevisionAsync(ocs, ticket, writer, PollControl(winner));
        AssertOverlay(merged, overlay, changes);
        AssertBlobs(payloads, changes);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));

        var oldReplay = await AcceptUpdateAsync(ocs, ticket, writer, firstEdit, replay: true);
        Assert.False(Assert.Single(oldReplay.GetProperty("ContainsChangeOnlyFromThisUpdate").EnumerateArray()).GetBoolean());
        AssertNoUpdateContent(oldReplay);

        var unchanged = UpdateControl(merged, peer.ClientId, prefix, 1, "already-current", changes);
        var noOp = await AcceptUpdateAsync(ocs, otherTicket, peer, unchanged);
        AssertNoUpdateContent(noOp);
        Assert.True(JsonElement.DeepEquals(merged, noOp.GetProperty("NewRevisionId")));
        Assert.True(JsonElement.DeepEquals(start, SavedRevision(noOp)));
        var replay = await AcceptUpdateAsync(ocs, otherTicket, peer, unchanged, replay: true);
        Assert.True(JsonElement.DeepEquals(merged, replay.GetProperty("NewRevisionId")));

        var save = CreateTwoEditCheckpoint();
        await StageAsync(ocs, otherTicket, peer, save);
        var regressed = UpdateControl(merged, peer.ClientId, prefix, 0, "regressed-clock", save);
        using (var request = SessionRequest(otherTicket, peer, "UPDATE", regressed))
            await AssertRejectedAsync(ocs, request, HttpStatusCode.Conflict);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));

        var rotated = UpdateControl(merged, peer.ClientId, Guid.NewGuid(), 0, "native-checkpoint", save);
        var committed = await AcceptUpdateAsync(ocs, otherTicket, peer, rotated);
        var last = AssertNextRevision(merged, committed);
        var (confirmed, checkpointBlobs) = await GetRevisionAsync(ocs, ticket, writer, PollControl(merged));
        AssertOverlay(last, confirmed, save);
        AssertBlobs(checkpointBlobs, save);
        Assert.True(JsonElement.DeepEquals(last, confirmed.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));
        var workbook = await editor.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(workbook, 1, "B2")).Value);
        Assert.Equal(ExcelCellValue.Boolean(true), Assert.Single(ExcelWorkbook.ReadRange(workbook, 1, "C3")).Value);
    }

    [Theory]
    [InlineData("absent")]
    [InlineData("unparseable")]
    [InlineData("removed")]
    [InlineData("unindexed-stream")]
    [InlineData("both-streams-unindexed")]
    [InlineData("index-ahead-of-workbook")]
    [InlineData("index-without-workbook")]
    [InlineData("index-behind-stream")]
    public async Task Partial_native_checkpoint_leaves_the_suffix_pending_until_a_second_native_checkpoint(string indexHint)
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        await using var peer = await Fixture.StartAsync(shared: fixture);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        using var remote = peer.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var prefix = Guid.NewGuid();

        async Task<JsonElement> SendAsync(JsonElement previous, int clock, UpdatePart[] parts, bool removeIndex = false)
        {
            await StageAsync(ocs, ticket, writer, parts);
            var edit = UpdateControl(previous, writer.ClientId, prefix, clock, $"change-{clock}", parts);
            if (removeIndex)
            {
                var control = JsonNode.Parse(edit)!;
                control["UpdateDictionary"]!["Items"]!.AsArray().Add(new JsonObject { ["Key"] = RevisionIndexPart });
                edit = control.ToJsonString();
            }
            return await AcceptUpdateAsync(clock <= 2 ? ocs : remote, ticket, writer, edit);
        }

        var start = baseline.GetProperty("NewRevisionId");
        var firstEdit = CreateRevisionParts();
        if (indexHint is "both-streams-unindexed" or "index-behind-stream")
            firstEdit = firstEdit.Where(part => part.Key != RevisionIndexPart).ToArray();
        var first = AssertNextRevision(start, await SendAsync(start, 1, firstEdit));
        var unindexed = indexHint is "unindexed-stream" or "both-streams-unindexed";
        var suffix = AppendSecondEdit();
        if (unindexed) suffix = suffix.Where(part => part.Key != RevisionIndexPart).ToArray();
        if (indexHint == "index-behind-stream") suffix[0] = CreateRevisionIndex(saved: false);
        var second = AssertNextRevision(first, await SendAsync(first, 2, suffix));
        // A checkpoint for the first edit may still carry the old index.
        var save = await SendAsync(second, 3,
            [unindexed || indexHint == "index-behind-stream" ? CreateRevisionIndex(saved: true) :
                CreateTwoEditRevisionIndex(saved: indexHint == "index-ahead-of-workbook" ? 2 : 1),
                CreateWorksheetPart(), CreateSavedWorkbookPart()]);
        var partial = AssertNextRevision(second, save);
        Assert.True(JsonElement.DeepEquals(first, SavedRevision(save)));
        var before = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(before, 1, "B2")).Value);
        Assert.Equal(ExcelCellValue.Blank, Assert.Single(ExcelWorkbook.ReadRange(before, 1, "C3")).Value);

        const string corePart = "docProps/core.xml";
        var core = CreatePart("main/" + corePart, """
            <cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
              xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Updated title</dc:title></cp:coreProperties>
            """);
        UpdatePart[] unrelated = indexHint switch
        {
            "unparseable" => [core, CreatePart(RevisionIndexPart, "<revHdrs")],
            "index-without-workbook" => [core, CreateTwoEditRevisionIndex(saved: 2)],
            _ => [core],
        };
        var updated = await SendAsync(partial, 4, unrelated, removeIndex: indexHint == "removed");
        var metadataRevision = AssertNextRevision(partial, updated);
        Assert.True(JsonElement.DeepEquals(first, SavedRevision(updated)));
        var published = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(core.Payload, ReadZipMember(published, corePart).Payload.ToArray());
        Assert.Equal(ExcelCellValue.Blank, Assert.Single(ExcelWorkbook.ReadRange(published, 1, "C3")).Value);

        var force = JsonSerializer.Serialize(new { BaseRevisionId = new[] { metadataRevision }, ForceHostSaveBeforeReturn = true });
        using (var request = RevisionRequest(ticket, writer, force))
            await AssertRejectedAsync(ocs, request, HttpStatusCode.Conflict);

        var condition = JsonSerializer.Serialize(new { BaseRevisionId = new[] { metadataRevision },
            ForceSynchronizeIfConditions = new[] { new { OcsRevisionNotOnHost = new[] { first } } } });
        var (covered, blobs) = await GetRevisionAsync(ocs, ticket, writer, condition);
        AssertOverlay(metadataRevision, covered, []);
        Assert.Empty(blobs);
        Assert.True(JsonElement.DeepEquals(first, covered.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));
        Assert.Equal(published, await owner.GetByteArrayAsync(WorkbookPath));

        var indexOnly = await SendAsync(metadataRevision, 5, [CreateTwoEditRevisionIndex(saved: 2)]);
        var reported = indexHint is "index-without-workbook" or "index-ahead-of-workbook"
            ? metadataRevision : AssertNextRevision(metadataRevision, indexOnly);
        Assert.True(JsonElement.DeepEquals(first, SavedRevision(indexOnly)));
        Assert.Equal(published, await owner.GetByteArrayAsync(WorkbookPath));

        var main = CreateTwoEditCheckpoint().Where(part => part.Key.StartsWith("main/", StringComparison.Ordinal)).ToArray();
        var completed = await SendAsync(reported, 6, main);
        Assert.True(JsonElement.DeepEquals(AssertNextRevision(reported, completed), SavedRevision(completed)));
        var after = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(after, 1, "B2")).Value);
        Assert.Equal(ExcelCellValue.Boolean(true), Assert.Single(ExcelWorkbook.ReadRange(after, 1, "C3")).Value);
    }

    [Fact]
    public async Task Repeated_index_limits_a_partial_checkpoint_across_hosts()
    {
        await using var fixture = await Fixture.StartAsync();
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var current = baseline.GetProperty("NewRevisionId");
        var prefix = Guid.NewGuid();
        var known = new HashSet<string>();
        int clock = 0;

        async Task<JsonElement> SendAsync(HttpClient client, Session session, UpdatePart[] parts)
        {
            await StageAsync(client, ticket, session, parts.Where(part => known.Add(part.BlobReference)).ToArray());
            var edit = UpdateControl(current, session.ClientId, prefix, ++clock, $"change-{clock}", parts);
            var reply = await AcceptUpdateAsync(client, ticket, session, edit);
            current = AssertNextRevision(current, reply);
            return SavedRevision(reply);
        }

        await SendAsync(ocs, writer, CreateRevisionParts());
        var first = current;
        var suffix = AppendSecondEdit();
        await SendAsync(ocs, writer, suffix);
        var index = CreateTwoEditRevisionIndex(saved: 1);
        await SendAsync(ocs, writer, [index]);

        await using var peer = await Fixture.StartAsync(shared: fixture);
        using var remote = peer.Client();
        var checkpoint = CreateTwoEditCheckpoint();
        var workbook = checkpoint.Single(part => part.Key == "main/" + WorkbookPart);
        var saved = await SendAsync(remote, writer, [CreateWorksheetPart(), workbook, index]);
        Assert.True(JsonElement.DeepEquals(first, saved));
        var partial = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Blank, Assert.Single(ExcelWorkbook.ReadRange(partial, 1, "C3")).Value);

        // Updating styles and the index with a reference to the old workbook cannot save C3.
        var styles = CreatePart("main/xl/styles.xml", $"""
            <styleSheet xmlns="{SpreadsheetNamespace}"><fonts count="1"><font><b/></font></fonts></styleSheet>
            """);
        var metadata = await SendAsync(remote, writer, [styles, workbook, CreateTwoEditRevisionIndex(saved: 2)]);
        Assert.True(JsonElement.DeepEquals(first, metadata));
        var styled = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(styles.Payload, ReadZipMember(styled, "xl/styles.xml").Payload.ToArray());
        Assert.Equal(ExcelCellValue.Blank, Assert.Single(ExcelWorkbook.ReadRange(styled, 1, "C3")).Value);
        using (var last = SessionRequest(ticket, writer, "LEAVE_SESSION", "{}"))
            await AssertRejectedAsync(remote, last, HttpStatusCode.Conflict);

        await using var fresh = await Fixture.StartAsync(shared: fixture);
        using var resumed = fresh.Client();
        var recovered = await JoinAsync(resumed, ticket, writer.ClientId);
        Assert.Equal(writer.SessionId, recovered.SessionId);
        var (revision, blobs) = await GetRevisionAsync(resumed, ticket, recovered, PollControl(first));
        Assert.True(JsonElement.DeepEquals(current, revision.GetProperty("NewRevisionId")));
        var stream = suffix.Single(part => part.Key == RevisionStreamPart);
        Assert.Equal(stream.Payload, Assert.Single(blobs, blob => blob.Reference == stream.BlobReference).Payload.ToArray());
        // Excel publishes an updated workbook and the missing worksheet, reusing the index.
        var final = await SendAsync(resumed, recovered, CreateTwoEditCheckpoint(sheetName: "Renamed"));
        Assert.True(JsonElement.DeepEquals(current, final));
        var after = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Boolean(true), Assert.Single(ExcelWorkbook.ReadRange(after, 1, "C3")).Value);
    }

    [Fact]
    public async Task Reject_ambiguous_revision_stream_without_advancing_the_pending_edit()
    {
        await using var fixture = await Fixture.StartAsync();
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (snapshot, _) = await GetRevisionAsync(ocs, ticket, writer);
        var baseline = snapshot.GetProperty("NewRevisionId");
        var parts = CreateRevisionParts();
        var prefix = Guid.NewGuid();
        await StageAsync(ocs, ticket, writer, parts);
        var accepted = await AcceptUpdateAsync(ocs, ticket, writer,
            UpdateControl(baseline, writer.ClientId, prefix, 1, "edit", parts));
        var pending = AssertNextRevision(baseline, accepted);
        var unknown = CreatePart(RevisionStreamPart, $"""
            <revStream xmlns="{RevisionNamespace}"><xrr rev="2"/><xrr/></revStream>
            """);
        var edit = UpdateControl(pending, writer.ClientId, prefix, 2, "unknown", [unknown]);
        using var request = SessionRequestWithBlobs(ticket, writer, "UPDATE", edit, [unknown]);
        await AssertRejectedAsync(ocs, request, HttpStatusCode.NotImplemented);
        var (overlay, blobs) = await GetRevisionAsync(ocs, ticket, writer, PollControl(baseline));
        AssertOverlay(pending, overlay, parts);
        AssertBlobs(blobs, parts);
    }

    private static UpdatePart[] CreateTwoEditCheckpoint(string sheetName = "Sheet1") =>
    [
        CreateTwoEditRevisionIndex(saved: 2),
        CreatePart("main/" + WorksheetPart, $"""
            <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
              <row r="2"><c r="B2"><v>42</v></c></row>
              <row r="3"><c r="C3" t="b"><v>1</v></c></row>
            </sheetData></worksheet>
            """),
        CreatePart("main/" + WorkbookPart, $"""
            <workbook xmlns="{SpreadsheetNamespace}" xmlns:r="{OfficeRelationships}">
              <xr:revisionPtr xmlns:xr="{RevisionNamespace}" xmlns:xr10="{Revision10Namespace}"
                revIDLastSave="2" documentId="{RevisionDocumentId}" xr10:uidLastSave="{SecondEditId}"/>
              <sheets><sheet name="{sheetName}" sheetId="1" r:id="rId1"/></sheets>
            </workbook>
            """),
    ];

    private static UpdatePart CreateTwoEditRevisionIndex(int saved = 0) => CreatePart(RevisionIndexPart, $"""
        <revHdrs xmlns="{RevisionNamespace}" xmlns:r="{OfficeRelationships}" minRev="1" maxRev="2" docId="{RevisionDocumentId}" endpointId="{EndpointId}" savedRev="{saved}">
          <hdr r:id="rId1" minRev="1" maxRev="2" minRevUid="{EditId}" maxRevUid="{SecondEditId}" time="{EditTime}" flags="0"/>
        </revHdrs>
        """);

    private static UpdatePart[] AppendSecondEdit() =>
    [
        CreateTwoEditRevisionIndex(),
        CreatePart(RevisionStreamPart, $"""
            <revStream xmlns="{RevisionNamespace}" xmlns:x="{SpreadsheetNamespace}">
              <xrr rev="1" uid="{EditId}" sh="{SheetUid}" genVer="47" genBld="16.0.0.0" author="Example" time="{EditTime}">{CellEdit}</xrr>
              <xrr rev="2" uid="{SecondEditId}" sh="{SheetUid}" genVer="47" genBld="16.0.0.0" author="Peer" time="{EditTime}"><c r="C3"><c t="b"><v>1</v></c></c></xrr>
            </revStream>
            """),
    ];
}
