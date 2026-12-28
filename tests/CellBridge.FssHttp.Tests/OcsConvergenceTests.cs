using System.Net;
using System.Text.Json;
using CellBridge.Client.Excel;
using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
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

        // Retrying on top of the new sequence must retain the first writer's revision.
        var replaced = UpdateControl(winner, peer.ClientId, prefix, 1, "replaced", otherParts);
        using (var request = SessionRequestWithBlobs(otherTicket, peer, "UPDATE", replaced, otherParts))
            await AssertRejectedAsync(ocs, request, HttpStatusCode.Conflict);

        var changes = AppendSecondEdit();
        await StageAsync(ocs, otherTicket, peer, changes);
        var rebased = UpdateControl(winner, peer.ClientId, prefix, 1, "rebased", changes, getNewRevisionContent: true);
        var merged = AssertNextRevision(winner, await AcceptUpdateAsync(ocs, otherTicket, peer, rebased));
        var (overlay, payloads) = await GetRevisionAsync(ocs, ticket, writer, PollControl(winner));
        AssertOverlay(merged, overlay, changes);
        AssertBlobs(payloads, changes);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));

        var force = JsonSerializer.Serialize(new { BaseRevisionId = new[] { merged }, ForceHostSaveBeforeReturn = true });
        var (committed, _) = await GetRevisionAsync(ocs, ticket, writer, force);
        var last = AssertNextRevision(merged, committed);
        var (confirmed, _) = await GetRevisionAsync(ocs, otherTicket, peer, PollControl(merged));
        Assert.True(JsonElement.DeepEquals(last, confirmed.GetProperty("NewRevisionId")));
        Assert.True(JsonElement.DeepEquals(last, confirmed.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));
        var workbook = await editor.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(workbook, 1, "B2")).Value);
        Assert.Equal(ExcelCellValue.Boolean(true), Assert.Single(ExcelWorkbook.ReadRange(workbook, 1, "C3")).Value);
    }

    [Fact]
    public async Task Native_save_can_cover_an_earlier_revision_and_leave_a_later_cell_for_the_server()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var prefix = Guid.NewGuid();

        async Task<JsonElement> SendAsync(JsonElement previous, int clock, UpdatePart[] parts)
        {
            await StageAsync(ocs, ticket, writer, parts);
            var edit = UpdateControl(previous, writer.ClientId, prefix, clock, $"change-{clock}", parts);
            return await AcceptUpdateAsync(ocs, ticket, writer, edit);
        }

        var start = baseline.GetProperty("NewRevisionId");
        var first = AssertNextRevision(start, await SendAsync(start, 1, CreateRevisionParts()));
        var second = AssertNextRevision(first, await SendAsync(first, 2, AppendSecondEdit()));
        var save = await SendAsync(second, 3,
            [AppendSecondEdit(saved: 1)[0], CreateWorksheetPart(), CreateSavedWorkbookPart()]);
        var partial = AssertNextRevision(second, save);
        Assert.True(JsonElement.DeepEquals(first, SavedRevision(save)));
        var before = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(before, 1, "B2")).Value);
        Assert.Equal(ExcelCellValue.Blank, Assert.Single(ExcelWorkbook.ReadRange(before, 1, "C3")).Value);

        await ForcePendingCellCheckpointAsync(ocs, ticket, writer, partial);
        var after = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(after, 1, "B2")).Value);
        Assert.Equal(ExcelCellValue.Boolean(true), Assert.Single(ExcelWorkbook.ReadRange(after, 1, "C3")).Value);
    }

    private static UpdatePart[] AppendSecondEdit(int saved = 0)
    {
        const string next = "{33333333-3333-3333-3333-333333333333}";
        return
        [
            CreatePart(RevisionIndexPart, $"""
                <revHdrs xmlns="{RevisionNamespace}" xmlns:r="{OfficeRelationships}" minRev="1" maxRev="2" docId="{RevisionDocumentId}" endpointId="{EndpointId}" savedRev="{saved}">
                  <hdr r:id="rId1" minRev="1" maxRev="2" minRevUid="{EditId}" maxRevUid="{next}" time="{EditTime}" flags="0"/>
                </revHdrs>
                """),
            CreatePart(RevisionStreamPart, $"""
                <revStream xmlns="{RevisionNamespace}" xmlns:x="{SpreadsheetNamespace}">
                  <xrr rev="1" uid="{EditId}" sh="{SheetUid}" genVer="47" genBld="16.0.0.0" author="Example" time="{EditTime}">{CellEdit}</xrr>
                  <xrr rev="2" uid="{next}" sh="{SheetUid}" genVer="47" genBld="16.0.0.0" author="Peer" time="{EditTime}"><c r="C3"><c t="b"><v>1</v></c></c></xrr>
                </revStream>
                """),
        ];
    }
}
