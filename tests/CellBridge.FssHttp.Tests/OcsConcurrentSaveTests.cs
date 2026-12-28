using System.Net;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.Client.Excel;
using CellBridge.FssHttp;
using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    [Fact]
    public async Task Whole_file_save_cannot_replace_pending_edits_after_the_Excel_lease_is_released()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        Session writer;
        JsonElement pending;
        await using (var excel = await OpenExcelWriterAsync(owner))
        {
            writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
            var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
            (pending, _) = await AcceptPendingCellEditAsync(ocs, ticket, writer, baseline.GetProperty("NewRevisionId"));
        }

        // The FSSHTTP client has left without sending an OCS leave. A host can
        // now acquire a whole-file lock, but its save must still respect the room.
        var replacement = EditCell(fixture.Workbook, "B2", 99);
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() => fixture.PublishAsync(replacement));
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));
        var (snapshot, _) = await GetRevisionAsync(ocs, ticket, writer, PollControl(pending));
        Assert.True(JsonElement.DeepEquals(pending, snapshot.GetProperty("NewRevisionId")));
        var force = JsonSerializer.Serialize(new { ForceHostSaveBeforeReturn = true });
        using var request = RevisionRequest(ticket, writer, force);
        await AssertRejectedAsync(ocs, request, HttpStatusCode.Conflict);
    }

    [Fact]
    public async Task A_peer_cannot_force_a_checkpoint_with_the_revoked_writers_lease()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        await fixture.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(editor);
        var ticket = await fixture.GetTicketAsync(editor);
        var peerTicket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var peer = await JoinAsync(ocs, peerTicket);
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var (live, _) = await AcceptPendingCellEditAsync(ocs, ticket, writer, baseline.GetProperty("NewRevisionId"));
        await fixture.SetEditorAccessAsync(DocumentAccess.Read);
        var force = JsonSerializer.Serialize(new { BaseRevisionId = new[] { live }, ForceHostSaveBeforeReturn = true });
        using (var revoked = RevisionRequest(ticket, writer, force))
            await AssertRejectedAsync(ocs, revoked, HttpStatusCode.Forbidden);
        using (var requested = RevisionRequest(peerTicket, peer, force))
            await AssertRejectedAsync(ocs, requested, HttpStatusCode.Conflict);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));
    }

    [Fact]
    public async Task Pending_ocs_edit_blocks_an_overlapping_FssHttp_save_until_the_host_checkpoint()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        await fixture.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var baseRevision = baseline.GetProperty("NewRevisionId");

        JsonElement liveRevision;
        await using (var external = await OpenExcelWriterAsync(editor))
        {
            Assert.NotEqual(excel.ClientId, external.ClientId);
            var original = external.GetSnapshot();
            Assert.Equal(excel.Revision, original.Revision);
            Assert.Equal(fixture.Workbook, original.Package);
            var overlapping = EditCell(original.Package, "B2", 99);

            var pendingEdit = await AcceptPendingCellEditAsync(ocs, ticket, writer, baseRevision);
            liveRevision = pendingEdit.Revision;

            var blocked = await external.TryCommitAsync(original.Revision, overlapping);
            Assert.Equal(CellBridgeCommitStatus.Conflict, blocked.Status);
            Assert.False(blocked.HasPendingCommit);
            Assert.Equal(original.Revision, blocked.Revision);
            Assert.Equal(original.Package, await owner.GetByteArrayAsync(WorkbookPath));

            var (pending, pendingBlobs) = await GetRevisionAsync(ocs, ticket, writer, PollControl(baseRevision));
            AssertOverlay(liveRevision, pending, pendingEdit.Parts);
            AssertBlobs(pendingBlobs, pendingEdit.Parts);
        }

        var saved = await ForcePendingCellCheckpointAsync(ocs, ticket, writer, liveRevision);

        var downloaded = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(downloaded, 1, "B2")).Value);

        await using var freshEditor = await OpenExcelWriterAsync(editor);
        var workbook = new ExcelWorkbookSession(freshEditor);
        var read = await workbook.ExecuteAsync(new(ExcelDocumentOperation.ReadRange, SheetId: 1, Range: "B2"));
        Assert.Equal(ExcelDocumentStatus.Success, read.Status);
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(read.Cells!).Value);

        var fresh = freshEditor.GetSnapshot();
        Assert.Equal(downloaded, fresh.Package);
        var subsequent = EditCell(fresh.Package, "C2", 7);
        var committed = await freshEditor.TryCommitAsync(fresh.Revision, subsequent);
        Assert.Equal(CellBridgeCommitStatus.Committed, committed.Status);
        Assert.Equal(subsequent, await owner.GetByteArrayAsync(WorkbookPath));

        using var stale = RevisionRequest(ticket, writer, PollControl(saved));
        await AssertRejectedAsync(ocs, stale, HttpStatusCode.Conflict);
        var joined = await JoinAsync(ocs, ticket, writer.ClientId);
        Assert.NotEqual(writer.SessionId, joined.SessionId);
    }

    [Fact]
    public async Task Pending_ocs_edit_blocks_FssHttp_version_restore_until_the_host_checkpoint()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        await fixture.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var current = EditCell(fixture.Workbook, "C2", 7);
        var seed = await excel.TryCommitAsync(excel.Revision, current);
        Assert.Equal(CellBridgeCommitStatus.Committed, seed.Status);
        await using var external = await OpenExcelWriterAsync(editor);

        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var baseRevision = baseline.GetProperty("NewRevisionId");
        var (live, parts) = await AcceptPendingCellEditAsync(ocs, ticket, writer, baseRevision);

        Assert.Equal("CoherencyFailure", await RestoreInitialWorkbookAsync(editor, external));
        Assert.Equal(current, await owner.GetByteArrayAsync(WorkbookPath));
        var (pending, pendingBlobs) = await GetRevisionAsync(ocs, ticket, writer, PollControl(baseRevision));
        AssertOverlay(live, pending, parts);
        AssertBlobs(pendingBlobs, parts);

        await ForcePendingCellCheckpointAsync(ocs, ticket, writer, live);
        var checkpointed = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(checkpointed, 1, "B2")).Value);

        Assert.Equal("Success", await RestoreInitialWorkbookAsync(editor, external));
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));
        using var stale = RevisionRequest(ticket, writer);
        await AssertRejectedAsync(ocs, stale, HttpStatusCode.Conflict);
    }

    private static async Task<(JsonElement Revision, UpdatePart[] Parts)> AcceptPendingCellEditAsync(
        HttpClient ocs, Ticket ticket, Session writer, JsonElement baseRevision)
    {
        var parts = CreateRevisionParts(sheetUid: Guid.Empty.ToString("B"));
        await StageAsync(ocs, ticket, writer, parts);
        var edit = UpdateControl(baseRevision, writer.ClientId, Guid.NewGuid(), 1, "pending-cell-edit", parts);
        var accepted = await AcceptUpdateAsync(ocs, ticket, writer, edit);
        var live = AssertNextRevision(baseRevision, accepted);
        Assert.True(JsonElement.DeepEquals(baseRevision, SavedRevision(accepted)));
        return (live, parts);
    }

    private static async Task<JsonElement> ForcePendingCellCheckpointAsync(
        HttpClient ocs, Ticket ticket, Session writer, JsonElement liveRevision)
    {
        var force = JsonSerializer.Serialize(new { BaseRevisionId = new[] { liveRevision }, ForceHostSaveBeforeReturn = true });
        var (checkpoint, _) = await GetRevisionAsync(ocs, ticket, writer, force);
        var saved = AssertNextRevision(liveRevision, checkpoint);
        Assert.True(JsonElement.DeepEquals(saved, checkpoint.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));
        return saved;
    }

    private static async Task<string?> RestoreInitialWorkbookAsync(HttpClient client, CellBridgeDocumentSession session)
    {
        var transport = new HttpCellBridgeTransport(client, new Uri(Origin));
        var execution = await transport.ExecuteAsync(new CellStorageRequest
        {
            CorrelationId = Guid.NewGuid(),
            Requests = [new()
            {
                RequestToken = 1,
                Url = session.DocumentUri.AbsoluteUri,
                ResourceId = session.ResourceId,
                UseResourceId = true,
                SubRequests = [new()
                {
                    Type = SubRequestType.Versioning,
                    SubRequestToken = 1,
                    SubRequestDataAttributes =
                    {
                        ["VersioningRequestType"] = "RestoreVersion",
                        ["Version"] = "1.0",
                        ["SchemaLockID"] = CellBridgeDocumentSession.ExcelSchemaLockId,
                        ["ClientID"] = session.ClientId.ToString("B"),
                    },
                }],
            }],
        });
        return Assert.Single(Assert.Single(execution.Response.Responses).SubResponses).ErrorCode;
    }

    private static byte[] EditCell(byte[] package, string address, double value)
    {
        var edit = ExcelWorkbook.MergeCells(package, package, 1, [new(address, ExcelCellValue.Number(value))]);
        Assert.NotNull(edit.Package);
        return edit.Package;
    }
}
