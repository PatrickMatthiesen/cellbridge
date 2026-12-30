using System.Text.Json;
using CellBridge.Client;
using CellBridge.Client.Excel;
using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_stale_Excel_projection_retries_only_when_the_room_stays_clean(bool acceptPendingEdit)
    {
        await using var fixture = await StartExcelPublicationFixtureAsync();
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var nativeLease = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var native = await JoinAsync(ocs, ticket, nativeLease.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, native);
        var saved = baseline.GetProperty("NewRevisionId");

        var repository = fixture.Documents.Provider.Documents;
        var rooms = (ICollaborationRepository)repository;
        var gated = new PausingPollRepository(rooms);
        await using var publisher = await Fixture.StartAsync(shared: fixture, rooms: gated,
            configure: options => options.EnableOfficeRealTime = true);
        using var editor = publisher.Client("editor");
        await using var external = await OpenExcelWriterAsync(editor);
        var snapshot = external.GetSnapshot();
        var serial = await fixture.FileKnowledgeAsync();
        var before = Assert.IsType<DocumentControlRead>(await repository.ReadControlAsync(fixture.Head.ResourceId)).Head;
        var hints = new OfficeFilePublicationProbe(publisher.Documents);

        // The publishing host has already selected a clean room. Uploads
        // change its cursor without changing the file. An UPDATE adds a
        // pending edit that must block a replacement even on a retry.
        int reads = 0;
        gated.OnRead = (_, _) => reads++;
        using var pause = gated.PauseNextRead();
        var save = external.TryCommitAsync(snapshot.Revision, EditCell(snapshot.Package, "B2", 99));
        await pause.Entered.WaitAsync(TimeSpan.FromSeconds(10));
        var pendingParts = CreateRevisionParts(sheetUid: NativeSheetUid);
        await StageAsync(ocs, ticket, native, pendingParts);
        JsonElement pending = default;
        if (acceptPendingEdit)
            pending = AssertNextRevision(saved, await AcceptUpdateAsync(ocs, ticket, native,
                UpdateControl(saved, native.ClientId, Guid.NewGuid(), 1, "pending-during-projection", pendingParts)));

        var intervening = Assert.IsType<CollaborationState>((await rooms.ReadCollaborationAsync(before.ResourceId, null)).State);
        Assert.Equal(acceptPendingEdit, intervening.Pending);
        pause.Resume();
        var result = await save;
        var after = Assert.IsType<DocumentControlRead>(await repository.ReadControlAsync(before.ResourceId)).Head;
        var roomAfterSave = Assert.IsType<CollaborationState>(
            (await rooms.ReadCollaborationAsync(before.ResourceId, intervening.Cursor)).State);
        var downloaded = await owner.GetByteArrayAsync(WorkbookPath);
        var (revision, blobs) = await GetRevisionAsync(ocs, ticket, native, PollControl(saved));
        Assert.False(result.HasPendingCommit);

        if (acceptPendingEdit)
        {
            Assert.Equal(1, reads);
            Assert.Equal(CellBridgeCommitStatus.Conflict, result.Status);
            Assert.Equal(before.ContentVersion, after.ContentVersion);
            Assert.Equal(before.LatestRevisionNumber, after.LatestRevisionNumber);
            Assert.Equal(serial, await fixture.FileKnowledgeAsync());
            Assert.Equal(snapshot.Package, downloaded);
            Assert.Empty(hints.Observed);
            Assert.Equal(intervening, roomAfterSave);
            AssertOverlay(pending, revision, pendingParts);
            AssertBlobs(blobs, pendingParts);
            AssertSavedExcelRevision(revision, saved, serial);
            return;
        }

        Assert.Equal(2, reads);
        Assert.Equal(CellBridgeCommitStatus.Committed, result.Status);
        Assert.Equal(before.ContentVersion + 1, after.ContentVersion);
        Assert.Equal(before.LatestRevisionNumber + 1, after.LatestRevisionNumber);
        Assert.Equal(intervening.Cursor with { Version = intervening.Cursor.Version + 1 }, roomAfterSave.Cursor);
        Assert.Equal(after.ContentVersion, roomAfterSave.ContentVersion);
        hints.AssertSingle(after);
        Assert.Equal(ExcelCellValue.Number(99), Assert.Single(ExcelWorkbook.ReadRange(downloaded, 1, "B2")).Value);
        Assert.Equal(1, revision.GetProperty("RevisionContentFormat").GetInt32());
        AssertSavedExcelRevision(revision, AssertNextRevision(saved, revision), await fixture.FileKnowledgeAsync());
    }
}
