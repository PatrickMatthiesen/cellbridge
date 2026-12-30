using System.Text.Json;
using CellBridge.AspNetCore;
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
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var nativeLease = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var native = await JoinAsync(ocs, ticket, nativeLease.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, native);
        var saved = baseline.GetProperty("NewRevisionId");
        await using var external = await OpenExcelWriterAsync(editor);
        var snapshot = external.GetSnapshot();
        var serial = await fixture.FileKnowledgeAsync();
        var documents = fixture.Documents;
        var repository = documents.Provider.Documents;
        var rooms = Assert.IsAssignableFrom<ICollaborationRepository>(repository);
        var before = Assert.IsType<DocumentControlRead>(await repository.ReadControlAsync(fixture.Head.ResourceId)).Head;
        var publisher = Assert.IsAssignableFrom<IExcelCollaborationPublisher>(documents.ExcelCollaboration);
        var hints = new OfficeFilePublicationProbe(documents);
        CollaborationState? advanced = null;
        JsonElement pending = default;
        UpdatePart[] pendingParts = [];
        var race = new ExcelProjectionProbe(publisher, AdvanceRoomAsync);
        documents.ExcelCollaboration = race;

        var result = await external.TryCommitAsync(snapshot.Revision, EditCell(snapshot.Package, "B2", 99));
        var intervening = Assert.IsType<CollaborationState>(advanced);
        var after = Assert.IsType<DocumentControlRead>(await repository.ReadControlAsync(before.ResourceId)).Head;
        var roomAfterSave = Assert.IsType<CollaborationState>(
            (await rooms.ReadCollaborationAsync(before.ResourceId, intervening.Cursor)).State);
        var downloaded = await owner.GetByteArrayAsync(WorkbookPath);
        var (revision, blobs) = await GetRevisionAsync(ocs, ticket, native, PollControl(saved));
        Assert.False(result.HasPendingCommit);

        if (acceptPendingEdit)
        {
            Assert.Equal(1, race.Attempts);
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

        Assert.Equal(2, race.Attempts);
        Assert.Equal(CellBridgeCommitStatus.Committed, result.Status);
        Assert.Equal(before.ContentVersion + 1, after.ContentVersion);
        Assert.Equal(before.LatestRevisionNumber + 1, after.LatestRevisionNumber);
        Assert.Equal(intervening.Cursor with { Version = intervening.Cursor.Version + 1 }, roomAfterSave.Cursor);
        Assert.Equal(after.ContentVersion, roomAfterSave.ContentVersion);
        hints.AssertSingle(after);
        Assert.Equal(ExcelCellValue.Number(99), Assert.Single(ExcelWorkbook.ReadRange(downloaded, 1, "B2")).Value);
        Assert.Equal(1, revision.GetProperty("RevisionContentFormat").GetInt32());
        AssertSavedExcelRevision(revision, AssertNextRevision(saved, revision), await fixture.FileKnowledgeAsync());

        async Task AdvanceRoomAsync(DocumentControlRead control, ExcelCollaborationEdit edit, CancellationToken ct)
        {
            var change = Assert.IsType<CollaborationChange>(edit.Change);
            Assert.Equal(nativeLease.ClientId, edit.ActiveExcelWriter);
            if (advanced is not null)
            {
                Assert.Equal<CollaborationCursor?>(advanced.Cursor, change.Expected);
                return;
            }

            var state = Assert.IsType<CollaborationState>((await rooms.ReadCollaborationAsync(before.ResourceId, change.Expected, ct)).State);
            Assert.Equal<CollaborationCursor?>(state.Cursor, change.Expected);
            Assert.False(state.Pending);
            if (acceptPendingEdit)
            {
                pendingParts = CreateRevisionParts(sheetUid: NativeSheetUid);
                await StageAsync(ocs, ticket, native, pendingParts);
                pending = AssertNextRevision(saved, await AcceptUpdateAsync(ocs, ticket, native,
                    UpdateControl(saved, native.ClientId, Guid.NewGuid(), 1, "pending-during-projection", pendingParts)));
            }
            else
            {
                // Model the cursor advance from a membership write without changing the file.
                var next = state with { Cursor = state.Cursor with { Version = state.Cursor.Version + 1 } };
                Assert.True(await rooms.TryApplyCollaborationAsync(before.ResourceId, control.Head.StateVersion,
                    new(state.Cursor, next, [], []), ct));
            }

            advanced = Assert.IsType<CollaborationState>((await rooms.ReadCollaborationAsync(before.ResourceId, state.Cursor, ct)).State);
            Assert.NotEqual(state.Cursor, advanced.Cursor);
            Assert.Equal(acceptPendingEdit, advanced.Pending);
            Assert.Equal(control.Head.ContentVersion, advanced.ContentVersion);
            var unchanged = Assert.IsType<DocumentControlRead>(await repository.ReadControlAsync(before.ResourceId, ct)).Head;
            Assert.Equal(control.Head.StateVersion, unchanged.StateVersion);
            Assert.Equal(control.Head.Package, unchanged.Package);
        }
    }

    private sealed class ExcelProjectionProbe(IExcelCollaborationPublisher publisher,
        Func<DocumentControlRead, ExcelCollaborationEdit, CancellationToken, Task> afterPrepare) : IExcelCollaborationPublisher
    {
        internal int Attempts { get; private set; }

        public async ValueTask<ExcelCollaborationEdit?> PrepareAsync(DocumentControlRead control, Guid writer,
            ValidatedZipIndex previous, ValidatedZipIndex candidate, Func<ChunkMapStream> openWorkbook, CancellationToken ct)
        {
            Attempts++;
            var edit = await publisher.PrepareAsync(control, writer, previous, candidate, openWorkbook, ct);
            if (edit is null) return null;
            try
            {
                await afterPrepare(control, edit, ct);
                return edit;
            }
            catch
            {
                edit.Dispose();
                throw;
            }
        }
    }
}
