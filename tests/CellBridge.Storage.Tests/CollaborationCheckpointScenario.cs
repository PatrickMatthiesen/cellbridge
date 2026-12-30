using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using static CellBridge.Storage.Tests.CollaborationRepositoryScenario;

namespace CellBridge.Storage.Tests;

internal static class CollaborationCheckpointScenario
{
    internal static async Task RunAsync(StorageProvider writer, StorageProvider reader, CellBridgeActor actor,
        Func<StorageProvider, Guid, byte[], string, Task<PreparedDocumentPublication>> prepare,
        Func<PreparedDocumentPublication, Task<PublicationResult>>? publishCheckpoint = null)
    {
        var created = await CreateAsync(writer, actor, "checkpoint");
        var locks = new SharedDocumentLocks(new CellBridgeDocumentService(writer));
        Assert.True((await locks.ApplyAsync(created.ResourceId, HostLockOperation.Acquire, "host", actor)).Success);
        var head = await ReadHeadAsync(writer, created);
        var rooms = Repository(writer);
        var peer = Repository(reader);
        var initial = Start(head);
        var firstEdit = Record("edit", 9, 250);
        Assert.True(await rooms.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion,
            new(null, initial, [firstEdit], [])));

        var bytes = MinimalDocx.Create("checkpoint package");
        var plan = await prepare(writer, head.ResourceId, bytes, "checkpoint");
        var staleCheckpoint = MakeCheckpoint(initial);
        var newer = Next(initial);
        var latestEdit = Record(firstEdit.Key, 13, 251);
        Assert.True(await peer.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion,
            new(initial.Cursor, newer, [latestEdit], [])));

        var ordinary = await writer.Documents.PublishAsync(plan);
        Assert.Equal(PublicationStatus.ProtocolError, ordinary.Status);
        Assert.Equal("CoherencyFailure", ordinary.ErrorCode);
        await AssertStillPendingAsync();

        var stale = await writer.Documents.PublishAsync(plan with { Collaboration = staleCheckpoint });
        Assert.Equal(PublicationStatus.ProtocolError, stale.Status);
        Assert.Equal("CoherencyFailure", stale.ErrorCode);
        await AssertStillPendingAsync();

        var correct = MakeCheckpoint(newer);
        var checkpoint = plan with { Collaboration = correct };
        var result = publishCheckpoint is null
            ? await writer.Documents.PublishAsync(checkpoint)
            : await publishCheckpoint(checkpoint);
        Assert.Equal(PublicationStatus.Accepted, result.Status);
        var saved = await ReadHeadAsync(reader, head);
        Assert.Equal(head.StateVersion + 1, saved.StateVersion);
        Assert.Equal(head.ContentVersion + 1, saved.ContentVersion);
        Assert.Equal(head.LatestRevisionNumber + 1, saved.LatestRevisionNumber);
        await using var publishedPackage = await reader.Packages.OpenReadAsync(saved.Package);
        using var buffer = new MemoryStream();
        await publishedPackage.CopyToAsync(buffer);
        Assert.Equal(bytes, buffer.ToArray());
        Assert.Equal(plan.Receipt, (await reader.Documents.ReadReceiptAsync(head.ResourceId, plan.Receipt.Operation))?.Receipt);
        var publishedRoom = await peer.ReadCollaborationAsync(head.ResourceId, newer.Cursor);
        Assert.False(publishedRoom.IsSnapshot);
        Assert.Equal(correct.Next, publishedRoom.State);
        Assert.Equal(saved.ContentVersion, publishedRoom.State!.ContentVersion);
        Assert.Equal(firstEdit.Key, Assert.Single(publishedRoom.Removed));
        Assert.Empty(publishedRoom.Records);
        var retry = await writer.Documents.PublishAsync(checkpoint with { Admission = Admit(saved, actor) });
        Assert.Equal(PublicationStatus.Replay, retry.Status);
        Assert.Equal(saved.StateVersion, (await ReadHeadAsync(reader, head)).StateVersion);
        Assert.Equal(correct.Next, (await peer.ReadCollaborationAsync(head.ResourceId, null)).State);

        var replacement = await prepare(writer, head.ResourceId, MinimalDocx.Create("ordinary save"), "ordinary");
        // A room-only write invalidates a prepared projection. Only a
        // server-generated projection can be rebuilt from the same file.
        var clean = publishedRoom.State;
        var moved = Next(clean);
        Assert.True(await peer.TryApplyCollaborationAsync(saved.ResourceId, saved.StateVersion,
            new(clean.Cursor, moved, [], [])));
        var stalePlan = replacement with
        {
            Collaboration = new(clean.Cursor, moved with { ContentVersion = replacement.Receipt.ContentVersion }, [], []),
        };
        Assert.Equal(PublicationStatus.ProtocolError, (await writer.Documents.PublishAsync(stalePlan)).Status);
        var projection = stalePlan with { ActiveExcelWriter = Guid.NewGuid() };
        Assert.Equal(PublicationStatus.Reprepare, (await writer.Documents.PublishAsync(projection)).Status);
        Assert.Equal(moved, (await peer.ReadCollaborationAsync(saved.ResourceId, null)).State);
        Assert.Null((await reader.Documents.ReadReceiptAsync(saved.ResourceId, replacement.Receipt.Operation))?.Receipt);
        Assert.Equal(PublicationStatus.Accepted, (await writer.Documents.PublishAsync(replacement)).Status);
        await AssertEmptyAsync(peer, head, moved.Cursor);

        CollaborationChange MakeCheckpoint(CollaborationState current) =>
            new(current.Cursor, Next(current) with
            {
                ContentVersion = plan.Receipt.ContentVersion,
                ExpiresUtc = new DateTime(2030, 1, 1, 0, 0, 0, DateTimeKind.Utc),
            }, [], [firstEdit.Key]);

        async Task AssertStillPendingAsync()
        {
            var unchanged = await ReadHeadAsync(reader, head);
            Assert.Equal(head.StateVersion, unchanged.StateVersion);
            Assert.Equal(head.ContentVersion, unchanged.ContentVersion);
            Assert.Equal(head.LatestRevisionNumber, unchanged.LatestRevisionNumber);
            Assert.Equal(head.Package, unchanged.Package);
            Assert.Null((await reader.Documents.ReadReceiptAsync(head.ResourceId, plan.Receipt.Operation))?.Receipt);
            var room = await peer.ReadCollaborationAsync(head.ResourceId, initial.Cursor);
            Assert.False(room.IsSnapshot);
            Assert.Equal(newer, room.State);
            Assert.Empty(room.Removed);
            EqualRecord(latestEdit, Assert.Single(room.Records));
        }
    }
}
