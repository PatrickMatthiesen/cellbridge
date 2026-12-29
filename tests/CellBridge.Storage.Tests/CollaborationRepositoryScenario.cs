using System.Collections.Immutable;
using CellBridge.AspNetCore;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.Storage.Tests;

internal static class CollaborationRepositoryScenario
{
    private static readonly DateTime Cutoff = new(2030, 1, 1, 0, 0, 0, DateTimeKind.Utc);

    internal static async Task CompareAndSwapAsync(StorageProvider first, StorageProvider second, CellBridgeActor actor)
    {
        var head = await CreateAsync(first, actor, "cas");
        var roomA = Repository(first);
        var roomB = Repository(second);
        var initial = Start(head);
        Assert.True(await roomA.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion, new(null, initial, [], [])));

        var readA = Assert.IsType<CollaborationState>((await roomA.ReadCollaborationAsync(head.ResourceId, null)).State);
        var readB = Assert.IsType<CollaborationState>((await roomB.ReadCollaborationAsync(head.ResourceId, null)).State);
        Assert.Equal(initial, readA);
        Assert.Equal(initial, readB);

        var entryA = Record("client-a", 1);
        var entryB = Record("client-b", 2);
        var updateA = new CollaborationChange(readA.Cursor, Next(readA), [entryA], []);
        var updateB = new CollaborationChange(readB.Cursor, Next(readB), [entryB], []);
        var writes = await Task.WhenAll(
            roomA.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion, updateA).AsTask(),
            roomB.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion, updateB).AsTask());
        Assert.Single(writes, applied => applied);

        var winner = writes[0] ? entryA : entryB;
        var replay = await roomB.ReadCollaborationAsync(head.ResourceId, initial.Cursor);
        Assert.False(replay.IsSnapshot);
        var current = Assert.IsType<CollaborationState>(replay.State);
        Assert.Equal(Next(initial), current);
        EqualRecord(winner, Assert.Single(replay.Records));
        Assert.Empty(replay.Removed);
        Assert.False(await roomA.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion, writes[0] ? updateA : updateB));
        Assert.Equal(head.StateVersion, (await ReadHeadAsync(second, head)).StateVersion);

        // Changing the head fences a writer even when the room cursor still matches.
        var locks = new SharedDocumentLocks(new CellBridgeDocumentService(second));
        Assert.True((await locks.ApplyAsync(head.ResourceId, HostLockOperation.Acquire, "collaboration-cas", actor)).Success);
        var changed = await ReadHeadAsync(second, head);
        Assert.Equal(head.StateVersion + 1, changed.StateVersion);
        Assert.Equal(head.ContentVersion, changed.ContentVersion);
        var next = new CollaborationChange(current.Cursor, Next(current), [], [winner.Key]);
        Assert.False(await roomA.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion, next));
        var unchanged = await roomA.ReadCollaborationAsync(head.ResourceId, current.Cursor);
        Assert.Equal(current, unchanged.State);
        Assert.False(unchanged.IsSnapshot);
        Assert.Empty(unchanged.Records);
        Assert.Empty(unchanged.Removed);

        Assert.True(await roomB.TryApplyCollaborationAsync(head.ResourceId, changed.StateVersion, next));
        var applied = await roomA.ReadCollaborationAsync(head.ResourceId, current.Cursor);
        Assert.False(applied.IsSnapshot);
        Assert.Equal(next.Next, applied.State);
        Assert.Equal(winner.Key, Assert.Single(applied.Removed));
        Assert.Empty(applied.Records);
    }

    internal static async Task ReplayAndReloadAsync(StorageProvider writer, StorageProvider reader, CellBridgeActor actor)
    {
        var head = await CreateAsync(writer, actor, "replay");
        var rooms = Repository(writer);
        var peer = Repository(reader);
        var initial = Start(head);
        var original = Record("binary", 7, 81, CollaborationChange.MaxPageBytes, 311);
        var removed = Record("binary-retired", 3, 83);
        Assert.True(await rooms.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion,
            new(null, initial, [original, removed], [])));

        var latest = Record(original.Key, 17, CollaborationChange.MaxPageBytes, 535);
        var headerOnly = Record("Binary", 31);
        var replacement = Next(initial);
        Assert.True(await rooms.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion,
            new(initial.Cursor, replacement, [latest, headerOnly], [removed.Key])));

        var current = replacement;
        for (var i = 1; i < CollaborationChange.RetainedVersions; i++)
        {
            var next = Next(current);
            Assert.True(await rooms.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion,
                new(current.Cursor, next, [], [])));
            current = next;
        }

        Assert.Equal(initial.Cursor.Version + CollaborationChange.RetainedVersions, current.Cursor.Version);
        var retained = await peer.ReadCollaborationAsync(head.ResourceId, initial.Cursor);
        Assert.False(retained.IsSnapshot);
        Assert.Equal(current, retained.State);
        Assert.Equal(removed.Key, Assert.Single(retained.Removed));
        Assert.Collection(retained.Records.OrderBy(record => record.Key, StringComparer.Ordinal),
            record => EqualRecord(headerOnly, record), record => EqualRecord(latest, record));

        var snapshotState = Next(current);
        Assert.True(await rooms.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion,
            new(current.Cursor, snapshotState, [], [])));

        var reload = await peer.ReadCollaborationAsync(head.ResourceId, initial.Cursor);
        Assert.True(reload.IsSnapshot);
        Assert.Equal(snapshotState, reload.State);
        Assert.Empty(reload.Removed);
        Assert.Collection(reload.Records.OrderBy(record => record.Key, StringComparer.Ordinal),
            record => EqualRecord(headerOnly, record), record => EqualRecord(latest, record));

        var afterRemoval = await peer.ReadCollaborationAsync(head.ResourceId, replacement.Cursor);
        Assert.False(afterRemoval.IsSnapshot);
        Assert.Equal(snapshotState, afterRemoval.State);
        Assert.Empty(afterRemoval.Records);
        Assert.Empty(afterRemoval.Removed);
    }

    internal static async Task ExpiryAndLifecycleAsync(StorageProvider provider, CellBridgeActor actor)
    {
        var rooms = Repository(provider);
        var oldest = await CreateAsync(provider, actor, "oldest");
        var due = await CreateAsync(provider, actor, "due");
        var live = await CreateAsync(provider, actor, "live");
        var pending = await CreateAsync(provider, actor, "pending");
        var page = Record("content", 23, 100);
        var oldState = await OpenAsync(oldest, Cutoff.AddSeconds(-1));
        await OpenAsync(due, Cutoff);
        var liveState = await OpenAsync(live, Cutoff.AddSeconds(1));
        var pendingState = await OpenAsync(pending, null);

        Assert.Equal(1, await rooms.ExpireCollaborationAsync(Cutoff, 1));
        await AssertEmptyAsync(rooms, oldest, oldState.Cursor);
        Assert.NotNull((await rooms.ReadCollaborationAsync(due.ResourceId, null)).State);
        Assert.Equal(1, await rooms.ExpireCollaborationAsync(Cutoff, 2));
        await AssertEmptyAsync(rooms, due);
        Assert.Equal(0, await rooms.ExpireCollaborationAsync(Cutoff, 2));

        var rejectedRename = await RenameAsync(pending);
        Assert.False(rejectedRename.Changed);
        Assert.Equal("CoherencyFailure", rejectedRename.ErrorCode);
        Assert.False((await DeleteAsync(pending)).Applied);
        var unchanged = await ReadHeadAsync(provider, pending);
        Assert.Equal(pending.StateVersion, unchanged.StateVersion);
        Assert.Equal(pending.Path, unchanged.Path);
        Assert.False(unchanged.IsDeleted);
        var savedRoom = await rooms.ReadCollaborationAsync(pending.ResourceId, null);
        Assert.Equal(pendingState, savedRoom.State);
        EqualRecord(page, Assert.Single(savedRoom.Records));

        Assert.Equal(liveState, (await rooms.ReadCollaborationAsync(live.ResourceId, null)).State);
        var renamed = await RenameAsync(live);
        Assert.True(renamed.Changed);
        await AssertEmptyAsync(rooms, live, liveState.Cursor);
        var reopened = await OpenAsync(renamed.Current, Cutoff.AddSeconds(1));
        var newEpoch = await rooms.ReadCollaborationAsync(live.ResourceId, liveState.Cursor);
        Assert.True(newEpoch.IsSnapshot);
        Assert.Equal(reopened, newEpoch.State);
        Assert.NotEqual(liveState.Cursor.Epoch, reopened.Cursor.Epoch);
        EqualRecord(page, Assert.Single(newEpoch.Records));

        Assert.True((await DeleteAsync(renamed.Current)).Applied);
        await AssertEmptyAsync(rooms, live, reopened.Cursor);

        async Task<CollaborationState> OpenAsync(DocumentHead head, DateTime? expiry)
        {
            var state = Start(head, expiry);
            Assert.True(await rooms.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion,
                new(null, state, [page], [])));
            return state;
        }

        ValueTask<PathChangeResult> RenameAsync(DocumentHead head)
        {
            var path = "/renamed-" + head.ResourceId.ToString("N") + ".docx";
            return provider.Documents.ChangePathAsync(new(head.ResourceId, Admit(head, actor), path, StorageIds.PathKey(path),
                ImmutableDictionary<string, string>.Empty));
        }

        ValueTask<LifecycleResult> DeleteAsync(DocumentHead head) =>
            provider.Documents.ChangeLifecycleAsync(new DocumentLifecycleCommand.Delete(head.ResourceId,
                head.LifecycleGeneration, head.StateVersion));
    }

    internal static ICollaborationRepository Repository(StorageProvider provider) =>
        Assert.IsAssignableFrom<ICollaborationRepository>(provider.Documents);

    internal static DocumentActorAdmission Admit(DocumentHead head, CellBridgeActor actor) =>
        new(actor.Identity, head.ResourceId, head.LifecycleGeneration,
            head.Security.AuthorizationPolicy, head.Security.AccessFor(actor.Identity.Subject))
        {
            AuthorityGeneration = head.AuthorityGeneration,
            StateVersion = head.StateVersion,
        };

    internal static async Task<DocumentHead> CreateAsync(StorageProvider provider, CellBridgeActor actor, string name) =>
        Assert.IsType<DocumentHead>(await new CellBridgeDocumentService(provider)
            .CreateAsync("/collaboration-" + name + ".docx", MinimalDocx.Create(name), actor));

    internal static async Task<DocumentHead> ReadHeadAsync(StorageProvider provider, DocumentHead head) =>
        Assert.IsType<DocumentHead>(await provider.Documents.FindAsync(new DocumentIdentity.Resource(head.ResourceId)));

    internal static CollaborationState Start(DocumentHead head, DateTime? expires = null) =>
        new(new(Guid.NewGuid(), 1), head.LifecycleGeneration, head.ContentVersion, expires);

    internal static CollaborationState Next(CollaborationState state) =>
        state with { Cursor = state.Cursor with { Version = state.Cursor.Version + 1 } };

    internal static CollaborationRecord Record(string key, int seed, params int[] pageSizes) =>
        new(key, Bytes(seed + 1, 19), pageSizes.Select((size, index) => (ReadOnlyMemory<byte>)Bytes(seed + index, size)).ToArray());

    internal static void EqualRecord(CollaborationRecord expected, CollaborationRecord actual)
    {
        Assert.Equal(expected.Key, actual.Key);
        Assert.Equal(expected.Header.ToArray(), actual.Header.ToArray());
        Assert.Equal(expected.Pages.Count, actual.Pages.Count);
        for (var i = 0; i < expected.Pages.Count; i++)
            Assert.Equal(expected.Pages[i].ToArray(), actual.Pages[i].ToArray());
    }

    internal static async Task AssertEmptyAsync(ICollaborationRepository rooms, DocumentHead head, CollaborationCursor? after = null)
    {
        var read = await rooms.ReadCollaborationAsync(head.ResourceId, after);
        Assert.Null(read.State);
        Assert.True(read.IsSnapshot);
        Assert.Empty(read.Records);
        Assert.Empty(read.Removed);
    }

    private static byte[] Bytes(int seed, int length) =>
        Enumerable.Range(0, length).Select(index => (byte)(index * seed + index / 251)).ToArray();
}
