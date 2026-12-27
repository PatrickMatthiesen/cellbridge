using System.Collections.Immutable;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.Tests;

public sealed partial class InMemoryDocumentRepositoryTests
{
    [Fact]
    public Task CatalogContinuationReflectsCurrentGrantsAndRemovedAnchors()
    {
        var content = new InMemoryContentStore();
        return NormalizedProviderScenarios.CatalogContinuationAsync(new(new InMemoryDocumentRepository(content), content));
    }

    [Fact]
    public async Task CatalogTracksOnlyCommittedLivePathsThroughRecreationAndRecovery()
    {
        var (repository, content, seed) = await RepositoryAsync();
        var original = Assert.Single(await repository.ListAsync(0, 1));
        var last = (await repository.CreateAsync(await SeedAsync(content, "/z.docx"))).Current!;
        Assert.False((await repository.CreateAsync(seed with
            { Head = seed.Head with { Path = "/a.docx", PathKey = StorageIds.PathKey("/a.docx") } })).Created);
        Assert.False((await repository.ChangePathAsync(Rename(original, last.Path))).Changed);
        Assert.Equal([original, last], await repository.ListAsync(0, int.MaxValue));

        var moved = (await repository.ChangePathAsync(Rename(last, "/a.docx"))).Current;
        Assert.Equal([moved, original], await repository.ListAsync(0, 2));
        var renamed = (await repository.ChangePathAsync(Rename(moved, "/A.docx"))).Current;
        Assert.Equal("/A.docx", Assert.Single(await repository.ListAfterAsync(null, 1)).Path);
        Assert.Equal(original, Assert.Single(await repository.ListAsync(1, 2)));
        Assert.Empty(await repository.ListAsync(int.MaxValue, 1));

        var delete = new DocumentLifecycleCommand.Delete(renamed.ResourceId, 1, renamed.StateVersion);
        Assert.False((await repository.ChangeLifecycleAsync(new DocumentLifecycleCommand.Delete(moved.ResourceId, 1, moved.StateVersion))).Applied);
        Assert.Equal(renamed, Assert.Single(await repository.ListAsync(0, 1)));
        var deleted = (await repository.ChangeLifecycleAsync(delete)).Current!;
        Assert.Equal(original, Assert.Single(await repository.ListAsync(0, 2)));
        var replacement = await SeedAsync(content, renamed.Path, lifecycle: 2);
        var recreate = new DocumentLifecycleCommand.Recreate(deleted.ResourceId, 1, deleted.StateVersion, replacement);
        var created = (await repository.ChangeLifecycleAsync(recreate)).Current!;
        Assert.True((await repository.ChangeLifecycleAsync(recreate)).Applied);
        Assert.Equal([created, original], await repository.ListAsync(0, 3));

        var restored = new InMemoryDocumentRepository(content);
        await restored.ImportRecoveryAsync(await repository.CaptureRecoveryAsync(), new(Guid.NewGuid(), new string('a', 64), 3, 3));
        Assert.Equal([created.ResourceId, original.ResourceId], (await restored.ListAsync(0, 3)).Select(h => h.ResourceId));
        var cursor = new DocumentCatalogKey(deleted.PathKey, deleted.ResourceId);
        var expected = created.ResourceId.CompareTo(deleted.ResourceId) > 0 ? created : original;
        Assert.Equal(expected.ResourceId, Assert.Single(await restored.ListAfterAsync(cursor, 1)).ResourceId);
    }

    [Fact]
    public async Task CatalogRejectsUnclaimedLivePathsBeforePublishingRecovery()
    {
        var (source, content, _) = await RepositoryAsync();
        var snapshot = await source.CaptureRecoveryAsync();
        var missing = Assert.Single(snapshot.Snapshots) with { PathClaims = [] };
        var head = missing.Current.Head;
        var counters = head.Counters with { StoredBytes = NormalizedDocumentRecovery.StoredBytes(missing) };
        missing = missing with { Current = missing.Current with { Head = head with { Counters = counters } } };
        var target = new InMemoryDocumentRepository(content);
        var receipt = new RecoveryReceipt(Guid.NewGuid(), new string('b', 64), 1, 1);
        await Assert.ThrowsAsync<StorageCorruptionException>(async () =>
            await target.ImportRecoveryAsync(snapshot with { Snapshots = [missing] }, receipt));
        await target.ImportRecoveryAsync(snapshot, receipt);
        Assert.Equal(head.ResourceId, Assert.Single(await target.ListAsync(0, 1)).ResourceId);
    }

    [Fact]
    public async Task CatalogPagesStayOrderedDuringConcurrentMovesAndRetainCompletedChanges()
    {
        var (repository, content, _) = await RepositoryAsync();
        var other = (await repository.CreateAsync(await SeedAsync(content, "/middle.docx"))).Current!;
        var first = Assert.Single(await repository.ListAsync(0, 1));
        async Task<DocumentHead> MoveAsync(DocumentHead head, string path)
        {
            var initial = head.Path;
            for (var i = 0; i < 21; i++)
            {
                await Task.Yield();
                var result = await repository.ChangePathAsync(Rename(head, i % 2 == 0 ? path : initial));
                Assert.True(result.Changed);
                head = result.Current;
            }
            return head;
        }
        var moves = Task.WhenAll(MoveAsync(first, "/z.docx"), MoveAsync(other, "/a.docx"));
        for (var i = 0; i < 42; i++)
        {
            await Task.Yield();
            var page = await repository.ListAsync(0, 3);
            Assert.Equal(2, page.Count);
            Assert.True(string.CompareOrdinal(page[0].PathKey, page[1].PathKey) < 0);
            Assert.NotEqual(page[0].ResourceId, page[1].ResourceId);
        }
        var final = await moves;
        Assert.Equal([final[1], final[0]], await repository.ListAsync(0, 3));
    }

    [Fact]
    public async Task CatalogWarmPagesAllocateLessThanOneCatalogCopyPerRead()
    {
        var content = new InMemoryContentStore();
        var repository = new InMemoryDocumentRepository(content);
        const int documents = 64, repetitions = 128;
        for (var i = 0; i < documents; i++)
            Assert.True((await repository.CreateAsync(await SeedAsync(content, $"/{i:D2}.docx"))).Created);
        var anchor = Assert.Single(await repository.ListAsync(documents - 2, 1));
        var after = new DocumentCatalogKey(anchor.PathKey, anchor.ResourceId);
        var last = Assert.Single(await repository.ListAfterAsync(after, 1));
        Assert.Equal("/63.docx", last.Path);
        var before = GC.GetAllocatedBytesForCurrentThread();
        var read = 0;
        for (var i = 0; i < repetitions; i++)
        {
            read += (await repository.ListAsync(documents - 1, 1)).Count;
            read += (await repository.ListAfterAsync(after, 1)).Count;
        }
        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.Equal(2 * repetitions, read);
        // Even a single array of references per pair of calls would exceed this bound.
        Assert.InRange(allocated, 0, repetitions * documents * IntPtr.Size - 1);
    }

    [Fact]
    public async Task CatalogValidatesBoundsAndCancellationBeforeReadingOrMoving()
    {
        var (repository, _, _) = await RepositoryAsync();
        var head = Assert.Single(await repository.ListAsync(0, 1));
        await Assert.ThrowsAsync<ArgumentOutOfRangeException>(async () => await repository.ListAsync(-1, 1));
        await Assert.ThrowsAsync<ArgumentOutOfRangeException>(async () => await repository.ListAfterAsync(null, 0));
        var cancelled = new CancellationToken(canceled: true);
        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () => await repository.ListAsync(0, 1, cancelled));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () => await repository.ListAfterAsync(null, 1, cancelled));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () => await repository.ChangePathAsync(Rename(head, "/other.docx"), cancelled));
        Assert.Equal(head, Assert.Single(await repository.ListAsync(0, 1)));
    }

    private static DocumentPathCommand Rename(DocumentHead head, string path) =>
        new(head.ResourceId, Admission(head), path, StorageIds.PathKey(path), ImmutableDictionary<string, string>.Empty);
}
