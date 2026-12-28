using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using CellBridge.Tests;

namespace CellBridge.Storage.Tests;

public sealed class RevisionRetentionReadTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task FullHistoryRetriesWhenRetentionPrunesBetweenPages(bool keepPruning)
    {
        const int retainedCount = 257;
        var provider = StorageTestDocuments.Memory(limits: new() { RetainLatestRevisions = retainedCount });
        var writer = new CellBridgeDocumentService(provider);
        var head = (await writer.CreateAsync("/retention-history.docx", MinimalDocx.Create(), TestActor.Value))!;
        for (var revision = 2; revision <= retainedCount; revision++)
            head = await RevisionHistoryTests.Save(writer, head, $"revision {revision}");
        var repository = new BeforeHistoryContinuation(provider.Documents, async () =>
        {
            head = await RevisionHistoryTests.Save(writer, head, $"revision {head.LatestRevisionNumber + 1}");
        }, keepPruning);
        var reader = new CellBridgeDocumentService(new(repository, provider.Content, provider.Limits));

        if (keepPruning)
        {
            var failure = await Assert.ThrowsAsync<InvalidOperationException>(() =>
                reader.ListRevisionsAsync(head.ResourceId, TestActor.Value).AsTask());
            Assert.Equal("The document revision history changed while it was being read.", failure.Message);
            Assert.Equal(8, repository.Reads);
        }
        else
        {
            var history = await reader.ListRevisionsAsync(head.ResourceId, TestActor.Value);
            Assert.Equal(Enumerable.Range(2, retainedCount).Reverse().Select(number => (ulong)number),
                history.Select(revision => revision.RevisionNumber));
            Assert.Equal(4, repository.Reads);
        }
    }

    [Fact]
    public async Task DownloadReturnsSelectedBytesWhenASaveExpiresTheRevision()
    {
        var provider = StorageTestDocuments.Memory(limits: new() { RetainLatestRevisions = 1 });
        var writer = new CellBridgeDocumentService(provider);
        var initial = (await writer.CreateAsync("/retention-download.docx", MinimalDocx.Create(), TestActor.Value))!;
        var saved = await RevisionHistoryTests.Save(writer, initial, "selected revision");
        var expectedBytes = await StorageTestDocuments.PackageAsync(provider, saved.Package);
        var repository = new AfterRevisionSelection(provider.Documents,
            () => RevisionHistoryTests.Save(writer, saved, "replacement revision"));
        var reader = new CellBridgeDocumentService(new(repository, provider.Content, provider.Limits));
        var identity = new DocumentIdentity.Resource(saved.ResourceId);

        await using var download = await reader.OpenDocumentAsync(identity, saved.LatestRevisionNumber, TestActor.Value);
        Assert.Null(await provider.Documents.ReadPackageIndexAsync(saved.ResourceId, saved.LifecycleGeneration, saved.Package.PackageDigest));
        var stream = Assert.IsType<ChunkMapStream>(download.Content);
        Assert.Equal(saved.Package.ZipIndexSha256, Assert.IsType<ValidatedZipIndex>(stream.ZipIndex).ComputeDigest());
        using var buffer = new MemoryStream();
        await download.Content.CopyToAsync(buffer);

        Assert.Equal(expectedBytes, buffer.ToArray());
        var missing = await Assert.ThrowsAsync<KeyNotFoundException>(() =>
            writer.OpenDocumentAsync(identity, saved.LatestRevisionNumber, TestActor.Value).AsTask());
        Assert.Equal("The requested version does not exist.", missing.Message);
    }

    [Fact]
    public async Task MissingIndexOnARetainedRevisionStillFails()
    {
        var provider = StorageTestDocuments.Memory(limits: new() { RetainLatestRevisions = 1 });
        var head = (await new CellBridgeDocumentService(provider)
            .CreateAsync("/retained.docx", MinimalDocx.Create(), TestActor.Value))!;
        var reader = new CellBridgeDocumentService(new(new MissingIndex(provider.Documents), provider.Content, provider.Limits));
        await Assert.ThrowsAsync<StorageCorruptionException>(() =>
            reader.OpenDocumentAsync(new DocumentIdentity.Resource(head.ResourceId), head.LatestRevisionNumber, TestActor.Value).AsTask());
    }

    private sealed class MissingIndex(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        public override ValueTask<ValidatedZipIndex?> ReadPackageIndexAsync(Guid id, long lifecycleGeneration, string packageDigest,
            CancellationToken ct = default) => ValueTask.FromResult<ValidatedZipIndex?>(null);
    }

    [Fact]
    public async Task ConcurrentRestoreReplaysWhenTheWinningRestoreExpiresTheSource()
    {
        var provider = StorageTestDocuments.Memory(limits: new() { RetainLatestRevisions = 1 });
        var writer = new CellBridgeDocumentService(provider);
        var initial = (await writer.CreateAsync("/retention-restore.docx", MinimalDocx.Create(), TestActor.Value))!;
        var source = await RevisionHistoryTests.Save(writer, initial, "restore source");
        var id = source.ResourceId;
        var revision = source.LatestRevisionNumber;
        const string operationKey = "concurrent-restore";
        RestoreRevisionResult? accepted = null;
        var repository = new AfterFirstReceiptMiss(provider.Documents, async () =>
        {
            accepted = await writer.RestoreRevisionAsync(id, revision, revision, operationKey, TestActor.Value);
        });
        var retryingWriter = new CellBridgeDocumentService(new(repository, provider.Content, provider.Limits));

        var replay = await retryingWriter.RestoreRevisionAsync(id, revision, revision, operationKey, TestActor.Value);

        var committed = Assert.IsType<RestoreRevisionResult>(accepted);
        Assert.False(committed.IsReplay);
        Assert.True(replay.IsReplay);
        Assert.Equal(revision + 1, replay.Revision.RevisionNumber);
        Assert.Equal(committed.Revision.Package, replay.Revision.Package);
        var retained = Assert.Single(await writer.ListRevisionsAsync(id, TestActor.Value));
        Assert.Equal(replay.Revision.RevisionNumber, retained.RevisionNumber);
    }

    private sealed class BeforeHistoryContinuation(IDocumentRepository inner, Func<Task> prune, bool keepPruning) : RepositoryTestProxy(inner)
    {
        public int Reads { get; private set; }

        public override async ValueTask<DocumentRevisionPage?> ReadRevisionsAsync(Guid id, int offset, int limit,
            ulong? beforeRevision = null, CancellationToken ct = default)
        {
            Reads++;
            if (beforeRevision.HasValue && (Reads == 2 || keepPruning)) await prune();
            return await base.ReadRevisionsAsync(id, offset, limit, beforeRevision, ct);
        }
    }

    private sealed class AfterFirstReceiptMiss(IDocumentRepository inner, Func<Task> afterMiss) : RepositoryTestProxy(inner)
    {
        private bool invoked;

        public override async ValueTask<SaveReceiptRead?> ReadReceiptAsync(Guid id, SaveOperationIdentity operation, CancellationToken ct = default)
        {
            var read = await base.ReadReceiptAsync(id, operation, ct);
            if (read is { Receipt: null } && !invoked)
            {
                invoked = true;
                await afterMiss();
            }
            return read;
        }
    }

    private sealed class AfterRevisionSelection(IDocumentRepository inner, Func<Task> afterSelection) : RepositoryTestProxy(inner)
    {
        public override async ValueTask<DocumentRevisionSelection?> ReadRevisionAsync(Guid id, ulong number, CancellationToken ct = default)
        {
            var selection = await base.ReadRevisionAsync(id, number, ct);
            if (selection?.Revision is not null)
                await afterSelection();
            return selection;
        }
    }
}
