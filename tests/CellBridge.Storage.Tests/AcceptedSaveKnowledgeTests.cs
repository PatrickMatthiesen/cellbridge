using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.Storage.Tests;

public sealed class AcceptedSaveKnowledgeTests
{
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task PublicationAndRecoveryReturnCommittedKnowledgeWithoutReadingThePartition(bool loseAcknowledgement, bool cancel)
    {
        var provider = StorageTestDocuments.Memory();
        var (head, request, before) = await PrepareSaveAsync(provider);
        using var cancellation = new CancellationTokenSource();
        var repository = new SaveRepository(provider.Documents);
        if (loseAcknowledgement)
        {
            repository.AfterPublish = () =>
            {
                if (cancel)
                {
                    cancellation.Cancel();
                    cancellation.Token.ThrowIfCancellationRequested();
                }
                throw new StorageUnavailableException("Lost publication acknowledgement.");
            };
        }
        var service = new CellBridgeDocumentService(new(repository, provider.Content, provider.Limits));
        var notifications = new List<OfficeFilePublication>();
        service.FilePublished += notifications.Add;

        var saved = await SaveAsync(service, head, request, cancellation.Token);

        var committed = (await provider.Documents.ReadPartitionAsync(head.ResourceId, new(0)))!.Partition;
        Assert.True(committed.Knowledge > before.Knowledge + 1);
        Assert.NotEqual(committed.StorageIndexSerial!.Value, committed.Knowledge);
        var accepted = Assert.Single(saved.AcceptedSaves);
        Assert.Equal(committed.Knowledge, accepted.FileKnowledge);
        Assert.Equal(loseAcknowledgement, accepted.IsReplay);
        Assert.Equal(cancel, saved.IsCancelled);
        Assert.Equal(0, repository.PartitionReads);
        var publication = Assert.Single(notifications);
        Assert.Equal(accepted.ContentVersion, publication.ContentVersion);
        Assert.Equal(accepted.Package.RevisionNumber, publication.RevisionNumber);

        var replay = await SaveAsync(service, head, request);

        Assert.Single(notifications);
        Assert.Equal(accepted with { IsReplay = true }, Assert.Single(replay.AcceptedSaves));
        Assert.Equal(0, repository.PartitionReads);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ConcurrentDuplicateGetsKnowledgeFromTheCommittedRoot(bool loseAcknowledgement)
    {
        var provider = StorageTestDocuments.Memory();
        var (head, request, _) = await PrepareSaveAsync(provider);
        var winnerService = new CellBridgeDocumentService(provider);
        var repository = new SaveRepository(provider.Documents)
        {
            BeforePublish = async () =>
            {
                var won = await SaveAsync(winnerService, head, request);
                Assert.False(Assert.Single(won.AcceptedSaves).IsReplay);
            },
        };
        if (loseAcknowledgement)
            repository.AfterPublish = () => throw new StorageUnavailableException("Lost replay acknowledgement.");
        var service = new CellBridgeDocumentService(new(repository, provider.Content, provider.Limits));
        var notifications = new List<OfficeFilePublication>();
        winnerService.FilePublished += notifications.Add;
        service.FilePublished += _ => Assert.Fail("Only the committed root should generate a refresh hint.");

        var replay = await SaveAsync(service, head, request);

        var committed = (await provider.Documents.ReadPartitionAsync(head.ResourceId, new(0)))!.Partition;
        var accepted = Assert.Single(replay.AcceptedSaves);
        Assert.True(accepted.IsReplay);
        Assert.Equal(accepted.ContentVersion, Assert.Single(notifications).ContentVersion);
        Assert.Equal(committed.StorageIndex, accepted.Package.Root.StorageIndex);
        Assert.Equal(committed.Knowledge, accepted.FileKnowledge);
        Assert.Equal(loseAcknowledgement ? 1 : 0, repository.PartitionReads);
    }

    [Fact]
    public async Task RecoveryRejectsAnUnavailablePartitionWhenTheReceiptIsStillCurrent()
    {
        var provider = StorageTestDocuments.Memory();
        var (head, request, _) = await PrepareSaveAsync(provider);
        var winner = new CellBridgeDocumentService(provider);
        var repository = new SaveRepository(provider.Documents)
        {
            BeforePublish = async () => { await SaveAsync(winner, head, request); },
            AfterPublish = () => throw new StorageUnavailableException("Lost replay acknowledgement."),
            MissingPartition = true,
        };
        var service = new CellBridgeDocumentService(new(repository, provider.Content, provider.Limits));

        await Assert.ThrowsAsync<StorageCorruptionException>(() => SaveAsync(service, head, request).AsTask());
        Assert.Equal(1, repository.PartitionReads);
    }

    private static async Task<(DocumentHead, FsshttpbCellRequest, PartitionHead)> PrepareSaveAsync(StorageProvider provider)
    {
        var service = new CellBridgeDocumentService(provider);
        var head = (await service.CreateAsync("/knowledge.docx", MinimalDocx.Create(), TestActor.Value))!;
        var before = (await provider.Documents.ReadPartitionAsync(head.ResourceId, new(0)))!.Partition;
        var request = await StorageTestDocuments.SaveRequestAsync(service, head, MinimalDocx.Create("Receipt knowledge"));
        var elements = request.DataElementPackage!.DataElements;
        var proposed = Assert.IsType<PutChangesSubRequestData>(Assert.Single(request.SubRequests).Data).StorageIndex;
        var index = Assert.Single(elements, element => element.DataElementExtendedGuid.Equals(proposed));
        // Give the storage index an earlier serial than the last admitted file element.
        elements.Remove(index);
        elements.Insert(0, index);
        return (head, request, before);
    }

    private static ValueTask<CellExecution> SaveAsync(CellBridgeDocumentService service, DocumentHead head,
        FsshttpbCellRequest request, CancellationToken ct = default) =>
        service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, request,
            new Dictionary<string, string>(), TestActor.Value, expectedPackage: null, ct,
            resolved: head, ownsPackage: false, expectedHostPackage: head.Package);

    private sealed class SaveRepository(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        internal Func<Task>? BeforePublish { get; init; }
        internal Action? AfterPublish { get; set; }
        internal bool MissingPartition { get; init; }
        internal int PartitionReads { get; private set; }

        public override async ValueTask<PublicationResult> PublishAsync(PreparedDocumentPublication publication, CancellationToken ct = default)
        {
            if (BeforePublish is not null) await BeforePublish();
            var result = await Inner.PublishAsync(publication, ct);
            AfterPublish?.Invoke();
            return result;
        }

        public override ValueTask<PartitionRead?> ReadPartitionAsync(Guid id, PartitionReadRequest request, CancellationToken ct = default)
        {
            PartitionReads++;
            if (MissingPartition) return ValueTask.FromResult<PartitionRead?>(null);
            return Inner.ReadPartitionAsync(id, request, ct);
        }
    }
}
