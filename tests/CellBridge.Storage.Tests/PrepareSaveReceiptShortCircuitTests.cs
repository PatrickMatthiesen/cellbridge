using System.Collections.Immutable;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.Storage.Tests;

public sealed class PrepareSaveReceiptShortCircuitTests
{
    [Fact]
    public async Task ReceiptPreparationReturnsCurrentHeadsAndReplaysStoredAcknowledgement()
    {
        var provider = StorageTestDocuments.Memory();
        var (head, request) = await AcceptSaveAsync(provider);
        var id = head.ResourceId;
        var operation = IndexedPartitionSavePreparer.Identify(
            head.LifecycleGeneration, 0, Assert.Single(request.SubRequests), request.DataElementPackage!).Operation;
        var receipt = Assert.IsType<DocumentOperationReceipt>((await provider.Documents.ReadReceiptAsync(id, operation))?.Receipt);
        var current = Assert.IsType<PartitionRead>(await provider.Documents.ReadPartitionAsync(id, new(0) { IncludeMappings = true }));
        var preparationRequest = new SavePreparationRequest(0, operation, current.Mappings.Select(mapping => mapping.Key).ToImmutableArray())
        {
            IncludeCatalog = true,
            IncludeBindings = true,
            Graph = new([], []),
        };
        var full = Assert.IsType<SavePreparationRead>(await provider.Documents.PrepareSaveAsync(id,
            preparationRequest with { Operation = operation with { OperationKey = "unpublished" } }));
        Assert.Null(full.Receipt);
        Assert.NotEmpty(full.Partition.Elements);
        Assert.NotEmpty(full.Partition.Bindings);
        Assert.NotEmpty(full.Partition.Mappings);
        Assert.NotEmpty(full.PreparedMappingKeys);
        Assert.NotNull(full.Graph);
        Assert.NotNull(full.CurrentZipIndex);

        var preparation = Assert.IsType<SavePreparationRead>(await provider.Documents.PrepareSaveAsync(id, preparationRequest));

        Assert.Equal(head, preparation.Control.Head);
        Assert.Equal(full.Control.Coordination, preparation.Control.Coordination);
        Assert.Equal(full.Control.Editors.AsEnumerable(), preparation.Control.Editors.AsEnumerable());
        Assert.Equal(full.Control.Partitions.AsEnumerable(), preparation.Control.Partitions.AsEnumerable());
        Assert.Equal(head, preparation.Partition.Current);
        Assert.Equal(current.Partition, preparation.Partition.Partition);
        Assert.Equal(full.ReplayPosition, preparation.ReplayPosition);
        Assert.Equal(receipt, preparation.Receipt);
        Assert.Empty(preparation.Partition.Elements);
        Assert.Empty(preparation.Partition.Revisions);
        Assert.Empty(preparation.Partition.Bindings);
        Assert.Empty(preparation.Partition.Mappings);
        Assert.Empty(preparation.PreparedMappingKeys);
        Assert.Null(preparation.Graph);
        Assert.Null(preparation.CurrentZipIndex);
        Assert.Null(await provider.Documents.PrepareSaveAsync(id, preparationRequest with { PartitionKind = int.MaxValue }));

        var acknowledgement = await provider.Content.ReadVerifiedAsync(
            Assert.IsType<ContentHandle>(receipt.Response), provider.Limits.MaxObjectBytes);
        var repository = new ReplayRepository(provider.Documents);
        var replay = await ReplayAsync(provider, repository, id, request);

        Assert.True(Assert.Single(replay.AcceptedSaves).IsReplay);
        Assert.Equal(acknowledgement, replay.Response.ToByteArray());
        Assert.Equal(2, repository.ReceiptReads);
    }

    [Fact]
    public async Task ReceiptReplayRejectsWriteAccessRevokedAfterPreparation()
    {
        var provider = StorageTestDocuments.Memory();
        var (head, request) = await AcceptSaveAsync(provider);
        var repository = new ReplayRepository(provider.Documents)
        {
            BeforeFirstReceiptRead = () => TestStorage.SetPermissionsAsync(provider, head.ResourceId, head.Security with
            {
                Owner = "tests:other",
                Grants = head.Security.Grants.SetItem(TestActor.Value.Identity.Subject, DocumentAccess.Read),
            }),
        };

        var replay = await ReplayAsync(provider, repository, head.ResourceId, request);

        Assert.Empty(replay.AcceptedSaves);
        Assert.Equal(CellBridgeAuthorization.AccessDeniedHResult, Assert.Single(replay.Response.SubResponses).Error!.ErrorCode);
        Assert.Equal(1, repository.ReceiptReads);
    }

    [Fact]
    public async Task ReceiptReplayRejectsLifecycleChangeAfterPreparation()
    {
        var provider = StorageTestDocuments.Memory();
        var (head, request) = await AcceptSaveAsync(provider);
        var repository = new ReplayRepository(provider.Documents) { ChangeLifecycleOnReceiptRead = true };

        var replay = await ReplayAsync(provider, repository, head.ResourceId, request);

        Assert.Empty(replay.AcceptedSaves);
        Assert.Equal((ulong)CellErrorCode.CoherencyFailure, Assert.Single(replay.Response.SubResponses).Error!.ErrorCode);
        Assert.Equal(1, repository.ReceiptReads);
    }

    private static async Task<(DocumentHead Head, FsshttpbCellRequest Request)> AcceptSaveAsync(StorageProvider provider)
    {
        var service = new CellBridgeDocumentService(provider);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/receipt.docx", MinimalDocx.Create(), TestActor.Value));
        var request = await StorageTestDocuments.SaveRequestAsync(service, head, MinimalDocx.Create("Accepted edit"));
        var accepted = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, request,
            new Dictionary<string, string>(), TestActor.Value);
        Assert.False(Assert.Single(accepted.AcceptedSaves).IsReplay);
        return (accepted.State, request);
    }

    private static ValueTask<CellExecution> ReplayAsync(StorageProvider provider, ReplayRepository repository, Guid id, FsshttpbCellRequest request) =>
        new CellBridgeDocumentService(new(repository, provider.Content, provider.Limits)).ExecuteAsync(
            id, DocumentPartitionKind.FileContents, request, new Dictionary<string, string>(), TestActor.Value);

    private sealed class ReplayRepository(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        internal Func<Task>? BeforeFirstReceiptRead { get; init; }
        internal bool ChangeLifecycleOnReceiptRead { get; init; }
        internal int ReceiptReads { get; private set; }

        public override async ValueTask<SaveReceiptRead?> ReadReceiptAsync(Guid id, SaveOperationIdentity operation, CancellationToken ct = default)
        {
            ReceiptReads++;
            if (ReceiptReads == 1 && BeforeFirstReceiptRead is { } beforeRead) await beforeRead();
            var read = await base.ReadReceiptAsync(id, operation, ct);
            return ChangeLifecycleOnReceiptRead && read is not null
                ? read with { Current = read.Current with { LifecycleGeneration = read.Current.LifecycleGeneration + 1 } }
                : read;
        }

        public override ValueTask<PublicationResult> PublishAsync(PreparedDocumentPublication publication, CancellationToken ct = default) =>
            throw new InvalidOperationException("An accepted save replay must not publish.");
    }
}
