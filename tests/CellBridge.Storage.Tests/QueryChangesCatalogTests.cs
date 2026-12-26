using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.Storage.Tests;

public sealed class QueryChangesCatalogTests
{
    [Fact]
    public async Task UnsupportedControlsSkipCatalogMappingAndBindingEnumerationWhilePreservingChecks()
    {
        var baseProvider = TestStorage.Memory();
        var setup = new CellBridgeDocumentService(baseProvider);
        var document = (await setup.CreateAsync("/query-unsupported.docx", MinimalDocx.Create(), TestActor.Value))!;
        var repository = new InspectingRepository(baseProvider.Documents);
        var content = new CountingContent(baseProvider.Content);
        var service = new CellBridgeDocumentService(new StorageProvider(repository, content, baseProvider.Limits));

        var unsupported = Query(new QueryChangesSubRequestData
        {
            IncludeStorageManifest = true,
            IncludeCellChanges = true,
            Waterline = 1,
            CellId = new(new(1, Guid.NewGuid()), new(2, Guid.NewGuid())),
        });
        var rejected = (await service.ExecuteAsync(document.ResourceId, DocumentPartitionKind.FileContents,
            unsupported, new Dictionary<string, string>(), TestActor.Value)).Response;
        var subResponse = Assert.Single(rejected.SubResponses);

        Assert.True(subResponse.Status);
        Assert.Equal((ulong)CellErrorCode.RequestNotSupported, subResponse.Error!.ErrorCode);
        var readRequest = Assert.Single(repository.PartitionReads);
        Assert.False(readRequest.IncludeCatalog);
        Assert.False(readRequest.IncludeBindings);
        Assert.False(readRequest.IncludeMappings);
        Assert.Equal(0, content.Reads);

        var missingRevision = Query(new QueryChangesSubRequestData
        {
            Waterline = 1,
            Version = new(99, 0, []),
        });
        var missing = (await service.ExecuteAsync(document.ResourceId, DocumentPartitionKind.FileContents,
            missingRevision, new Dictionary<string, string>(), TestActor.Value)).Response;
        Assert.Equal((ulong)CellErrorCode.RevisionIDNotFound, Assert.Single(missing.SubResponses).Error!.ErrorCode);

        await TestStorage.SetPermissionsAsync(baseProvider, document.ResourceId,
            document.Security with { Owner = "other-owner" });
        var denied = (await service.ExecuteAsync(document.ResourceId, DocumentPartitionKind.FileContents,
            unsupported, new Dictionary<string, string>(), TestActor.Value)).Response;
        Assert.Equal(CellBridgeAuthorization.AccessDeniedHResult, Assert.Single(denied.SubResponses).Error!.ErrorCode);
    }

    [Fact]
    public async Task WarmKnowledgeQueryReturnsEmptyPackageWithExactKnowledgeAndSkipsPayloadReads()
    {
        var baseProvider = TestStorage.Memory();
        var setup = new CellBridgeDocumentService(baseProvider);
        var document = (await setup.CreateAsync("/query-warm.docx", MinimalDocx.Create(), TestActor.Value))!;

        var full = (await setup.ExecuteAsync(document.ResourceId, DocumentPartitionKind.FileContents,
            Query(new QueryChangesSubRequestData { IncludeStorageManifest = true, IncludeCellChanges = true }),
            new Dictionary<string, string>(), TestActor.Value)).Response;
        var fullData = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(full.SubResponses).Data);
        var knowledge = ClientKnowledge.Deserialize(new(fullData.KnowledgeBytes!));

        var content = new CountingContent(baseProvider.Content);
        var service = new CellBridgeDocumentService(new StorageProvider(baseProvider.Documents, content, baseProvider.Limits));
        var warm = (await service.ExecuteAsync(document.ResourceId, DocumentPartitionKind.FileContents,
            Query(new QueryChangesSubRequestData
            {
                IncludeStorageManifest = true,
                IncludeCellChanges = true,
                Knowledge = knowledge,
                RoundKnowledgeToWholeCellChanges = true,
            }), new Dictionary<string, string>(), TestActor.Value)).Response;

        var warmSub = Assert.Single(warm.SubResponses);
        Assert.False(warmSub.Status, warmSub.Error?.ErrorMessage);
        var warmData = Assert.IsType<QueryChangesSubResponseData>(warmSub.Data);
        Assert.False(warmData.PartialResult);
        Assert.Equal(fullData.StorageIndexExtendedGuid, warmData.StorageIndexExtendedGuid);
        Assert.Equal(fullData.Waterline, warmData.Waterline);
        Assert.Equal(fullData.KnowledgeBytes, warmData.KnowledgeBytes);
        Assert.Empty(warm.DataElementPackage!.DataElements);
        Assert.Equal(1, content.Reads); // Storage manifest scope check only; no other element payloads.
    }

    [Fact]
    public async Task ScopedQueryUsesCoherentPartitionMappingsWithoutExtraFindMappingLookups()
    {
        var baseProvider = TestStorage.Memory();
        var setup = new CellBridgeDocumentService(baseProvider);
        var bytes = MinimalDocx.Create("scoped catalog query");
        var document = (await setup.CreateAsync("/query-scoped.docx", bytes, TestActor.Value))!;
        var fileCell = new CellId(
            StorageIds.Restore(document.Package.Root.Cell.LongId),
            StorageIds.Restore(document.Package.Root.Cell.ShortId));

        var repository = new InspectingRepository(baseProvider.Documents);
        var service = new CellBridgeDocumentService(new StorageProvider(repository, baseProvider.Content, baseProvider.Limits));
        var response = (await service.ExecuteAsync(document.ResourceId, DocumentPartitionKind.FileContents,
            Query(new QueryChangesSubRequestData
            {
                IncludeStorageManifest = true,
                IncludeCellChanges = true,
                CellId = fileCell,
            }), new Dictionary<string, string>(), TestActor.Value)).Response;

        var subResponse = Assert.Single(response.SubResponses);
        Assert.False(subResponse.Status, subResponse.Error?.ErrorMessage);
        var data = Assert.IsType<QueryChangesSubResponseData>(subResponse.Data);
        Assert.Equal(0UL, data.Waterline);
        Assert.Equal(0, repository.FindMappingCalls);
        Assert.Equal(bytes, PartitionGraphSnapshot.Create(
            response.DataElementPackage!.DataElements, data.StorageIndexExtendedGuid).Materialize());
    }

    [Fact]
    public void SelectionPreservesAmbiguityFilteringAndPartialProgress()
    {
        var guid = Guid.NewGuid();
        var shared = new SerialNumber(guid, 1);
        var mapped = new SerialNumber(guid, 2);
        var indexId = new ExGuid(5, guid);
        var cell = new CellId(new(10, guid), new(11, guid));
        var elements = new[]
        {
            new DataElement(DataElementType.StorageManifestDataElementData, new(1, guid), shared) { Data = [1] },
            new DataElement(DataElementType.ObjectDataBLOBDataElementData, new(2, guid), shared) { Data = [2] },
            new DataElement(DataElementType.ObjectDataBLOBDataElementData, new(3, guid), mapped) { Data = [3] },
            new DataElement(DataElementType.ObjectDataBLOBDataElementData, new(4, guid), new(guid, 4)) { Data = [4] },
            new DataElement(DataElementType.StorageIndexDataElementData, indexId, new(guid, 5)) { Data = [5] },
        };
        var mappingSerials = new Dictionary<ExGuid, IReadOnlyList<SerialNumber>>
        {
            [indexId] = [mapped],
        };
        var allKnown = ClientKnowledge.Deserialize(new(BinaryKnowledgeBuilder.FromElements(
            elements, ExGuid.Null, 0, mappingSerials: [mapped])));

        var aliased = FileQueryResponseBuilder.Select(elements, indexId, cell, 5,
            new QueryChangesSubRequestData
            {
                IncludeStorageManifest = true,
                IncludeCellChanges = true,
                Knowledge = allKnown,
            }, mappingSerials);

        Assert.Null(aliased.Error);
        Assert.Equal(new HashSet<ExGuid> { elements[0].DataElementExtendedGuid, elements[1].DataElementExtendedGuid, elements[2].DataElementExtendedGuid },
            aliased.PayloadIds);
        Assert.Equal(5UL, aliased.Data.Waterline);

        var distinct = new[]
        {
            new DataElement(DataElementType.StorageManifestDataElementData, new(1, guid), new(guid, 1)) { Data = [1] },
            new DataElement(DataElementType.ObjectDataBLOBDataElementData, new(2, guid), new(guid, 2)) { Data = [2, 3] },
            new DataElement(DataElementType.StorageIndexDataElementData, indexId, new(guid, 3)) { Data = [4] },
        };
        var filtered = FileQueryResponseBuilder.Select(distinct, indexId, cell, 3,
            new QueryChangesSubRequestData
            {
                IncludeStorageManifest = false,
                IncludeCellChanges = true,
                IncludeFilteredOutDataElementsInKnowledge = false,
            });
        Assert.Equal(0UL, filtered.Data.Waterline);
        Assert.DoesNotContain(distinct[0].DataElementExtendedGuid, filtered.PayloadIds);
        Assert.False(ClientKnowledge.Deserialize(new(filtered.Data.KnowledgeBytes!)).Contains(distinct[0].SerialNumber));

        var partial = FileQueryResponseBuilder.Select(distinct, indexId, cell, 3,
            new QueryChangesSubRequestData
            {
                IncludeStorageManifest = true,
                IncludeCellChanges = true,
                MaxDataElements = 1,
            });
        Assert.Null(partial.Error);
        Assert.True(partial.Data.PartialResult);
        Assert.True(partial.Data.StorageIndexExtendedGuid.IsNull);
        Assert.Single(partial.PayloadIds);
    }

    private static FsshttpbCellRequest Query(QueryChangesSubRequestData data) => new()
    {
        SubRequests = { new(RequestTypes.QueryChanges) { RequestId = 1, Data = data } },
    };

    private sealed class CountingContent(IContentStore inner) : IContentStore
    {
        public int Reads { get; private set; }
        public bool Durable => inner.Durable;
        public bool Shared => inner.Shared;
        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default) =>
            inner.WriteAsync(source, cancellationToken);
        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default)
        {
            Reads++;
            return inner.OpenReadAsync(handle, cancellationToken);
        }
    }

    private sealed class InspectingRepository(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        public List<PartitionReadRequest> PartitionReads { get; } = [];
        public int FindMappingCalls { get; private set; }

        public override ValueTask<PartitionRead?> ReadPartitionAsync(Guid id, PartitionReadRequest request,
            CancellationToken ct = default)
        {
            PartitionReads.Add(request);
            return Inner.ReadPartitionAsync(id, request, ct);
        }

        public override ValueTask<IndexedStorageMapping?> FindMappingAsync(IndexedGraphScope scope, ExtendedId storageIndex,
            IndexedMappingKey key, CancellationToken ct = default)
        {
            FindMappingCalls++;
            return Inner.FindMappingAsync(scope, storageIndex, key, ct);
        }
    }
}
