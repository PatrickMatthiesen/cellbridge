using System.Collections.Immutable;
using System.Data.Common;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;
using CellBridge.Tests;
using CellBridge.TestFixtures;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;

namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
public class RepeatedQueryTests
{
    [PostgreSqlFact]
    public Task ScopedPagesBatchSelectedGroupMetadata() => RepositoryTestDatabase.WithDatabase(new(), async source =>
    {
        var fixture = new GraphFixture(MinimalDocx.Create("batched file scope"), blob: true);
        var extraGroups = Enumerable.Range(100, 8).Select(i =>
        {
            var group = GraphFixture.Id((uint)i);
            return StorageManifestBuilder.BuildObjectGroupDataElement(group, new(group.Guid, group.Value),
                GraphFixture.Id((uint)i + 100), 512, new byte[512]);
        }).ToArray();
        var emptyGroup = GraphFixture.Id(108);
        fixture.Elements.Add(GraphFixture.Element(DataElementType.ObjectGroupDataElementData, emptyGroup, writer =>
        {
            new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.ObjectGroupDeclarations, 0).Serialize(writer);
            new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.ObjectGroupDeclarations).Serialize(writer);
            new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.ObjectGroupData, 0).Serialize(writer);
            new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.ObjectGroupData).Serialize(writer);
        }));
        fixture.Elements.AddRange(extraGroups);
        var revision = fixture.Elements.Single(element => element.DataElementExtendedGuid.Equals(fixture.RevisionElement));
        var revisionData = new BinaryWriterEx();
        revisionData.WriteBytes(revision.Data!);
        foreach (var group in extraGroups.Select(element => element.DataElementExtendedGuid).Append(emptyGroup))
            GraphFixture.Record(revisionData, StreamObjectTypeHeaderStart.RevisionManifestObjectGroupReferences, group.Serialize);
        revision.Data = revisionData.ToArray();

        var content = new PostgreSqlContentStore(source);
        var setup = new CellBridgeDocumentService(new(new PostgreSqlStateStore(source), content));
        var original = (await setup.CreateAsync("/batched-file-scope.docx", MinimalDocx.Create(), TestActor.Value))!;
        var save = new FsshttpbCellRequest { DataElementPackage = new(), SubRequests = { Save(fixture) } };
        save.DataElementPackage.DataElements.AddRange(fixture.Elements);
        StorageTests.Rebase(save, await StorageTestDocuments.GraphAsync(setup, original));
        var saved = await setup.ExecuteAsync(original.ResourceId, DocumentPartitionKind.FileContents, save,
            new Dictionary<string, string>(), TestActor.Value);
        var saveResponse = Assert.Single(saved.Response.SubResponses);
        Assert.False(saveResponse.Status, saveResponse.Error?.ErrorMessage);

        var commands = new ScopedQueryCommands();
        var options = new DbContextOptionsBuilder<CellBridgeDbContext>().UseNpgsql(source).AddInterceptors(commands).Options;
        var repository = new PostgreSqlStateStore(options);
        var service = new CellBridgeDocumentService(new(repository, content));
        var pages = new List<(int Commands, int GraphCommands)>();
        var elements = new Dictionary<ExGuid, DataElement>();
        ClientKnowledge? knowledge = null;
        ExGuid? selectedIndex = null;
        for (int page = 0; page < 8; page++)
        {
            commands.Sql.Clear();
            var response = (await service.ExecuteAsync(original.ResourceId, DocumentPartitionKind.FileContents,
                Query(1, knowledge, maximum: 2048, cell: fixture.Cell), new Dictionary<string, string>(), TestActor.Value)).Response;
            var subResponse = Assert.Single(response.SubResponses);
            Assert.False(subResponse.Status, subResponse.Error?.ErrorMessage);
            var data = Assert.IsType<QueryChangesSubResponseData>(subResponse.Data);
            Assert.Equal(0UL, data.Waterline);
            foreach (var element in response.DataElementPackage!.DataElements)
                Assert.True(elements.TryAdd(element.DataElementExtendedGuid, element));
            pages.Add((commands.Sql.Count, commands.Sql.Count(sql => sql.Contains("cellbridge_repository_graph", StringComparison.Ordinal))));
            if (!data.PartialResult)
            {
                selectedIndex = data.StorageIndexExtendedGuid;
                break;
            }
            Assert.True(data.StorageIndexExtendedGuid.IsNull);
            knowledge = ClientKnowledge.Deserialize(new(data.KnowledgeBytes!));
        }

        Assert.True(pages.Count > 1);
        Assert.Equal(StorageIds.Restore(saved.State.Package.Root.StorageIndex), selectedIndex);
        var full = await StorageTestDocuments.GraphAsync(setup, saved.State);
        var expected = GenericPartitionGraphSnapshot.Create(full.Elements, full.StorageIndex).GetRequiredElements(fixture.Cell);
        Assert.Equal(expected.ToHashSet(), elements.Keys.ToHashSet());
        Assert.All(full.Elements.Where(element => elements.ContainsKey(element.DataElementExtendedGuid)), element =>
            Assert.Equal(element.Data, elements[element.DataElementExtendedGuid].Data));
        // The scoped index still maps unrelated cells, whose wrappers a client may already hold.
        Assert.Equal(fixture.Bytes, PartitionGraphSnapshot.Create(full.Elements.Select(element =>
            elements.GetValueOrDefault(element.DataElementExtendedGuid, element)), selectedIndex!).Materialize());
        Assert.Contains(fixture.Blob, elements.Keys);
        Assert.Contains(emptyGroup, elements.Keys);
        Assert.DoesNotContain(fixture.OtherGroup, elements.Keys);
        // Allow fewer round trips. The current graph budget covers two revisions,
        // one batch for the selected groups and one ancestor group.
        Assert.All(pages, page =>
        {
            Assert.InRange(page.Commands, 1, 14);
            Assert.InRange(page.GraphCommands, 1, 4);
        });

        var batchSource = (IIndexedGroupBatchSource)repository;
        var scope = new IndexedGraphScope(original.ResourceId, original.LifecycleGeneration, 0);
        var empty = StorageIds.Capture(emptyGroup);
        var missing = StorageIds.Capture(GraphFixture.Id(109));
        var blob = StorageIds.Capture(fixture.Blob);
        var groups = await batchSource.ReadGroupsAsync(scope, [empty, missing, blob, empty]);
        Assert.Equal(3, groups.Count);
        Assert.False(groups[empty].IsDefault);
        Assert.Empty(groups[empty]);
        Assert.True(groups[missing].IsDefault);
        Assert.True(groups[blob].IsDefault);
        var otherLifecycle = scope with { LifecycleGeneration = scope.LifecycleGeneration + 1 };
        Assert.True((await batchSource.ReadGroupsAsync(otherLifecycle, [empty]))[empty].IsDefault);
    });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task SelfContainedLegacyScopePreservesEarlierQueryAndSaveAcknowledgement(bool postgreSql)
    {
        await using var testProvider = ProtocolExecutionTestProvider.Create(postgreSql);
        var provider = testProvider.Provider;
        var service = new CellBridgeDocumentService(provider);
        var state = (await service.CreateAsync("/legacy-scope-" + Guid.NewGuid().ToString("N") + ".docx", MinimalDocx.Create(), TestActor.Value))!;
        var f = new GraphFixture(MinimalDocx.Create("after"));
        f.MakeSelfContainedWithUnmappedAncestor();
        var request = Query(1);
        request.DataElementPackage = new(); request.DataElementPackage.DataElements.AddRange(f.Elements);
        request.SubRequests.Add(Save(f));
        StorageTests.Rebase(request,await StorageTestDocuments.GraphAsync(service,state));
        request.SubRequests.Add(Query(3, cell: f.Cell).SubRequests[0]);
        var result = (await new CellBridgeDocumentService(provider).ExecuteAsync(state.ResourceId, DocumentPartitionKind.FileContents,
            request, new Dictionary<string, string>(), TestActor.Value)).Response;
        Assert.False(result.SubResponses[0].Status);
        Assert.False(result.SubResponses[1].Status);
        Assert.False(result.SubResponses[2].Status);
        var selected = Assert.IsType<QueryChangesSubResponseData>(result.SubResponses[2].Data).StorageIndexExtendedGuid;
        Assert.Equal(f.Bytes,PartitionGraphSnapshot.Create(result.DataElementPackage!.DataElements,selected).Materialize());
        Assert.NotEmpty(result.DataElementPackage!.DataElements);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task QueryChangesUsesMappingsFromItsPartitionRead(bool postgreSql)
    {
        await using var testProvider = ProtocolExecutionTestProvider.Create(postgreSql);
        var provider = testProvider.Provider;
        var state = await PublishGraph(provider);
        var partition = (await provider.Documents.ReadPartitionAsync(state.ResourceId, new(0)))!.Partition;
        var scope = new IndexedGraphScope(state.ResourceId, state.LifecycleGeneration, 0);
        var expected = await provider.Documents.ReadMappingsAsync(scope, partition.PublicationSequence);
        Assert.NotEmpty(expected);
        var old = (await provider.Documents.ReadPartitionAsync(state.ResourceId,
            new(0) { RevisionNumber = 1, IncludeMappings = true }))!;
        Assert.Equal((await provider.Documents.ReadMappingsAsync(scope, old.Partition.PublicationSequence)).ToHashSet(), old.Mappings.ToHashSet());
        var oldIndex = (await provider.Documents.ReadPartitionAsync(state.ResourceId,
            new(0) { StorageIndex = old.Partition.StorageIndex, IncludeMappings = true }))!;
        Assert.Equal((await provider.Documents.ReadMappingsAsync(scope, oldIndex.Partition.PublicationSequence)).ToHashSet(), oldIndex.Mappings.ToHashSet());

        var repository = new CoherentMappingReadRepository(provider.Documents);
        var queryProvider = new StorageProvider(repository, provider.Content, provider.Limits);
        var result = await new CellBridgeDocumentService(queryProvider).ExecuteAsync(state.ResourceId,
            DocumentPartitionKind.FileContents, Query(1), new Dictionary<string, string>(), TestActor.Value);

        Assert.False(Assert.Single(result.Response.SubResponses).Status);
        Assert.True(repository.SawMappingsRequest);
        Assert.Equal(expected.ToHashSet(), repository.Mappings.ToHashSet());
        Assert.All(repository.Mappings, mapping => Assert.Equal(scope, mapping.Scope));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task AggregateBudgetRejectsLaterCellWithoutDiscardingEarlierPayload(bool postgreSql)
    {
        await using var testProvider = ProtocolExecutionTestProvider.Create(postgreSql);
        var provider = testProvider.Provider;
        var state = await PublishGraph(provider);
        var f = new GraphFixture(MinimalDocx.Create("after"), blob: true);
        var service = new CellBridgeDocumentService(provider);
        var first = (await service.ExecuteAsync(state.ResourceId, DocumentPartitionKind.FileContents,
            Query(1, cell: f.Cell), new Dictionary<string, string>(), TestActor.Value)).Response;
        var second = (await service.ExecuteAsync(state.ResourceId, DocumentPartitionKind.FileContents,
            Query(2, cell: f.OtherCell), new Dictionary<string, string>(), TestActor.Value)).Response;
        var budget = first.DataElementPackage!.DataElements.Sum(e =>
        {
            var writer = new BinaryWriterEx(); e.Serialize(writer); return (long)writer.Length;
        });
        // Exercise response aggregation independently of the provider's graph storage limit.
        var combined = new FsshttpbResponse();
        var assembler = new QueryChangesResponseAssembler(combined, budget);
        assembler.Append(first);
        assembler.Append(second);
        Assert.False(combined.SubResponses[0].Status);
        Assert.True(combined.SubResponses[1].Status);
        Assert.Equal((ulong)ProtocolErrorCode.RequestNotSupported, combined.SubResponses[1].Error!.ErrorCode);
        Assert.Equal(first.DataElementPackage.DataElements.Select(e => e.DataElementExtendedGuid),
            combined.DataElementPackage!.DataElements.Select(e => e.DataElementExtendedGuid));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task RepeatedQueriesKeepIndependentKnowledgeAndFailuresWithoutDiscardingEarlierPayloads(bool postgreSql)
    {
        await using var testProvider = ProtocolExecutionTestProvider.Create(postgreSql);
        var provider = testProvider.Provider;
        var service = new CellBridgeDocumentService(provider);
        var state = (await service.CreateAsync("/queries-" + Guid.NewGuid().ToString("N") + ".docx", MinimalDocx.Create(), TestActor.Value))!;
        var full = (await service.ExecuteAsync(state.ResourceId, DocumentPartitionKind.FileContents,
            Query(1), new Dictionary<string, string>(), TestActor.Value)).Response;
        var fullElements = full.DataElementPackage!.DataElements;
        var knowledge = ClientKnowledge.FromElements(fullElements);
        var request = Query(11, knowledge);
        request.SubRequests.Add(Query(22).SubRequests[0]);
        request.SubRequests.Add(Query(33, maximum: 1).SubRequests[0]);
        request.SubRequests.Add(Query(44, cell: new(new(1, Guid.NewGuid()), new(1, Guid.NewGuid()))).SubRequests[0]);
        var combined = (await new CellBridgeDocumentService(provider).ExecuteAsync(state.ResourceId, DocumentPartitionKind.FileContents,
            request, new Dictionary<string, string>(), TestActor.Value)).Response;
        Assert.Equal(new ulong[] { 11, 22, 33, 44 }, combined.SubResponses.Select(s => s.RequestId));
        Assert.False(combined.SubResponses[0].Status);
        Assert.False(combined.SubResponses[1].Status);
        Assert.False(combined.SubResponses[2].Status);
        Assert.True(Assert.IsType<QueryChangesSubResponseData>(combined.SubResponses[2].Data).PartialResult);
        Assert.True(combined.SubResponses[3].Status);
        Assert.Equal(fullElements.Select(e => e.DataElementExtendedGuid).OrderBy(i => i.Value),
            combined.DataElementPackage!.DataElements.Select(e => e.DataElementExtendedGuid).OrderBy(i => i.Value));
        Assert.Equal(combined.DataElementPackage.DataElements.Count,
            combined.DataElementPackage.DataElements.Select(e => e.DataElementExtendedGuid).Distinct().Count());
        var wire = FsshttpbResponse.Deserialize(new BinaryReaderEx(combined.ToByteArray()));
        Assert.Equal(4, wire.SubResponses.Count);
        Assert.NotEmpty(wire.DataElementPackage!.DataElements);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task CellQueriesFollowDependenciesAndKeepOtherCellsOutOfKnowledge(bool postgreSql)
    {
        await using var testProvider = ProtocolExecutionTestProvider.Create(postgreSql);
        var provider = testProvider.Provider;
        var state = await PublishGraph(provider);
        var f = new GraphFixture(MinimalDocx.Create("after"), blob: true);
        var response = (await new CellBridgeDocumentService(provider).ExecuteAsync(state.ResourceId, DocumentPartitionKind.FileContents,
            Query(1, cell: f.Cell), new Dictionary<string, string>(), TestActor.Value)).Response;
        var data = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(response.SubResponses).Data);
        Assert.Equal(0UL, data.Waterline);
        Assert.Equal(f.Cell.LongId.Guid, data.CellKnowledgeCellGuid);
        Assert.DoesNotContain(response.DataElementPackage!.DataElements, e => e.DataElementExtendedGuid.Equals(f.OtherGroup));
        Assert.Contains(response.DataElementPackage.DataElements, e => e.DataElementExtendedGuid.Equals(f.Blob));
        var other = (await provider.Documents.ReadElementsAsync(new(state.ResourceId,state.LifecycleGeneration,0),[StorageIds.Capture(f.OtherGroup)])).Single();
        var knowledge = ClientKnowledge.Deserialize(new BinaryReaderEx(data.KnowledgeBytes!));
        Assert.False(knowledge.Contains(new SerialNumber(other.Serial.Guid, other.Serial.Value)));
        var repeated = Query(1, cell: f.Cell);
        repeated.SubRequests.Add(Query(2, cell: f.OtherCell).SubRequests[0]);
        var union = (await new CellBridgeDocumentService(provider).ExecuteAsync(state.ResourceId, DocumentPartitionKind.FileContents,
            repeated, new Dictionary<string, string>(), TestActor.Value)).Response;
        Assert.All(union.SubResponses, s => Assert.False(s.Status));
        Assert.Contains(union.DataElementPackage!.DataElements, e => e.DataElementExtendedGuid.Equals(f.OtherGroup));
        Assert.False(ClientKnowledge.Deserialize(new BinaryReaderEx(
            Assert.IsType<QueryChangesSubResponseData>(union.SubResponses[0].Data).KnowledgeBytes!))
            .Contains(new SerialNumber(other.Serial.Guid, other.Serial.Value)));
        var identity = (await provider.Documents.ReadPartitionAsync(state.ResourceId,new(0)))!.Partition.Identity;
        var stale = new CellId(StorageIds.Restore(identity.CellLong),StorageIds.Restore(identity.CellShort));
        var unsupported = await new CellBridgeDocumentService(provider).ExecuteAsync(state.ResourceId,
            DocumentPartitionKind.FileContents, Query(3, cell: stale), new Dictionary<string, string>(), TestActor.Value);
        // Key updates retain cells omitted from the new mapping envelope.
        Assert.False(Assert.Single(unsupported.Response.SubResponses).Status);
        var missing = new CellId(new ExGuid(1,Guid.NewGuid()),new ExGuid(1,Guid.NewGuid()));
        var unknown = await new CellBridgeDocumentService(provider).ExecuteAsync(state.ResourceId,
            DocumentPartitionKind.FileContents,Query(4,cell:missing),new Dictionary<string,string>(),TestActor.Value);
        Assert.True(Assert.Single(unknown.Response.SubResponses).Status);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ScopedSerialAmbiguityIsDetectedAcrossOtherCells(bool postgreSql)
    {
        await using var testProvider = ProtocolExecutionTestProvider.Create(postgreSql);
        var provider = testProvider.Provider;
        var state = await PublishGraph(provider);
        var f = new GraphFixture(MinimalDocx.Create("after"), blob: true);
        var other = (await provider.Documents.ReadElementsAsync(new(state.ResourceId,state.LifecycleGeneration,0),[StorageIds.Capture(f.OtherGroup)])).Single();
        var shared = other.Serial;
        var aliasedId = StorageIds.Capture(f.BaseGroup);
        var aliased = new AliasReadRepository(provider.Documents,aliasedId,shared);
        provider = new StorageProvider(aliased,provider.Content,provider.Limits);
        var known = ClientKnowledge.FromElements([new DataElement(DataElementType.ObjectGroupDataElementData,
            f.OtherGroup, new SerialNumber(shared.Guid, shared.Value))]);
        var query = await new CellBridgeDocumentService(provider).ExecuteAsync(state.ResourceId, DocumentPartitionKind.FileContents,
            Query(1, known, cell: f.Cell), new Dictionary<string, string>(), TestActor.Value);
        Assert.Contains(query.Response.DataElementPackage!.DataElements, e => e.DataElementExtendedGuid.Equals(f.BaseGroup));
        Assert.DoesNotContain(query.Response.DataElementPackage.DataElements, e => e.DataElementExtendedGuid.Equals(f.OtherGroup));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task QuerySaveQueryPreservesBothImmutableGraphsAndVersions(bool postgreSql)
    {
        await using var testProvider = ProtocolExecutionTestProvider.Create(postgreSql);
        var provider = testProvider.Provider;
        var service = new CellBridgeDocumentService(provider);
        var before = (await service.CreateAsync("/order-" + Guid.NewGuid().ToString("N") + ".docx", MinimalDocx.Create(), TestActor.Value))!;
        var f = new GraphFixture(MinimalDocx.Create("after"), blob: true);
        var request = Query(1);
        request.DataElementPackage = new(); request.DataElementPackage.DataElements.AddRange(f.Elements);
        request.SubRequests.Add(Save(f));
        var beforeIndex = (await provider.Documents.ReadPartitionAsync(before.ResourceId,new(0)))!.Partition.StorageIndex!;
        StorageTests.Rebase(request,await StorageTestDocuments.GraphAsync(service,before));
        request.SubRequests.Add(Query(3).SubRequests[0]);
        var result = await service.ExecuteAsync(before.ResourceId, DocumentPartitionKind.FileContents,
            request, new Dictionary<string, string>(), TestActor.Value);
        Assert.All(result.Response.SubResponses, s => Assert.False(s.Status));
        Assert.Equal(StorageIds.Restore(beforeIndex),
            Assert.IsType<QueryChangesSubResponseData>(result.Response.SubResponses[0].Data).StorageIndexExtendedGuid);
        var applied = Assert.IsType<PutChangesSubResponseData>(result.Response.SubResponses[1].Data).PutChangesResponse!.AppliedStorageIndexID;
        Assert.Equal(applied,Assert.IsType<QueryChangesSubResponseData>(result.Response.SubResponses[2].Data).StorageIndexExtendedGuid);
        Assert.Equal(before.ContentVersion + 1, result.State.ContentVersion);
        Assert.Contains(result.Response.DataElementPackage!.DataElements,
            e => e.DataElementExtendedGuid.Equals(StorageIds.Restore(beforeIndex)));
        Assert.Contains(result.Response.DataElementPackage.DataElements, e => e.DataElementExtendedGuid.Equals(applied));
    }

    private static async Task<DocumentHead> PublishGraph(StorageProvider provider)
    {
        var service = new CellBridgeDocumentService(provider);
        var state = (await service.CreateAsync("/scopes-" + Guid.NewGuid().ToString("N") + ".docx", MinimalDocx.Create(), TestActor.Value))!;
        var f = new GraphFixture(MinimalDocx.Create("after"), blob: true);
        var request = new FsshttpbCellRequest { DataElementPackage = new() };
        request.DataElementPackage.DataElements.AddRange(f.Elements); request.SubRequests.Add(Save(f));
        StorageTests.Rebase(request,await StorageTestDocuments.GraphAsync(service,state));
        var result = await service.ExecuteAsync(state.ResourceId, DocumentPartitionKind.FileContents, request,
            new Dictionary<string, string>(), TestActor.Value);
        Assert.False(Assert.Single(result.Response.SubResponses).Status);
        return result.State;
    }
    private static FsshttpbCellSubRequest Save(GraphFixture f) => new(RequestTypes.PutChanges)
    { RequestId = 2, Data = new PutChangesSubRequestData { StorageIndex = f.Index,
        Flags = 1, HasAdditionalFlags = true, AdditionalFlagsBits = 1 } };
    private sealed class ScopedQueryCommands : DbCommandInterceptor
    {
        public List<string> Sql { get; } = [];

        public override ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command, CommandEventData data,
            InterceptionResult<DbDataReader> result, CancellationToken cancellationToken = default)
        {
            Sql.Add(command.CommandText);
            return ValueTask.FromResult(result);
        }
    }
    private sealed class AliasReadRepository(IDocumentRepository inner,ExtendedId id,SerialId serial) : RepositoryTestProxy(inner)
    {
        public override async ValueTask<PartitionRead?> ReadPartitionAsync(Guid resourceId,PartitionReadRequest request,CancellationToken cancellationToken=default)
        {
            var read = await base.ReadPartitionAsync(resourceId,request,cancellationToken);
            return read is null ? null : read with { Elements = read.Elements.Select(element => element.Id == id ? element with { Serial = serial } : element).ToImmutableArray() };
        }
    }
    private sealed class CoherentMappingReadRepository(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        public bool SawMappingsRequest { get; private set; }
        public ImmutableArray<IndexedStorageMapping> Mappings { get; private set; } = [];

        public override async ValueTask<PartitionRead?> ReadPartitionAsync(Guid resourceId, PartitionReadRequest request,
            CancellationToken cancellationToken = default)
        {
            SawMappingsRequest |= request.IncludeMappings;
            var read = await base.ReadPartitionAsync(resourceId, request, cancellationToken);
            if (request.IncludeMappings && read is not null) Mappings = read.Mappings;
            return read;
        }

        public override ValueTask<ImmutableArray<IndexedStorageMapping>> ReadMappingsAsync(IndexedGraphScope scope,
            long sequence, CancellationToken cancellationToken = default) =>
            throw new InvalidOperationException("QueryChanges must use mappings from its coherent partition read.");
    }
    private static FsshttpbCellRequest Query(ulong id, ClientKnowledge? knowledge = null, ulong? maximum = null, CellId? cell = null) => new()
    { SubRequests = { new(RequestTypes.QueryChanges) { RequestId = id, Data = new QueryChangesSubRequestData
        { IncludeStorageManifest = true, IncludeCellChanges = true, Knowledge = knowledge, MaxDataElements = maximum, CellId = cell } } } };
}
