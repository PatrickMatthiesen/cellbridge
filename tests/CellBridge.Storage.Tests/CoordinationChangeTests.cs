using System.Collections.Immutable;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.TestFixtures;

namespace CellBridge.Storage.Tests;

public sealed class CoordinationChangeTests
{
    [Fact]
    public async Task MetadataReadDoesNotLoadHistoryOrChangeThePublishedPackage()
    {
        var memory = StorageTestDocuments.Memory();
        var repository = new ControlOnlyRepository(memory.Documents);
        var provider = new StorageProvider(repository, memory.Content);
        var service = new CellBridgeDocumentService(provider);
        var state = (await service.CreateAsync("/read-history.docx", MinimalDocx.Create(), TestActor.Value))!;
        var file = HostIntegrationTests.File(state.ResourceId, SubRequestType.WhoAmI, SubRequestType.LockStatus,
            SubRequestType.ServerTime, SubRequestType.Cell);
        var query = new FsshttpbCellRequest
        {
            SubRequests = { new(RequestTypes.QueryAccess) { RequestId = 41, Data = new QueryAccessSubRequestData() } },
        };
        HostIntegrationTests.SetBinary(file.SubRequests[3], query.ToByteArray());
        var reader = TestActor.Value with { AccessLimit = new(state.ResourceId, DocumentAccess.Read) };
        var result = await new CellBridgeRequestProcessor(service).ExecuteAsync(new() { Requests = { file } }, "https://host.test", reader);
        var operations = Assert.Single(result.Response.Responses).SubResponses;
        Assert.All(operations, response => Assert.Equal("Success", response.ErrorCode));
        Assert.Equal(reader.Identity.Login, operations[0].SubResponseDataAttributes["UserLogin"]);
        var binary = FsshttpbResponse.FromBytes(operations[3].SubResponseDataBase64!);
        var access = Assert.IsType<QueryAccessSubResponseData>(Assert.Single(binary.SubResponses).Data);
        Assert.Null(access.ReadAccessError);
        Assert.Equal(CellBridgeAuthorization.AccessDeniedHResult, access.WriteAccessError!.ErrorCode);
        Assert.Equal(0, repository.Mutations);
        var after = (await provider.Documents.FindAsync(new DocumentIdentity.Resource(state.ResourceId)))!;
        Assert.Equal(state.StateVersion, after.StateVersion);
        Assert.Equal(state.Package, after.Package);
        Assert.Equal(state.Counters.Revisions, after.Counters.Revisions);
    }

    [Fact]
    public async Task ServerTimePublishesDueEditorExpiryOnlyOnce()
    {
        var clock = new ManualClock();
        var content = new InMemoryContentStore();
        var repository = new ControlOnlyRepository(new InMemoryDocumentRepository(content, clock: clock));
        var service = new CellBridgeDocumentService(new(repository, content));
        var state = (await service.CreateAsync("/expire.docx", MinimalDocx.Create(), TestActor.Value))!;
        var processor = new CellBridgeRequestProcessor(service);
        var join = HostIntegrationTests.File(state.ResourceId, SubRequestType.EditorsTable);
        join.SubRequests[0].SubRequestDataAttributes["EditorsTableRequestType"] = "JoinEditingSession";
        join.SubRequests[0].SubRequestDataAttributes["ClientID"] = Guid.NewGuid().ToString();
        join.SubRequests[0].SubRequestDataAttributes["Timeout"] = "3600";
        join.SubRequests[0].SubRequestDataAttributes["AsEditor"] = "true";
        await Execute(join);
        Assert.Equal(0, repository.ControlReads);
        Assert.Equal(1, repository.Mutations);
        var current = (await repository.ReadControlAsync(state.ResourceId))!;
        clock.Now = new DateTimeOffset(Assert.Single(current.Editors).ExpiresUtc).AddSeconds(1);
        var file = HostIntegrationTests.File(state.ResourceId, SubRequestType.ServerTime, SubRequestType.WhoAmI);
        var response = await Execute(file);
        Assert.Equal(clock.Now.UtcTicks.ToString(System.Globalization.CultureInfo.InvariantCulture),
            response.SubResponses[0].SubResponseDataAttributes["ServerTime"]);
        Assert.Equal(2, repository.Mutations);
        Assert.Empty((await repository.ReadControlAsync(state.ResourceId))!.Editors);

        async Task<FssHttpResponse> Execute(FssHttpRequest request)
        {
            var result = await processor.ExecuteAsync(new() { Requests = { request } }, "https://host.test", TestActor.Value);
            var response = Assert.Single(result.Response.Responses);
            Assert.All(response.SubResponses, sub => Assert.Equal("Success", sub.ErrorCode));
            return response;
        }
    }

    [Fact]
    public async Task ClonedControlValuesStayUnchangedUntilARealEditorOrLeaseMutation()
    {
        var provider = StorageTestDocuments.Memory();
        var state = (await new CellBridgeDocumentService(provider).CreateAsync("/editors.docx", MinimalDocx.Create(), TestActor.Value))!;
        var client = Guid.NewGuid().ToString();
        await Execute(Editor("JoinEditingSession", ("Timeout", "3600"), ("AsEditor", "true")));
        await Execute(Editor("UpdateEditorMetadata", ("Key", "Platform"), ("Value", Convert.ToBase64String("Win32"u8))));
        var original = (await provider.Documents.ReadControlAsync(state.ResourceId))!;
        var clone = JsonSerializer.Deserialize<DocumentControlRead>(JsonSerializer.Serialize(original))!;
        var noOp = DocumentControlReducer.Apply(clone,
            new DocumentControlCommand.Office(state.ResourceId, TestStorage.Admit(clone.Head), new() { Type = SubRequestType.ServerTime }), provider.Limits);
        Assert.False(noOp.Changed);
        Assert.Equal(JsonSerializer.Serialize(original.Head), JsonSerializer.Serialize(noOp.Current.Head));
        Assert.Equal("Win32"u8.ToArray(), Assert.Single(noOp.Current.Editors).Metadata["Platform"].ToArray());

        var metadata = DocumentControlReducer.Apply(clone, new DocumentControlCommand.Office(state.ResourceId,
            TestStorage.Admit(clone.Head), Editor("UpdateEditorMetadata", ("Key", "Platform"), ("Value", "AQID"))), provider.Limits);
        Assert.True(metadata.Changed);
        Assert.Equal(new byte[] { 1, 2, 3 }, Assert.Single(metadata.Current.Editors).Metadata["Platform"].ToArray());
        Assert.True(metadata.Current.Partitions.Single(partition => partition.Kind == 2).Knowledge > clone.Partitions.Single(partition => partition.Kind == 2).Knowledge);
        var refreshed = DocumentControlReducer.Apply(clone, new DocumentControlCommand.Office(state.ResourceId,
            TestStorage.Admit(clone.Head), Editor("RefreshEditingSession", ("Timeout", "7200"), ("AsEditor", "true"))), provider.Limits);
        Assert.True(refreshed.Changed);
        Assert.True(Assert.Single(refreshed.Current.Editors).ExpiresUtc > Assert.Single(clone.Editors).ExpiresUtc);
        var lease = new HostLease("token", TestActor.Value.Identity.Subject, clone.UtcNow.AddHours(1));
        var locked = DocumentControlReducer.Apply(clone,
            new DocumentControlCommand.SetHostLease(state.ResourceId, TestStorage.Admit(clone.Head), lease, null), provider.Limits);
        Assert.True(locked.Changed);
        Assert.Equal(lease, locked.Current.Coordination.HostLock);
        Assert.Null(clone.Coordination.HostLock);

        FssHttpSubRequest Editor(string operation, params (string Key, string Value)[] attributes)
        {
            var request = new FssHttpSubRequest { Type = SubRequestType.EditorsTable,
                SubRequestDataAttributes = { ["EditorsTableRequestType"] = operation, ["ClientID"] = client } };
            foreach (var attribute in attributes) request.SubRequestDataAttributes[attribute.Key] = attribute.Value;
            return request;
        }
        async Task Execute(FssHttpSubRequest request)
        {
            var current = (await provider.Documents.ReadControlAsync(state.ResourceId))!;
            var result = await provider.Documents.ExecuteControlAsync(new DocumentControlCommand.Office(state.ResourceId, TestStorage.Admit(current.Head), request));
            Assert.Null(result.ErrorCode);
        }
    }

    private sealed class ManualClock : TimeProvider
    {
        public DateTimeOffset Now { get; set; } = new(2040, 1, 1, 0, 0, 0, TimeSpan.Zero);
        public override DateTimeOffset GetUtcNow() => Now;
    }

    private sealed class ControlOnlyRepository(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        public int ControlReads { get; private set; }
        public int Mutations { get; private set; }

        public override ValueTask<DocumentControlRead?> ReadControlAsync(Guid id, CancellationToken ct = default)
        {
            ControlReads++;
            return Inner.ReadControlAsync(id, ct);
        }

        public override ValueTask<ControlResult> ExecuteControlAsync(DocumentControlCommand command, CancellationToken ct = default)
        {
            Mutations++;
            return Inner.ExecuteControlAsync(command, ct);
        }

        public override ValueTask<DocumentRevisionPage?> ReadRevisionsAsync(Guid id, int offset, int limit, ulong? beforeRevision = null, CancellationToken ct = default) => throw new InvalidOperationException("Metadata reads must not load history.");
        public override ValueTask<DocumentRevisionSelection?> ReadRevisionAsync(Guid id, ulong number, CancellationToken ct = default) => throw new InvalidOperationException("Metadata reads must not load history.");
        public override ValueTask<PartitionRead?> ReadPartitionAsync(Guid id, PartitionReadRequest request, CancellationToken ct = default) => throw new InvalidOperationException("Metadata reads must not load graph records.");
    }
}
