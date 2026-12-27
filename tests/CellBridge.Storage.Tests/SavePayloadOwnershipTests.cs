using System.Runtime.InteropServices;
using System.Security.Cryptography;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using CellBridge.Tests;

namespace CellBridge.Storage.Tests;

public sealed class SavePayloadOwnershipTests
{
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task PrivateSaveWritesSlicesOfOwnedElementsWhilePublicLoadDetaches(bool blob, bool admitted)
    {
        var bytes = new byte[1024 * 1024];
        bytes[0] = 1;
        bytes[^1] = 7;
        var fixture = new GraphFixture(bytes, blob);
        var scope = new IndexedGraphScope(Guid.NewGuid(), 1, 0);
        var cell = IndexedDocumentGraph.Capture(fixture.Cell);
        var root = new DocumentPackageRoot(scope, Id(fixture.Index), cell, Id(fixture.Revision), Id(fixture.RootObject));
        IndexedObjectBinding[] bindings = [
            new(new(scope, cell, Id(fixture.RootObject), 1), Id(fixture.CurrentGroup), 0),
            new(new(scope, cell, Id(fixture.Child), 1), Id(fixture.BaseGroup), 1),
        ];
        var elements = fixture.Elements.ToDictionary(element => Id(element.DataElementExtendedGuid));
        var payload = elements[Id(blob ? fixture.Blob : fixture.BaseGroup)].Data!;
        var parsed = new IndexedDocumentGraph.ParsedFileElements(ownsBuffers: true);
        if (admitted)
            foreach (var element in elements.Values)
                IndexedDocumentGraph.ReadMetadata(scope, element, parsed);

        var file = await IndexedDocumentGraph.LoadFileAsync(root, bindings,
            (_, id, _) => admitted ? throw new InvalidOperationException("Admitted elements were read twice.")
                : ValueTask.FromResult(elements[id]), parsed, default);
        using var scratch = new RecordingStream();
        var result = await IndexedDocumentGraph.WritePackageAsync(file, scratch, bytes.Length, default);
        Assert.Equal(bytes.Length, result.Length);
        Assert.Equal(Convert.ToHexStringLower(SHA256.HashData(bytes)), result.Sha256);
        Assert.True(MemoryMarshal.TryGetArray(Assert.Single(scratch.Chunks), out var segment));
        Assert.Same(payload, segment.Array);
        Assert.True(segment.AsSpan().SequenceEqual(bytes));

        var detached = await IndexedDocumentGraph.LoadFileAsync(root, bindings,
            (_, id, _) => ValueTask.FromResult(elements[id]));
        Array.Clear(payload);
        Assert.True(bytes.AsSpan().SequenceEqual(detached.Materialize()));

        static ExtendedId Id(ExGuid id) => IndexedDocumentGraph.Capture(id);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task TrailingBytesInGroupOrBlobRejectTheSave(bool blob)
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var head = (await service.CreateAsync("/invalid.docx", MinimalDocx.Create(), TestActor.Value))!;
        var fixture = new GraphFixture(MinimalDocx.Create("replacement"), blob);
        var request = StorageTestDocuments.MetadataRequest(fixture);
        StorageTests.Rebase(request, await StorageTestDocuments.GraphAsync(service, head));
        var element = fixture.Elements.Single(e => e.DataElementExtendedGuid.Equals(blob ? fixture.Blob : fixture.BaseGroup));
        element.Data = [.. element.Data!, 0];

        var result = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, request,
            new Dictionary<string, string>(), TestActor.Value);
        Assert.Empty(result.AcceptedSaves);
        Assert.Equal((ulong)CellErrorCode.InvalidObject, Assert.Single(result.Response.SubResponses).Error!.ErrorCode);
        Assert.Equal(head, await provider.Documents.FindAsync(new DocumentIdentity.Resource(head.ResourceId)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task SaveUsesSnapshotAfterCallerClearsInlineOrBlobPayload(bool blob)
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var head = (await service.CreateAsync("/owned.docx", MinimalDocx.Create(), TestActor.Value))!;
        var fixture = new GraphFixture(MinimalDocx.Create("replacement"), blob);
        var request = StorageTestDocuments.MetadataRequest(fixture);
        StorageTests.Rebase(request, await StorageTestDocuments.GraphAsync(service, head));
        var operation = Assert.Single(request.SubRequests);
        var put = Assert.IsType<PutChangesSubRequestData>(operation.Data);
        var owned = new IndexedPartitionSavePreparer.OwnedRequest(new(head.ResourceId, head.LifecycleGeneration, 0),
            operation.RequestId, put, request.DataElementPackage!, ownsPackage: false);
        foreach (var element in request.DataElementPackage!.DataElements)
            Array.Clear(element.Data!);

        var (keys, graph) = owned.ReadGraphRequest();
        var preparation = await provider.Documents.PrepareSaveAsync(head.ResourceId,
            new(0, owned.Identity.Operation, keys) { IncludeBindings = true, Graph = graph });
        var prepared = await owned.PrepareAsync(preparation!, StorageTestDocuments.Admission(head),
            new Dictionary<string, string>(), provider.Documents, provider.Content, provider.Limits, default, _ => true);
        var publication = Assert.IsType<PreparedDocumentPublication>(prepared.Publication);
        var result = await provider.Documents.PublishAsync(publication);
        Assert.Equal(PublicationStatus.Accepted, result.Status);
        Assert.Equal(fixture.Bytes, await StorageTestDocuments.PackageAsync(provider, result.Current.Package));
    }

    private sealed class RecordingStream : MemoryStream
    {
        public List<ReadOnlyMemory<byte>> Chunks { get; } = [];

        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
        {
            Chunks.Add(buffer);
            return base.WriteAsync(buffer, cancellationToken);
        }
    }
}
