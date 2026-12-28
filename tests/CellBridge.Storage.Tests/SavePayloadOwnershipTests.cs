using System.Runtime.InteropServices;
using System.Security.Cryptography;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using CellBridge.Tests;

namespace CellBridge.Storage.Tests;

public sealed class SavePayloadOwnershipTests
{
    [Fact]
    public async Task CreationPublishesThePreparedHandlesAndDetachesTheSubmittedBytes()
    {
        var provider = StorageTestDocuments.Memory();
        var expected = MinimalDocx.Create("creation");
        var input = expected.ToArray();
        var recording = new RecordingStore(provider.Content, () => Array.Clear(input));
        var prepared = await IndexedDocumentPublicationBuilder.CreateAsync(Guid.NewGuid(), "/creation.docx", input,
            DocumentSecurity.Create(TestActor.Value.Identity), recording, provider.Limits);

        var added = prepared.Partitions.SelectMany(part => part.AddedElements).ToArray();
        var batch = Assert.Single(recording.Batches);
        Assert.Equal(added.Length, batch.Length);
        foreach (var (descriptor, item) in added.Zip(batch))
        {
            Assert.Same(descriptor.Payload, item.Handle);
            Assert.Equal(Convert.ToHexStringLower(SHA256.HashData(item.Bytes)), item.Handle.Sha256);
        }
        Assert.Equal(Convert.ToHexStringLower(SHA256.HashData(expected)), prepared.Head.Package.ContentSha256);
        var slice = Assert.Single(prepared.Partitions.SelectMany(part => part.Objects), obj => obj.ObjectReferences.IsEmpty);
        Assert.Same(slice.InlineContentSha256, prepared.Head.Package.ContentSha256);
        Assert.NotNull(prepared.ZipIndex);
        Assert.True((await provider.Documents.CreateAsync(prepared)).Created);
        Assert.Equal(expected, await StorageTestDocuments.PackageAsync(provider, prepared.Head.Package));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task CreationChecksExternalBatchHandlesAndKeepsProviderKeys(bool badDigest)
    {
        var store = new ExternalBatchStore(badDigest);
        var bytes = "opaque content"u8.ToArray();
        ValueTask<PreparedDocumentCreate> Create() => IndexedDocumentPublicationBuilder.CreateAsync(Guid.NewGuid(),
            "/external.docx", bytes, DocumentSecurity.Create(TestActor.Value.Identity), store, new());

        if (badDigest)
        {
            await Assert.ThrowsAsync<StorageCorruptionException>(() => Create().AsTask());
            return;
        }
        var prepared = await Create();
        Assert.All(prepared.Partitions.SelectMany(part => part.AddedElements), element =>
            Assert.Equal("custom:" + element.Payload.Sha256, element.Payload.Key));
        Assert.Equal(Convert.ToHexStringLower(SHA256.HashData(bytes)), prepared.Head.Package.ContentSha256);
    }

    [Fact]
    public async Task CreationRejectsEqualLengthBytesThatDisagreeWithTheCapturedGraph()
    {
        var document = new StoredDocument("/captured.docx");
        document.SetContent("captured"u8.ToArray());
        var graph = document.FilePartition.FileGraph;
        var provider = StorageTestDocuments.Memory();
        await Assert.ThrowsAsync<StorageCorruptionException>(() => IndexedDocumentPublicationBuilder.CreateFromGraphAsync(
            Guid.NewGuid(), 1, document, "tampered"u8.ToArray(), graph, document.FilePartition.KnowledgeSequence,
            DocumentSecurity.Create(TestActor.Value.Identity), provider.Content, provider.Limits).AsTask());
    }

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
        Assert.Equal(bytes.Length, await file.MaterializeToAsync(scratch, bytes.Length));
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
    public async Task RepreparingAfterCallerClearsPayloadReusesOwnedBytesAndHandles(bool blob)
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
        var recording = new RecordingStore(provider.Content);
        var admission = StorageTestDocuments.Admission(head);
        using var staging = new DocumentStagingContent(provider.Documents, recording, admission, provider.Limits);
        ValueTask<IndexedPreparedSave> Prepare() => owned.PrepareAsync(preparation!, admission,
            new Dictionary<string, string>(), provider.Documents, staging, provider.Limits, default, _ => true);
        Assert.NotNull((await Prepare()).Publication);
        var prepared = await Prepare();
        var publication = Assert.IsType<PreparedDocumentPublication>(prepared.Publication);
        Assert.Equal(2, recording.Batches.Count);
        var first = recording.Batches[0];
        var second = recording.Batches[1];
        var added = publication.Partitions.SelectMany(part => part.AddedElements).ToArray();
        Assert.NotEmpty(added);
        Assert.Equal(added.Length + 1, second.Length);
        Assert.Same(publication.Receipt.Response, second[^1].Handle);
        for (int i = 0; i < second.Length - 1; i++)
        {
            Assert.Same(first[i].Bytes, second[i].Bytes);
            Assert.Same(first[i].Handle, second[i].Handle);
            Assert.Contains(added, element => ReferenceEquals(element.Payload, second[i].Handle));
            Assert.Equal(Convert.ToHexStringLower(SHA256.HashData(second[i].Bytes)), second[i].Handle.Sha256);
        }
        var result = await staging.PublishAsync(publication, default);
        Assert.Equal(PublicationStatus.Accepted, result.Status);
        Assert.Equal(fixture.Bytes, await StorageTestDocuments.PackageAsync(provider, result.Current.Package));
    }

    private sealed class RecordingStore(IContentStore inner, Action? onWrite = null) : IContentStore, IPreparedContentWriter
    {
        public List<PreparedContent[]> Batches { get; } = [];
        public bool Durable => inner.Durable;
        public bool Shared => inner.Shared;

        public ValueTask WritePreparedAsync(PreparedContent[] batch, CancellationToken cancellationToken)
        {
            Batches.Add(batch);
            onWrite?.Invoke();
            return inner.WritePreparedAsync(batch, cancellationToken);
        }

        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default) =>
            inner.OpenReadAsync(handle, cancellationToken);
        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default) =>
            throw new InvalidOperationException("Staging lost the prepared handle.");
    }

    private sealed class ExternalBatchStore(bool badDigest) : IContentStore, IContentBatchWriter
    {
        public bool Durable => false;
        public bool Shared => false;

        public ValueTask<IReadOnlyList<ContentHandle>> WriteManyAsync(IReadOnlyList<ReadOnlyMemory<byte>> contents,
            CancellationToken cancellationToken = default) =>
            ValueTask.FromResult<IReadOnlyList<ContentHandle>>(contents.Select(bytes =>
            {
                var digest = Convert.ToHexStringLower(SHA256.HashData(bytes.Span));
                return new ContentHandle("custom:" + digest, bytes.Length, badDigest ? new string('0', 64) : digest);
            }).ToArray());

        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default) =>
            throw new NotSupportedException();
        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default) =>
            throw new NotSupportedException();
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
