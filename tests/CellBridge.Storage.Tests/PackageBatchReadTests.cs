using System.Collections.Immutable;
using System.Security.Cryptography;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.Tests;

namespace CellBridge.Storage.Tests;

public sealed class PackageBatchReadTests
{
    [Fact]
    public async Task OpensMetadataThenDownloadsOnlySelectedLeafPayloads()
    {
        var store = new PackageStore();
        await store.CheckDownloadAsync();
        Assert.Equal([[6u, 7, 100, 101, 102, 103], [500u, 501]], store.Descriptors);
        Assert.Equal([[100u, 500, 501]], store.Payloads);
    }

    [Fact]
    public async Task LimitsDescriptorAndContentBatchSizes()
    {
        var store = new PackageStore(130);
        await store.CheckDownloadAsync();
        Assert.Equal([132, 128], store.Descriptors.Select(batch => batch.Length));
        Assert.Equal([64, 64, 1], store.Payloads.Select(batch => batch.Length));
    }

    [Fact]
    public async Task SplitsLargePayloadsWithinOneDescriptorBatch()
    {
        var store = new PackageStore(leafSize: 600 * 1024);
        await store.CheckDownloadAsync();
        Assert.Equal([6, 2], store.Descriptors.Select(batch => batch.Length));
        Assert.Equal([1, 1, 1], store.Payloads.Select(batch => batch.Length));
    }

    [Theory]
    [InlineData("missing")]
    [InlineData("duplicate")]
    [InlineData("unexpected")]
    [InlineData("wrong type")]
    [InlineData("conflicting key")]
    public async Task RejectsInvalidDescriptorBatchBeforeContentRead(string error)
    {
        var store = new PackageStore { DescriptorError = error };
        await Assert.ThrowsAsync<StorageCorruptionException>(store.CheckDownloadAsync);
        Assert.Empty(store.Payloads);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public async Task FailedVerificationDoesNotCachePartialResults(int batch)
    {
        var store = new PackageStore(66) { CorruptBatch = batch };
        await Assert.ThrowsAsync<StorageCorruptionException>(store.CheckDownloadAsync);
        Assert.Equal(batch, store.Payloads.Count);
        await store.CheckDownloadAsync();
        Assert.Equal(batch + 2, store.Payloads.Count);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task CancellationDuringFirstBatchStopsSubsequentReads(bool duringDescriptors)
    {
        using var cts = new CancellationTokenSource();
        var store = new PackageStore();
        if (duringDescriptors) store.OnDescriptors = cts.Cancel;
        else store.OnPayloads = cts.Cancel;
        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
        {
            await using var stream = await store.Reader.OpenReadAsync(store.Package, cts.Token);
            await stream.ReadExactlyAsync(new byte[store.Expected.Length], cts.Token);
        });
        Assert.Equal(duringDescriptors ? 1 : 2, store.Descriptors.Count);
        Assert.Equal(duringDescriptors ? 0 : 1, store.Payloads.Count);
    }

    [Fact]
    public async Task CallbackGraphDetachesInlineAndExternalBytes()
    {
        var store = new PackageStore();
        var graph = await IndexedDocumentGraph.LoadFileAsync(store.Package.Root, store.Bindings,
            (_, id, _) => ValueTask.FromResult(store.Elements[id]));
        foreach (var element in store.Elements.Values)
            Array.Clear(element.Data!);
        Assert.Equal(store.Expected, graph.Materialize());
    }

    private sealed class PackageStore : RepositoryTestProxy, IContentStore, IContentBatchReader
    {
        private static readonly IndexedGraphScope Scope = new(Guid.NewGuid(), 1, 0);
        private static ExtendedId Id(uint id) => IndexedDocumentGraph.Capture(GraphFixture.Id(id));
        private readonly DocumentHead head;
        private readonly PartitionHead partition;
        public DocumentPackage Package { get; }
        public IDocumentPackageReader Reader { get; }
        public byte[] Expected { get; }
        public ImmutableArray<IndexedObjectBinding> Bindings { get; }
        public Dictionary<ExtendedId, DataElement> Elements { get; } = [];
        public List<uint[]> Descriptors { get; } = [];
        public List<uint[]> Payloads { get; } = [];
        public string? DescriptorError { get; init; }
        public int CorruptBatch { get; init; }
        public Action? OnDescriptors { get; set; }
        public Action? OnPayloads { get; set; }

        public PackageStore(int children = 4, int leafSize = 1) : base(new InMemoryDocumentRepository(new InMemoryContentStore()))
        {
            var fixture = new GraphFixture([99], blob: true);
            var cell = IndexedDocumentGraph.Capture(fixture.Cell);
            var bindings = ImmutableArray.CreateBuilder<IndexedObjectBinding>();
            bindings.Add(new(new(Scope, cell, Id(30), 1), Id(6), 0));
            // Select the first object of group 7. Its second object refers to an unselected BLOB.
            bindings.Add(new(new(Scope, cell, Id(31), 1), Id(7), 0));
            bindings.Add(new(new(Scope, cell, Id(30), 4), Id(12), 1));
            bindings.Add(new(new(Scope, IndexedDocumentGraph.Capture(fixture.OtherCell), Id(31), 1), Id(11), 0));
            var selected = new GraphFixture([99], blob: true, identity: v => GraphFixture.Id(v is 30 or 31 ? v + 1 : v));
            Elements.Add(Id(7), selected.Elements.Single(e => e.DataElementExtendedGuid.Equals(selected.BaseGroup)));
            var references = new List<ExGuid>();
            var expected = new List<byte>();
            for (uint i = 0; i < children; i++)
            {
                // The first leaf is inline and the last two share one BLOB.
                uint leaf = 1000 + i, group = 100 + i, blob = 500 + Math.Min(i, (uint)children - 2) - 1;
                byte value = (byte)(i == 0 ? 0 : blob - 499);
                var bytes = new byte[leafSize];
                bytes[0] = value;
                var child = new GraphFixture(bytes, blob: i > 0, identity: v =>
                    GraphFixture.Id(v switch { 7 => group, 8 => blob, 31 => leaf, _ => v }));
                Elements.Add(Id(group), child.Elements.Single(e => e.DataElementExtendedGuid.Equals(child.BaseGroup)));
                if (i > 0) Elements[Id(blob)] = child.Elements.Single(e => e.DataElementExtendedGuid.Equals(child.Blob));
                bindings.Add(new(new(Scope, cell, Id(leaf), 1), Id(group), 1));
                references.Add(child.Child);
                expected.AddRange(bytes);
            }
            fixture.SetRootReferences([.. references], []);
            Elements.Add(Id(6), fixture.Elements.Single(e => e.DataElementExtendedGuid.Equals(fixture.CurrentGroup)));
            Bindings = bindings.ToImmutable();
            Expected = expected.ToArray();
            Package = new(Scope.ResourceId, 1, 1, DocumentPackage.CurrentReconstructionVersion, new(Scope, Id(1), cell, Id(20), Id(30)),
                Expected.Length, ChunkTreeDigest.Compute(Expected.Chunk(leafSize).Select(bytes => (bytes.Length, Digest(bytes)))));
            head = new(Scope.ResourceId, "/a", "/A", default, default, 1, 1, 1, false, Package, DocumentSecurity.Empty, 1, new());
            partition = new(0, new(Id(2), Id(3), Id(4), Id(6), Id(8), Id(30), Id(20), Id(40), Id(41), Guid.NewGuid()),
                1, Id(1), 1, []);
            Reader = new StorageProvider(this, this).Packages;
        }

        public async Task CheckDownloadAsync()
        {
            await using var stream = await Reader.OpenReadAsync(Package);
            Assert.Equal(0, stream.Position);
            var actual = new byte[Expected.Length];
            await stream.ReadExactlyAsync(actual);
            Assert.Equal(Expected, actual);
        }

        public override ValueTask<DocumentRevisionSelection?> ReadRevisionAsync(Guid id, ulong number, CancellationToken ct = default) =>
            ValueTask.FromResult<DocumentRevisionSelection?>(new(head, new(id, 1, number, 1, default,
                new("owner", "owner", "Owner"), Package, [partition])));

        public override ValueTask<PartitionRead?> ReadPartitionAsync(Guid id, PartitionReadRequest request, CancellationToken ct = default) =>
            ValueTask.FromResult<PartitionRead?>(new(head, partition, [], Bindings));

        public override ValueTask<ImmutableArray<IndexedObjectDefinition>> ReadGroupAsync(IndexedGraphScope scope,
            ExtendedId group, CancellationToken ct = default) =>
            ValueTask.FromResult(IndexedDocumentGraph.ReadMetadata(scope, Elements[group]).Objects);

        public override ValueTask<ImmutableArray<IndexedBlobMetadata>> ReadBlobMetadataAsync(IndexedGraphScope scope,
            IReadOnlyCollection<ExtendedId> ids, CancellationToken ct = default) =>
            ValueTask.FromResult(ids.Select(id => IndexedDocumentGraph.ReadMetadata(scope, Elements[id]).BlobMetadata!).ToImmutableArray());

        public override ValueTask<ValidatedZipIndex?> ReadPackageIndexAsync(Guid id, long lifecycleGeneration,
            string packageDigest, CancellationToken ct = default) => ValueTask.FromResult<ValidatedZipIndex?>(null);

        public override ValueTask<ImmutableArray<GraphElementState>> ReadElementsAsync(IndexedGraphScope scope,
            IReadOnlyCollection<ExtendedId> ids, CancellationToken ct = default)
        {
            Assert.Equal(Scope, scope);
            Descriptors.Add(ids.Select(id => id.Value).Order().ToArray());
            OnDescriptors?.Invoke();
            var items = ids.Reverse().Select(id =>
            {
                var element = Elements[id];
                return new GraphElementState(id, (uint)element.DataElementType, new(id.Guid, id.Value),
                    new(id.Value.ToString(), element.Data!.Length, Digest(element.Data))) { MappingSerials = [] };
            }).ToImmutableArray();
            return ValueTask.FromResult(DescriptorError switch
            {
                "missing" => items.RemoveAt(0),
                "duplicate" => items.SetItem(0, items[1]),
                "unexpected" => items.SetItem(0, items[0] with { Id = Id(80) }),
                "wrong type" => items.SetItem(0, items[0] with { Type = 0 }),
                "conflicting key" => items.SetItem(0, items[0] with { Payload = items[0].Payload with { Key = items[1].Payload.Key } }),
                _ => items,
            });
        }

        public ValueTask<IReadOnlyDictionary<string, byte[]>> ReadManyAsync(IReadOnlyCollection<ContentHandle> handles,
            CancellationToken cancellationToken = default)
        {
            Payloads.Add(handles.Select(h => uint.Parse(h.Key)).Order().ToArray());
            OnPayloads?.Invoke();
            var bytes = handles.ToDictionary(h => h.Key, h => Elements[Id(uint.Parse(h.Key))].Data!.ToArray());
            if (Payloads.Count == CorruptBatch) bytes.First().Value[^1] ^= 1;
            return ValueTask.FromResult<IReadOnlyDictionary<string, byte[]>>(bytes);
        }

        private static string Digest(byte[] bytes) => Convert.ToHexStringLower(SHA256.HashData(bytes));
        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default) => throw new NotSupportedException();
        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default) => throw new NotSupportedException();
    }
}
