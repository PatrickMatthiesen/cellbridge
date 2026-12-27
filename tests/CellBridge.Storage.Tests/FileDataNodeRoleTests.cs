using System.Collections.Immutable;
using System.IO.Compression;
using System.Security.Cryptography;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Tests;

namespace CellBridge.Storage.Tests;

public sealed class FileDataNodeRoleTests
{
    [Theory]
    [InlineData(281)]
    [InlineData(329)]
    public async Task ImportPreservesStoredMediaAtChunkBoundaries(int seed)
    {
        using var buffer = new MemoryStream();
        buffer.Write(OfficeDocumentTemplates.CreateWordDocument());
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = zip.CreateEntry("word/media/large.bin", CompressionLevel.NoCompression);
            var media = new byte[2 * FsshttpdChunker.DefaultChunkSize];
            new Random(seed).NextBytes(media);
            using var stream = entry.Open();
            stream.Write(media);
        }

        var bytes = buffer.ToArray();
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/media.docx", bytes, TestActor.Value));
        await using var package = Assert.IsType<ChunkMapStream>(await provider.Packages.OpenReadAsync(head.Package));
        Assert.All(package.ChunkMap.Slices, slice => Assert.True(slice.CanReuseObjectGroup));
        using var downloaded = new MemoryStream();
        await package.CopyToAsync(downloaded);
        Assert.Equal(bytes, downloaded.ToArray());
        Assert.Equal(bytes, (await StorageTestDocuments.GraphAsync(service, head)).Materialize());
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task LeafDataMayLookLikeACompleteOrMalformedNode(bool canonical, bool blobBacked)
    {
        byte[] malformed = [0x04, 0x61, 0x94, 0xEA];
        byte[] complete = WriteLeaf([1], canonical);
        foreach (var bytes in new[] { malformed, complete })
        {
            var file = new FileGraph(WriteLeaf(bytes, canonical), bytes, blobBacked);
            var map = file.BuildChunkMap(bytes.Length);
            var slice = Assert.Single(map.Slices);
            Assert.Equal(bytes.Length, slice.Length);
            Assert.Equal(Convert.ToHexStringLower(SHA256.HashData(bytes)), slice.DataSha256);
            Assert.Equal(file.ChildObject, slice.DataObjectId);
            Assert.Equal(file.ChildGroup, slice.DataGroupElement);
            Assert.Equal(file.ParentObject, slice.LeafNodeObjectId);
            Assert.Equal(file.ParentGroup, slice.LeafNodeGroupElement);
            Assert.False(slice.CanReuseObjectGroup);
            Assert.Equal(bytes, (await file.LoadAsync()).Materialize(bytes.Length));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task MalformedStructuralNodesStillFail(bool blobBacked)
    {
        byte[] malformed = [0x04, 0x61, 0x94, 0xEA];
        foreach (var file in new[]
        {
            new FileGraph(malformed, [1], blobBacked),
            new FileGraph(FsshttpdNodeSerializer.SerializeIntermediate((ulong)malformed.Length, []), malformed, blobBacked),
        })
        {
            Assert.Throws<InvalidDataException>(() => file.BuildChunkMap());
            await Assert.ThrowsAsync<InvalidDataException>(async () => (await file.LoadAsync()).Materialize());
        }
    }

    [Fact]
    public async Task LeafSizeAndQuotaAreEnforcedForRawData()
    {
        byte[] bytes = [0x04, 0x61, 0x94, 0xEA];
        var wrongSize = new FileGraph(WriteLeaf([1], canonical: false), bytes, blobBacked: false);
        var error = Assert.Throws<InvalidDataException>(() => wrongSize.BuildChunkMap());
        Assert.Contains("represents 1 bytes", error.Message);
        await Assert.ThrowsAsync<InvalidDataException>(async () => (await wrongSize.LoadAsync()).Materialize());

        var matchingSize = new FileGraph(WriteLeaf(bytes, canonical: false), bytes, blobBacked: true);
        Assert.Throws<GraphMaterializationLimitException>(() => matchingSize.BuildChunkMap(bytes.Length - 1));
        await Assert.ThrowsAsync<GraphMaterializationLimitException>(async () =>
            (await matchingSize.LoadAsync()).Materialize(bytes.Length - 1));
    }

    private static byte[] WriteLeaf(byte[] content, bool canonical)
    {
        var chunk = Assert.Single(FsshttpdChunker.Chunk(content));
        return canonical ? FsshttpdNodeSerializer.SerializeLeaf(chunk) : FsshttpdNodeSerializer.SerializeLegacyLeaf(chunk);
    }

    private sealed class FileGraph
    {
        private readonly DocumentPackageRoot root;
        private readonly Dictionary<ExtendedId, DataElement> elements;
        private readonly IndexedObjectBinding[] bindings;

        internal ExtendedId ParentObject { get; }
        internal ExtendedId ChildObject { get; }
        internal ExtendedId ParentGroup { get; }
        internal ExtendedId ChildGroup { get; }

        internal FileGraph(byte[] parent, byte[] child, bool blobBacked)
        {
            var scope = new IndexedGraphScope(Guid.NewGuid(), 1, 0);
            var cell = IndexedDocumentGraph.Capture(new CellId(GraphFixture.Id(21), GraphFixture.Id(22)));
            ParentObject = IndexedDocumentGraph.Capture(GraphFixture.Id(1));
            ChildObject = IndexedDocumentGraph.Capture(GraphFixture.Id(2));
            ParentGroup = IndexedDocumentGraph.Capture(GraphFixture.Id(3));
            ChildGroup = IndexedDocumentGraph.Capture(GraphFixture.Id(4));
            root = new(scope, IndexedDocumentGraph.Capture(GraphFixture.Id(7)), cell,
                IndexedDocumentGraph.Capture(GraphFixture.Id(8)), ParentObject);
            elements = [];
            bindings =
            [
                AddObject(ParentGroup, ParentObject, [IndexedDocumentGraph.Restore(ChildObject)], parent, GraphFixture.Id(5)),
                AddObject(ChildGroup, ChildObject, [], child, GraphFixture.Id(6)),
            ];

            IndexedObjectBinding AddObject(ExtendedId group, ExtendedId obj, ExGuid[] references,
                byte[] content, ExGuid candidateBlob)
            {
                var blob = blobBacked ? candidateBlob : null;
                if (blob is not null)
                {
                    elements.Add(IndexedDocumentGraph.Capture(blob), GraphFixture.Element(
                        DataElementType.ObjectDataBLOBDataElementData, blob,
                        writer => GraphFixture.Record(writer, StreamObjectTypeHeaderStart.ObjectDataBLOB, body => body.WriteBytes(content))));
                }

                elements.Add(group, WriteGroup(IndexedDocumentGraph.Restore(group), IndexedDocumentGraph.Restore(obj),
                    references, content, blob));
                return new(new(scope, cell, obj, 1), group, 0);
            }
        }

        internal FileChunkMap BuildChunkMap(long maxBytes = int.MaxValue)
        {
            var groups = new Dictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>>();
            var blobs = new Dictionary<ExtendedId, IndexedBlobMetadata>();
            var handles = new Dictionary<ExtendedId, ContentHandle>();
            foreach (var (id, element) in elements)
            {
                var metadata = IndexedDocumentGraph.ReadMetadata(root.Scope, element);
                if (metadata.BlobMetadata is { } blob)
                    blobs.Add(id, blob);
                else
                    groups.Add(id, metadata.Objects);
                var digest = Convert.ToHexStringLower(SHA256.HashData(element.Data!));
                handles.Add(id, new(digest, element.Data!.Length, digest));
            }
            return IndexedDocumentGraph.BuildFileChunkMap(root, bindings, groups, handles, blobs, maxBytes);
        }

        internal ValueTask<ResolvedFileGraph> LoadAsync() =>
            IndexedDocumentGraph.LoadFileAsync(root, bindings, (_, id, _) => ValueTask.FromResult(elements[id]));

        private static DataElement WriteGroup(ExGuid group, ExGuid obj, ExGuid[] references, byte[] content, ExGuid? blob) =>
            GraphFixture.Element(DataElementType.ObjectGroupDataElementData, group, writer =>
            {
                new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.ObjectGroupDeclarations, 0).Serialize(writer);
                GraphFixture.Record(writer, blob is null ? StreamObjectTypeHeaderStart.ObjectGroupObjectDeclare :
                    StreamObjectTypeHeaderStart.ObjectGroupObjectBLOBDataDeclaration, body =>
                {
                    obj.Serialize(body);
                    blob?.Serialize(body);
                    new Compact64bitInt(1).Serialize(body);
                    if (blob is null) new Compact64bitInt((ulong)content.Length).Serialize(body);
                    new Compact64bitInt((ulong)references.Length).Serialize(body);
                    new Compact64bitInt(0).Serialize(body);
                });
                new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.ObjectGroupDeclarations).Serialize(writer);

                new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.ObjectGroupData, 0).Serialize(writer);
                GraphFixture.Record(writer, blob is null ? StreamObjectTypeHeaderStart.ObjectGroupObjectData :
                    StreamObjectTypeHeaderStart.ObjectGroupObjectDataBLOBReference, body =>
                {
                    new Compact64bitInt((ulong)references.Length).Serialize(body);
                    foreach (var reference in references) reference.Serialize(body);
                    new Compact64bitInt(0).Serialize(body);
                    if (blob is null) new BinaryItem(content).Serialize(body);
                    else blob.Serialize(body);
                });
                new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.ObjectGroupData).Serialize(writer);
            });
    }
}
