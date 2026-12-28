using System.Buffers.Binary;
using System.IO.Compression;
using System.Security.Cryptography;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.Tests;

namespace CellBridge.Client.Tests;

public sealed class DocumentSessionDeltaGraphTests
{
    private static readonly CellBridgeActor Owner = new(new("owner", "owner", "owner"), CanCreate: true);
    private static readonly ExGuid FileRoot = new(2, StorageManifestBuilder.RootExtendedGuid);

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public async Task MixedGroupsKeepTheSelectedParentBindings(bool blob, bool shadowed)
    {
        var storage = new RecordingStore();
        var provider = new StorageProvider(new InMemoryDocumentRepository(storage), storage);
        var service = new CellBridgeDocumentService(provider);
        var (original, split) = MakeWorkbook("initial");
        var current = Assert.IsType<DocumentHead>(await service.CreateAsync("/book.xlsx", original, Owner));
        current = await PublishMixedGraphAsync(service, current, original, split, blob, shadowed);

        var resolved = await ResolveAsync(provider, current.Package.Root);
        Assert.Equal(shadowed ? 6 : 5, resolved.Bindings.Length);
        var transport = new InProcessCellBridgeTransport(new CellBridgeRequestProcessor(service), "https://host.test", Owner);
        await using var reader = await CellBridgeDocumentSession.OpenAsync(transport, new Uri("https://host.test/book.xlsx"),
            new() { Mode = CellBridgeDocumentSessionMode.Reader, EnableRealTime = false });
        Assert.Equal(original, reader.GetSnapshot().Package);
        await using var first = await OpenAsync(provider, current);
        var retained = first.ChunkMap.Slices[0];
        var changes = new[] { "first browser edit", "second browser edit" };
        foreach (var value in changes)
        {
            var (changed, offset) = MakeWorkbook(value);
            Assert.Equal(split, offset);
            Assert.Equal(original[..split], changed[..split]);
            var (saved, manifest) = await SaveDeltaAsync(service, current,
                [ZipSegment.FromParent(0, split), ZipSegment.FromBytes(changed.AsMemory(split))], changed.Length);

            Assert.DoesNotContain(retained.ElementHandle, storage.Opened);
            Assert.Equal(IndexedDocumentGraph.Restore(current.Package.Root.Revision), manifest.BaseRevision);
            Assert.Equal(2, manifest.ObjectGroups.Count);
            await using var after = await OpenAsync(provider, saved);
            Assert.Equal(retained, after.ChunkMap.Slices[0]);
            await AssertBytesAsync(after, changed);
            var fromWire = await ResolveAsync(provider, saved.Package.Root);
            Assert.Contains(fromWire.Bindings, binding =>
                binding.Key.ObjectId == retained.DataObjectId && binding.GroupElement == retained.DataGroupElement);
            Assert.Equal(changed, (await reader.SyncAsync()).Package);
            current = saved;
        }

        var (finalBytes, _) = MakeWorkbook(changes[^1]);
        var (detached, detachedManifest) = await SaveDeltaAsync(service, current,
            [ZipSegment.FromBytes(finalBytes.AsMemory(0, split)), ZipSegment.FromParent(split, finalBytes.Length - split)],
            finalBytes.Length);
        Assert.True(detachedManifest.BaseRevision.IsNull);
        Assert.Equal(5, (await ResolveAsync(provider, detached.Package.Root)).Bindings.Length);
        await using var detachedPackage = await OpenAsync(provider, detached);
        await AssertBytesAsync(detachedPackage, finalBytes);
    }

    [Theory]
    [InlineData(12)]
    [InlineData(65536)]
    public async Task PacksSmallXmlEdgesWithoutReadingRetainedLeavesOrMergingBinaryPartsAndTheDirectory(int payloadSize)
    {
        var storage = new RecordingStore();
        var provider = new StorageProvider(new InMemoryDocumentRepository(storage), storage);
        var service = new CellBridgeDocumentService(provider);
        var (original, split) = MakeWorkbook("initial");
        var current = Assert.IsType<DocumentHead>(await service.CreateAsync("/book.xlsx", original, Owner));
        (current, _) = await SaveDeltaAsync(service, current,
            [ZipSegment.FromBytes(original.AsMemory(0, split)), ZipSegment.FromBytes(original.AsMemory(split))], original.Length);
        await using var first = await OpenAsync(provider, current);
        var prefix = first.ChunkMap.Slices[0];
        var (changed, _) = MakeWorkbook(new string('x', payloadSize));
        int part = checked((int)first.ZipIndex!.Entries.Single(e => e.FullName == "test-change.txt").LocalHeaderOffset);
        int directory = checked((int)BinaryPrimitives.ReadUInt32LittleEndian(changed.AsSpan(changed.Length - 6)));
        const int edge = 24;
        Assert.Equal(original[..part], changed[..part]);
        var (saved, _) = await SaveDeltaAsync(service, current,
            [ZipSegment.FromParent(0, split + edge) with { CanPackXml = true },
             ZipSegment.FromBytes(changed.AsMemory(split + edge, 100)) with { CanPackXml = true },
             ZipSegment.FromBytes(changed.AsMemory(split + edge + 100, part - split - edge - 100)) with { CanPackXml = true },
             ZipSegment.FromBytes(changed.AsMemory(part, directory - part)),
             ZipSegment.FromBytes(changed.AsMemory(directory))], changed.Length);

        Assert.DoesNotContain(prefix.ElementHandle, storage.Opened);
        await using var after = await OpenAsync(provider, saved);
        Assert.Equal(prefix, after.ChunkMap.Slices[0]);
        Assert.Equal([split, part - split, directory - part, changed.Length - directory],
            after.ChunkMap.Slices.Select(slice => slice.Length));
        await AssertBytesAsync(after, changed);
    }

    [Fact]
    public async Task StandaloneChunksKeepRepeatedEditsIndependentOfEarlierRevisions()
    {
        var storage = new RecordingStore();
        var provider = new StorageProvider(new InMemoryDocumentRepository(storage), storage);
        var service = new CellBridgeDocumentService(provider);
        var (original, split) = MakeWorkbook("initial");
        var current = Assert.IsType<DocumentHead>(await service.CreateAsync("/book.xlsx", original, Owner));
        (current, _) = await SaveDeltaAsync(service, current,
            [ZipSegment.FromBytes(original.AsMemory(0, split)), ZipSegment.FromBytes(original.AsMemory(split))], original.Length);
        await using var first = await OpenAsync(provider, current);
        var retained = first.ChunkMap.Slices[0];

        foreach (var value in new[] { "one", "two", "three" })
        {
            var (changed, offset) = MakeWorkbook(value);
            Assert.Equal(split, offset);
            var (saved, manifest) = await SaveDeltaAsync(service, current,
                [ZipSegment.FromParent(0, split), ZipSegment.FromBytes(changed.AsMemory(split))], changed.Length);

            Assert.DoesNotContain(retained.ElementHandle, storage.Opened);
            Assert.True(manifest.BaseRevision.IsNull);
            Assert.Contains(IndexedDocumentGraph.Restore(retained.DataGroupElement), manifest.ObjectGroups);
            Assert.Equal(5, (await ResolveAsync(provider, saved.Package.Root)).Bindings.Length);
            await using var after = await OpenAsync(provider, saved);
            Assert.Equal(retained, after.ChunkMap.Slices[0]);
            await AssertBytesAsync(after, changed);
            current = saved;
        }
    }

    private static async Task<(DocumentHead Head, ProtocolRevisionRecord Manifest)> SaveDeltaAsync(
        CellBridgeDocumentService service, DocumentHead current, ZipSegment[] segments, int length)
    {
        await using var parent = await OpenAsync(service.Provider, current);
        using var edit = new CompositePackageStream(parent, segments, length, null);
        var index = await ReadIndexAsync(service, current);
        index.Data = StorageIndexPatch.Serialize(StorageIndexPatch.Read(index).Where(mapping => mapping.Revision is null));
        var storage = Assert.IsType<RecordingStore>(service.Provider.Content);
        storage.Opened.Clear();
        var (request, digest) = DocumentSessionGraph.CreateDeltaSave(index, IndexedDocumentGraph.Restore(current.Package.Root.Cell),
            edit, long.MaxValue, default);
        var saved = await SubmitAsync(service, current, request);
        Assert.Equal(DocumentSessionGraph.ComputeEditDigest(edit), digest);
        Assert.Equal(digest, saved.Package.PackageDigest);
        var manifest = Assert.Single(request.DataElementPackage!.DataElements,
            element => element.DataElementType == DataElementType.RevisionManifestDataElementData);
        return (saved, IndexedGraphRecords.ReadRevision(manifest));
    }

    private static async Task<DocumentHead> PublishMixedGraphAsync(CellBridgeDocumentService service, DocumentHead current,
        byte[] bytes, int split, bool blob, bool shadowed)
    {
        var expected = await ReadIndexAsync(service, current);
        var mappings = StorageIndexPatch.Read(expected);
        var cell = IndexedDocumentGraph.Restore(current.Package.Root.Cell);
        var space = Guid.NewGuid();
        ExGuid Id(uint value) => new(value, space);
        var selected = shadowed ? Id(8) : Id(2);
        var updates = new List<StorageIndexMapping>
        {
            new(StreamObjectTypeHeaderStart.StorageIndexCellMapping, null, cell, Id(3), new(space, 1)),
            new(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, Id(2), null, Id(4), new(space, 2)),
        };
        var firstBytes = bytes[..split];
        var secondBytes = bytes[split..];
        // Redirecting a leaf leaves its old data object in the inherited bindings.
        // Its bytes look like a malformed file node, but no selected object uses it.
        var previousTail = shadowed ? (byte[])secondBytes.Clone() : secondBytes;
        if (shadowed)
            new byte[] { 0x04, 0x61, 0x94, 0xEA }.CopyTo(previousTail, 0);
        var elements = new DataElementPackage
        {
            DataElements =
            {
                expected,
                StorageManifestBuilder.BuildCellManifestDataElement(Id(3), SerialNumber.Null, selected),
                StorageManifestBuilder.BuildRevisionManifestDataElement(Id(4), SerialNumber.Null,
                    Id(2), ExGuid.Null, FileRoot, Id(10), new[] { Id(5), Id(6) }),
                Group(Id(5),
                    new(Id(10), FsshttpdNodeSerializer.SerializeSimpleRoot((ulong)bytes.Length), [Id(11), Id(13)]),
                    new(Id(11), Leaf(firstBytes), [Id(12)]),
                    new(Id(12), shadowed ? new byte[split] : firstBytes, [], blob && !shadowed ? Id(15) : null)),
                Group(Id(6), new(Id(13), Leaf(previousTail), [Id(14)]), new(Id(14), previousTail, [])),
            },
        };
        if (blob)
            elements.DataElements.Add(GraphFixture.Element(DataElementType.ObjectDataBLOBDataElementData, Id(15),
                writer => GraphFixture.Record(writer, StreamObjectTypeHeaderStart.ObjectDataBLOB, body => body.WriteBytes(firstBytes))));
        if (shadowed)
        {
            updates.Add(new(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, selected, null, Id(9), new(space, 3)));
            elements.DataElements.Add(Group(Id(7), new Item(Id(12), firstBytes, [], blob ? Id(15) : null),
                new(Id(13), Leaf(secondBytes), [Id(16)]), new(Id(16), secondBytes, [])));
            elements.DataElements.Add(StorageManifestBuilder.BuildRevisionManifestDataElement(Id(9), SerialNumber.Null,
                selected, Id(2), FileRoot, Id(10), Id(7)));
        }
        elements.DataElements.Add(new(DataElementType.StorageIndexDataElementData, Id(1), SerialNumber.Null)
        {
            Data = StorageIndexPatch.Merge(mappings, updates),
        });
        return await SubmitAsync(service, current, new()
        {
            DataElementPackage = elements,
            SubRequests = { new(RequestTypes.PutChanges) { RequestId = 1, Data = new PutChangesSubRequestData
            {
                StorageIndex = Id(1), ExpectedStorageIndex = expected.DataElementExtendedGuid, Flags = 1,
            } } },
        });

        static byte[] Leaf(byte[] bytes) => FsshttpdNodeSerializer.SerializeSimpleLeaf(
            new(0, bytes, ExGuid.Null, SHA1.HashData(bytes)));
    }

    private static (byte[] Bytes, int Split) MakeWorkbook(string value)
    {
        using var template = new ZipArchive(new MemoryStream(OfficeDocumentTemplates.CreateExcelWorkbook()));
        using var output = new MemoryStream();
        int split = 0;
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            var first = template.GetEntry("[Content_Types].xml")!;
            Copy(first);
            split = checked((int)output.Position);
            foreach (var entry in template.Entries.Where(entry => entry != first))
                Copy(entry);
            var change = zip.CreateEntry("test-change.txt", CompressionLevel.NoCompression);
            change.LastWriteTime = new(2025, 1, 1, 0, 0, 0, TimeSpan.Zero);
            using var writer = new StreamWriter(change.Open());
            writer.Write(value);

            void Copy(ZipArchiveEntry entry)
            {
                var target = zip.CreateEntry(entry.FullName, CompressionLevel.NoCompression);
                target.LastWriteTime = new(2025, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var outputStream = target.Open();
                using var input = entry.Open();
                input.CopyTo(outputStream);
            }
        }
        return (output.ToArray(), split);
    }

    private static async Task<DataElement> ReadIndexAsync(CellBridgeDocumentService service, DocumentHead current)
    {
        var query = await service.ExecuteAsync(current.ResourceId, DocumentPartitionKind.FileContents, new()
        {
            SubRequests = { new(RequestTypes.QueryChanges) { RequestId = 1, Data = new QueryChangesSubRequestData() } },
        }, new Dictionary<string, string>(), Owner);
        Assert.False(Assert.Single(query.Response.SubResponses).Status);
        return Assert.Single(query.Response.DataElementPackage!.DataElements, element =>
            IndexedDocumentGraph.Capture(element.DataElementExtendedGuid) == current.Package.Root.StorageIndex);
    }

    private static async Task<DocumentHead> SubmitAsync(CellBridgeDocumentService service, DocumentHead current, FsshttpbCellRequest request)
    {
        var saved = await service.ExecuteAsync(current.ResourceId, DocumentPartitionKind.FileContents,
            request, new Dictionary<string, string>(), Owner);
        Assert.Null(saved.LockError);
        var response = Assert.Single(saved.Response.SubResponses);
        Assert.False(response.Status, response.Error?.ErrorMessage);
        Assert.Single(saved.AcceptedSaves);
        return saved.State;
    }

    private static async Task<ChunkMapStream> OpenAsync(StorageProvider provider, DocumentHead current) =>
        Assert.IsType<ChunkMapStream>(await provider.Packages.OpenReadAsync(current.Package));

    private static ValueTask<IndexedResolvedCell> ResolveAsync(StorageProvider provider, DocumentPackageRoot root) =>
        IndexedDocumentGraph.ResolveFileCellAsync(root.Scope, root.StorageIndex, root.Cell, root.Revision, provider.Documents);

    private static async Task AssertBytesAsync(Stream stream, byte[] expected)
    {
        using var output = new MemoryStream();
        await stream.CopyToAsync(output);
        Assert.Equal(expected, output.ToArray());
    }

    private sealed record Item(ExGuid Id, byte[] Bytes, ExGuid[] References, ExGuid? Blob = null);

    private static DataElement Group(ExGuid id, params Item[] items) =>
        GraphFixture.Element(DataElementType.ObjectGroupDataElementData, id, writer =>
        {
            new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.ObjectGroupDeclarations, 0).Serialize(writer);
            foreach (var item in items)
                GraphFixture.Record(writer, item.Blob is null ? StreamObjectTypeHeaderStart.ObjectGroupObjectDeclare :
                    StreamObjectTypeHeaderStart.ObjectGroupObjectBLOBDataDeclaration, body =>
                {
                    item.Id.Serialize(body);
                    item.Blob?.Serialize(body);
                    new Compact64bitInt(1).Serialize(body);
                    if (item.Blob is null) new Compact64bitInt((ulong)item.Bytes.Length).Serialize(body);
                    new Compact64bitInt((ulong)item.References.Length).Serialize(body);
                    new Compact64bitInt(0).Serialize(body);
                });
            new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.ObjectGroupDeclarations).Serialize(writer);
            new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.ObjectGroupData, 0).Serialize(writer);
            foreach (var item in items)
                GraphFixture.Record(writer, item.Blob is null ? StreamObjectTypeHeaderStart.ObjectGroupObjectData :
                    StreamObjectTypeHeaderStart.ObjectGroupObjectDataBLOBReference, body =>
                {
                    new Compact64bitInt((ulong)item.References.Length).Serialize(body);
                    foreach (var reference in item.References) reference.Serialize(body);
                    new Compact64bitInt(0).Serialize(body);
                    if (item.Blob is null) new BinaryItem(item.Bytes).Serialize(body);
                    else item.Blob.Serialize(body);
                });
            new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.ObjectGroupData).Serialize(writer);
        });

    private sealed class RecordingStore : IContentStore
    {
        private readonly InMemoryContentStore _inner = new();
        internal HashSet<ContentHandle> Opened { get; } = [];
        public bool Durable => _inner.Durable;
        public bool Shared => _inner.Shared;
        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default) =>
            _inner.WriteAsync(source, cancellationToken);
        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default)
        {
            Opened.Add(handle);
            return _inner.OpenReadAsync(handle, cancellationToken);
        }
    }
}
