using System.Buffers.Binary;
using System.Security.Cryptography;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.DependencyInjection;
using Xunit.Abstractions;
using static CellBridge.Tests.GraphFixture;
using static CellBridge.Tests.OneNoteEditFixture;

namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
public sealed class OneNoteSynchronizationTests(ITestOutputHelper output)
{
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task NativeQueriesReadOnlineRootsAfterPortabilityAndEnforceAccess(bool toc)
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var book = Guid.NewGuid();
        var section = Guid.NewGuid();
        var name = toc ? "Open Notebook.onetoc2" : "Team.one";
        var source = toc ? OneNoteOnlineFactory.CreateTableOfContents(name, [new("Team.one", section)], book)
            : OneNoteOnlineFactory.CreateSection(name, section, book);
        var url = "/shared/Notes/" + Uri.EscapeDataString(name);
        var initial = Assert.IsType<DocumentHead>(await service.CreateOneNoteFileAsync(url, source, TestActor.Value));
        Assert.True(initial.Package.IsOneNoteOnline);
        Assert.Null(await service.CreateOneNoteFileAsync(url, source, TestActor.Value));
        var expected = OneNoteOnlineStore.Read(source);
        var header = source.Roots.Single(r => !r.Cell.Equals(expected.DataCell)).Cell;
        var query = await Query(service, initial, TestActor.Value, header);
        var data = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(query.SubResponses).Data);
        Assert.Equal(expected.Header, OneNoteOnlineStore.ReadHeaderCell(query.DataElementPackage!.DataElements, data.StorageIndexExtendedGuid));
        var stranger = new CellBridgeActor(new("tests:other", "other", "Other"));
        var denied = await Query(service, initial, stranger);
        Assert.True(Assert.Single(denied.SubResponses).Status);
        Assert.Empty(denied.DataElementPackage?.DataElements ?? []);
        var unsupported = await Query(service, initial, TestActor.Value, new(new(1, Guid.NewGuid()), new(1, Guid.NewGuid())));
        Assert.True(Assert.Single(unsupported.SubResponses).Status);
        using var files = new PortabilityTests.TemporaryFiles();
        var target = StorageTestDocuments.Memory();
        await new PortableArchive().MigrateAsync(provider, target, files.Path("online.zip"), PortabilityTests.Context);
        var reopened = await Query(new(target), initial, TestActor.Value);
        var result = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(reopened.SubResponses).Data);
        Assert.Equal(source.StorageIndex, result.StorageIndexExtendedGuid);
        var graph = GenericPartitionGraphSnapshot.Create(reopened.DataElementPackage!.DataElements, result.StorageIndexExtendedGuid);
        var actual = OneNoteOnlineStore.Read(graph);
        Assert.Equal(expected.Header, actual.Header);
        Assert.Equal(expected.DataCell, actual.DataCell);
        Assert.Equal(expected.ContentRoot, actual.ContentRoot);
        Assert.Equal(expected.Kind, actual.Kind);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task NativePageCommitsSurviveReopenAndAreFencedByAccessLockRevisionAndRetryIdentity(bool postgreSql)
    {
        await using var scope = ProtocolExecutionTestProvider.Create(postgreSql);
        var service = new CellBridgeDocumentService(scope.Provider);
        var fixture = new SectionEdit(withHistory: true);
        var initial = (await service.CreateOneNoteFileAsync($"/shared/{Guid.NewGuid():N}/Notes.one",
            fixture.Before.Graph, TestActor.Value))!;
        var id = initial.ResourceId;
        var link = Upload([fixture.SectionMapping, fixture.SectionRevisionMapping], [],
            fixture.SectionRevision, fixture.SectionGroup, fixture.SectionHead);
        var page = Upload([fixture.PageMapping, fixture.PageRevisionMapping], [],
            fixture.PageRevision, fixture.PageGroup, fixture.PageHead);

        var stranger = new CellBridgeActor(new("tests:other", "other", "Other"));
        Assert.Empty((await Put(link, stranger)).AcceptedSaves);
        var locks = new SharedDocumentLocks(service);
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, "other", TestActor.Value)).Success);
        var locked = await Put(link);
        Assert.Empty(locked.AcceptedSaves);
        Assert.NotNull(locked.LockError);
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Release, "other", TestActor.Value)).Success);
        Assert.Equal(initial.LatestRevisionNumber, (await service.GetDocumentMetadataAsync(id, TestActor.Value))!.LatestRevisionNumber);

        // An echo gets a receipt without publishing a new revision.
        var graph = fixture.Before.Graph;
        var index = graph.Elements.Single(e => e.DataElementExtendedGuid.Equals(graph.StorageIndex));
        var echo = (new PutChangesSubRequestData { StorageIndex = graph.StorageIndex,
            ExpectedStorageIndex = graph.StorageIndex }, new[] { index });
        var unchanged = await Put(echo);
        Assert.False(Assert.Single(unchanged.AcceptedSaves).IsReplay);
        Assert.Equal(initial.LatestRevisionNumber, unchanged.State.LatestRevisionNumber);
        Assert.True(Assert.Single((await Put(echo)).AcceptedSaves).IsReplay);

        var first = await Put(link);
        Assert.False(Assert.Single(first.AcceptedSaves).IsReplay);
        var ack = Assert.IsType<PutChangesSubResponseData>(Assert.Single(first.Response.SubResponses).Data);
        Assert.NotNull(ack.KnowledgeBytes);
        Assert.NotNull(ack.SerialNumberReassignAllBytes);
        Assert.NotEmpty(ack.KnowledgeBytes);
        Assert.NotEmpty(ack.SerialNumberReassignAllBytes);
        Assert.Equal(initial.LatestRevisionNumber + 1, first.State.LatestRevisionNumber);
        service = new(scope.Provider);
        var retry = await Put(link);
        Assert.True(Assert.Single(retry.AcceptedSaves).IsReplay);
        Assert.Equal(first.State.LatestRevisionNumber, retry.State.LatestRevisionNumber);
        Assert.Equal(ack.KnowledgeBytes, Assert.IsType<PutChangesSubResponseData>(
            Assert.Single(retry.Response.SubResponses).Data).KnowledgeBytes);
        var paged = await Put(page);
        Assert.False(Assert.Single(paged.AcceptedSaves).IsReplay);
        Assert.Equal(first.State.LatestRevisionNumber + 1, paged.State.LatestRevisionNumber);
        Assert.Empty((await Put(link)).AcceptedSaves);
        var resource = new DocumentIdentity.Resource(id);
        var pending = await service.ReadOneNoteFileAsync(resource, null, TestActor.Value);
        Assert.Equal(fixture.History, Assert.Single(pending.PendingCells));
        var complete = await Put(fixture.HistoryUpload());
        Assert.False(Assert.Single(complete.AcceptedSaves).IsReplay);
        Assert.Equal(paged.State.LatestRevisionNumber + 1, complete.State.LatestRevisionNumber);
        await Assert.ThrowsAsync<InvalidOperationException>(() => service.RestoreRevisionAsync(id,
            paged.State.LatestRevisionNumber, complete.State.LatestRevisionNumber, "partial", TestActor.Value).AsTask());
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() =>
            service.ReadOneNoteFileAsync(resource, null, stranger).AsTask());

        var saved = await Read();
        Assert.Equal(3, saved.DataCells.Count);
        Assert.Empty(saved.PendingCells);
        Assert.Contains(fixture.Page, saved.DataCells);
        var originalMapping = ReadMappings(saved.Graph).Single(m => fixture.Page.Equals(m.Cell));
        var edit = Edit("Saved edit");
        var competing = Edit("Concurrent edit");
        var edited = await Put(edit);
        Assert.False(Assert.Single(edited.AcceptedSaves).IsReplay);
        var conflict = await Put(competing);
        Assert.True(Assert.Single(conflict.Response.SubResponses).Status);
        Assert.Empty(conflict.AcceptedSaves);
        var updated = await Read();
        Assert.Equal(Properties([], [], (0x1C001C22, Atom("Saved edit"))), TextOf(updated));
        Assert.NotEqual(saved.Graph.StorageIndex, updated.Graph.StorageIndex);
        await Assert.ThrowsAsync<InvalidOperationException>(() => service.SaveWholeFileIfCurrentAsync(id,
            new MemoryStream(OneNoteOnlinePackage.Encode(saved.Graph)), "replace", TestActor.Value,
            edited.State.LifecycleGeneration, edited.State.LatestRevisionNumber).AsTask());
        var restored = await service.RestoreRevisionAsync(id, complete.State.LatestRevisionNumber,
            edited.State.LatestRevisionNumber, "restore", TestActor.Value);
        Assert.True(restored.Revision.Package.IsOneNoteOnline);
        Assert.Equal(TextOf(saved), TextOf(await Read()));
        Assert.Empty((await Put(edit)).AcceptedSaves);

        byte[] TextOf(OneNoteOnlineStore store) => store.Graph.GetObjectPartitions(fixture.Page, fixture.Text)
            .Single(p => p.Declaration.PartitionId == 1).Content;

        (PutChangesSubRequestData, DataElement[]) Edit(string text)
        {
            var group = Group(NewId(), new Item(fixture.Text, 1, Properties([], [], (0x1C001C22, Atom(text)))));
            var revision = NewId();
            var record = Revision(NewId(), revision, fixture.PageRevisionMapping.Revision!, group.DataElementExtendedGuid);
            var head = Cell(NewId(), revision);
            return Upload([CellMapping(fixture.Page, head), RevisionMapping(revision, record)],
                [originalMapping], record, group, head);
        }

        async Task<OneNoteOnlineStore> Read()
        {
            var result = await Query(new(scope.Provider), initial, TestActor.Value);
            var response = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(result.SubResponses).Data);
            return OneNoteOnlineStore.Read(GenericPartitionGraphSnapshot.Create(
                result.DataElementPackage!.DataElements, response.StorageIndexExtendedGuid));
        }

        async Task<CellExecution> Put((PutChangesSubRequestData Put, DataElement[] Elements) upload, CellBridgeActor? actor = null)
        {
            var request = new FsshttpbCellRequest { DataElementPackage = new() { DataElements = [.. upload.Elements] } };
            request.SubRequests.Add(new(RequestTypes.PutChanges) { RequestId = 7, Data = upload.Put });
            return await service.ExecuteAsync(id, DocumentPartitionKind.FileContents, request,
                new Dictionary<string, string>(), actor ?? TestActor.Value);
        }
    }

    [Fact]
    public async Task CreationRejectsCrossFormatAndMalformedOnlinePackages()
    {
        var service = new CellBridgeDocumentService(StorageTestDocuments.Memory());
        var section = OneNoteOnlineFactory.CreateSection("Notes.one");
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            service.CreateOneNoteFileAsync("/Open%20Notebook.onetoc2", section, TestActor.Value).AsTask());
        await Assert.ThrowsAsync<ArgumentException>(() =>
            service.CreateOneNoteFileAsync("/notes.md", section, TestActor.Value).AsTask());
        // Even an unreferenced BLOB can be returned by an unscoped query.
        var malformed = new DataElement(DataElementType.ObjectDataBLOBDataElementData, NewId(), SerialNumber.Null)
        {
            Data = section.Elements.Single(e => e.DataElementType == DataElementType.StorageManifestDataElementData).Data,
        };
        var badGraph = GenericPartitionGraphSnapshot.Create(section.Elements.Append(malformed), section.StorageIndex);
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            service.CreateOneNoteFileAsync("/invalid.one", badGraph, TestActor.Value).AsTask());
        var legacy = new BinaryWriterEx();
        legacy.WriteBytes("CellBridge\0ONESTORE\x01"u8);
        badGraph.StorageIndex.Serialize(legacy);
        new DataElementPackage { DataElements = [.. badGraph.Elements] }.Serialize(legacy);
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            service.CreateAsync("/invalid-v1.one", legacy.ToArray(), TestActor.Value).AsTask());
        var bytes = OneNoteOnlinePackage.Encode(section);
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            service.CreateAsync("/wrong.one", [..bytes, 1], TestActor.Value).AsTask());
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            service.CreateAsync("/short.one", bytes[..^1], TestActor.Value).AsTask());
    }

    [Fact]
    public async Task OnlinePackageValidatesFileDataOffsetAndReadsV2Directory()
    {
        var limits = new StorageLimits();
        var section = OneNoteOnlineFactory.CreateSection("Notes.one");
        var body = new BinaryWriterEx();
        new BinaryItem("attachment"u8.ToArray()).Serialize(body);
        var blob = StorageManifestBuilder.BuildObjectDataBlobDataElement(NewId(), SerialNumber.Null, body.ToArray());
        var graph = GenericPartitionGraphSnapshot.Create(section.Elements.Append(blob), section.StorageIndex);
        var bytes = OneNoteOnlinePackage.Encode(graph);
        int metadataLength = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(20));
        int blobStart = 28 + metadataLength;
        int offsetField = blobStart - sizeof(int);
        int fileDataOffset = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(offsetField));
        Assert.Equal("attachment"u8.ToArray(), bytes[(blobStart + fileDataOffset)..]);
        using var source = new MemoryStream(bytes, writable: false);

        var legacy = RemoveFileDataOffsets(bytes);
        using var legacySource = new MemoryStream(legacy, writable: false);
        var v2 = await OneNoteOnlinePackage.ReadMetadataAsync(legacySource, ".one", limits, default);
        Assert.Null(v2.Graph.Elements.Single(element => element.DataElementExtendedGuid.Equals(blob.DataElementExtendedGuid)).Data);
        var full = await OneNoteOnlinePackage.ReadAsync(legacySource, ".one", limits, default);
        Assert.Equal(blob.Data, full.Graph.Elements.Single(element => element.DataElementExtendedGuid.Equals(blob.DataElementExtendedGuid)).Data);

        BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(offsetField), blob.Data!.Length + 1);
        await Assert.ThrowsAsync<InvalidDataException>(async () =>
            await OneNoteOnlinePackage.ReadMetadataAsync(source, ".one", limits, default));
        BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(offsetField), fileDataOffset + 1);
        await Assert.ThrowsAsync<InvalidDataException>(async () =>
            await OneNoteOnlinePackage.ReadAsync(source, ".one", limits, default));
        BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(offsetField), -2);
        var loadError = await Assert.ThrowsAsync<InvalidDataException>(async () =>
            await OneNoteOnlinePackage.ReadAsync(source, ".one", limits, default));
        Assert.Contains("file data offset disagrees", loadError.Message);

        // Store the tampered package with matching chunk digests so the native
        // query reaches the deferred BLOB offset validation.
        var provider = StorageTestDocuments.Memory();
        var prepared = await IndexedDocumentPublicationBuilder.CreateAsync(Guid.NewGuid(), "/tampered.bin", bytes,
            DocumentSecurity.Create(TestActor.Value.Identity), provider.Content, provider.Limits);
        var package = prepared.Head.Package with { IsOpaqueHostContent = false, IsOneNoteOnline = true, HostFileExtension = ".one" };
        const string path = "/tampered.one";
        var head = prepared.Head with { Path = path, PathKey = StorageIds.PathKey(path), Package = package };
        Assert.True((await provider.Documents.CreateAsync(prepared with
        {
            Head = head,
            InitialRevision = prepared.InitialRevision with { Package = package },
        })).Created);
        var queryError = await Assert.ThrowsAsync<StorageCorruptionException>(() => Query(new(provider), head, TestActor.Value));
        Assert.Contains("file data offset disagrees", queryError.Message);
    }

    [Fact]
    public async Task V3NonFileBlobDoesNotNeedAnExportProbe()
    {
        var section = OneNoteOnlineFactory.CreateSection("Notes.one");
        var blob = StorageManifestBuilder.BuildObjectDataBlobDataElement(NewId(), SerialNumber.Null, [0, 1]);
        var graph = GenericPartitionGraphSnapshot.Create(section.Elements.Append(blob), section.StorageIndex);
        var bytes = OneNoteOnlinePackage.Encode(graph);
        int blobStart = 28 + BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(20));
        Assert.Equal(-2, BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(blobStart - sizeof(int))));
        using var source = new MemoryStream(bytes, writable: false);
        var limits = new StorageLimits();
        await OneNoteOnlinePackage.ReadAsync(source, ".one", limits, default);
        var store = await OneNoteOnlinePackage.ReadMetadataAsync(source, ".one", limits, default);
        source.Position = 0;
        var seed = Guid.NewGuid();
        var standalone = await OneNoteStandaloneWriter.BuildAsync(store, source, seed);
        Assert.Equal(0, source.Position);
        Assert.Equal(OneNoteStandaloneWriter.Write(OneNoteOnlineStore.Read(section), seed), standalone.ToArray());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task V3DownloadsRejectAnAttachmentOffsetThatDisagreesWithItsEnvelope(bool appearsEmpty)
    {
        var (graph, _, _, _, _, _) = CreateHeavyAttachmentSection(1, 64 * 1024);
        var seed = Guid.NewGuid();
        var expected = OneNoteStandaloneWriter.Write(OneNoteOnlineStore.Read(graph), seed);
        var fileDataHeader = new Guid("BDE316E7-2665-4511-A4C4-8D4D0B7A9EAC").ToByteArray();
        int attachmentHeader = expected.AsSpan().IndexOf(fileDataHeader);
        Assert.True(attachmentHeader >= 1024);
        int rangeStart = attachmentHeader + 36;
        const int rangeLength = 64;

        var bytes = OneNoteOnlinePackage.Encode(graph);
        int blobStart = 28 + BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(20));
        var fileDataOffset = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(blobStart - sizeof(int)));
        BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(blobStart - sizeof(int)),
            appearsEmpty ? bytes.Length - blobStart : fileDataOffset + 16);

        var provider = StorageTestDocuments.Memory();
        using var source = new MemoryStream(bytes, writable: false);
        var store = await OneNoteOnlinePackage.ReadMetadataAsync(source, ".one", provider.Limits, default);
        var export = await OneNoteStandaloneWriter.BuildAsync(store, source, seed);
        Assert.Throws<InvalidDataException>(() => export.ToArray());
        using var directBody = new MemoryStream();
        await Assert.ThrowsAsync<InvalidDataException>(() => export.WriteRangeAsync(rangeStart, rangeLength, directBody).AsTask());
        Assert.Equal(0, directBody.Length);

        var identity = await StoreTamperedOneNotePackageAsync(provider, bytes);
        await using var services = new ServiceCollection().AddLogging().BuildServiceProvider();
        var service = new CellBridgeDocumentService(provider);
        await CheckDownloadAsync(null);
        await CheckDownloadAsync($"bytes={rangeStart}-{rangeStart + rangeLength - 1}");

        async Task CheckDownloadAsync(string? range)
        {
            using var body = new MemoryStream();
            var request = new DefaultHttpContext { RequestServices = services };
            request.Request.Method = HttpMethods.Get;
            if (range is not null) request.Request.Headers.Range = range;
            request.Response.Body = body;

            var result = await CellBridge.AspNetCore.DocumentDelivery.SendAsync(request, service, TestActor.Value, identity);
            await result.ExecuteAsync(request);
            Assert.Equal(StatusCodes.Status422UnprocessableEntity, request.Response.StatusCode);
            Assert.Null(request.Response.ContentLength);
            Assert.Equal(0, body.Length);
        }
    }

    [Theory]
    [InlineData(false, 128 * 1024 + 17, false)]
    [InlineData(true, 128 * 1024 + 17, false)]
    [InlineData(false, 0, true)]
    [InlineData(true, 0, true)]
    [InlineData(true, 128 * 1024 + 17, true)]
    public async Task V3FullDownloadsRejectAnAttachmentDigestMismatch(bool duplicate, int blobSize, bool corruptDirectoryDigest)
    {
        var (graph, _, _, _, _, _) = CreateHeavyAttachmentSection(duplicate ? 2 : 1, blobSize, sharedFileDataId: duplicate);
        var seed = Guid.NewGuid();
        var expected = OneNoteStandaloneWriter.Write(OneNoteOnlineStore.Read(graph), seed);
        var fileDataHeader = new Guid("BDE316E7-2665-4511-A4C4-8D4D0B7A9EAC").ToByteArray();
        int attachmentHeader = expected.AsSpan().IndexOf(fileDataHeader);
        Assert.True(attachmentHeader >= 1024);
        int rangeStart = attachmentHeader + 36;

        var bytes = OneNoteOnlinePackage.Encode(graph);
        var entry = ReadLastV3BlobEntry(bytes);
        int fileDataOffset = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(entry.OffsetField));
        Assert.Equal(blobSize, entry.Length - fileDataOffset);
        if (corruptDirectoryDigest)
            bytes[entry.OffsetField - SHA256.HashSizeInBytes] ^= 0xFF;
        else
            bytes[entry.Start + fileDataOffset + (blobSize / 2)] ^= 0xFF;

        var provider = StorageTestDocuments.Memory();
        using var source = new MemoryStream(bytes, writable: false);
        var store = await OneNoteOnlinePackage.ReadMetadataAsync(source, ".one", provider.Limits, default);
        var export = await OneNoteStandaloneWriter.BuildAsync(store, source, seed);
        const string errorMessage = "OneNote BLOB payload disagrees with its directory digest.";
        Assert.Equal(errorMessage, Assert.Throws<InvalidDataException>(() => export.ToArray()).Message);

        // A complete read may have emitted earlier chunks. It must withhold the last one.
        const int chunkSize = 64 * 1024;
        int bytesBeforeLastChunk = blobSize == 0 ? 0 : ((blobSize - 1) / chunkSize) * chunkSize;
        using var directBody = new MemoryStream();
        var rangeError = await Assert.ThrowsAsync<InvalidDataException>(() =>
            export.WriteRangeAsync(0, export.Length, directBody).AsTask());
        Assert.Equal(errorMessage, rangeError.Message);
        Assert.Equal(rangeStart + bytesBeforeLastChunk, directBody.Length);

        var identity = await StoreTamperedOneNotePackageAsync(provider, bytes);
        await using var services = new ServiceCollection().AddLogging().BuildServiceProvider();
        var request = new DefaultHttpContext { RequestServices = services };
        request.Request.Method = HttpMethods.Get;
        using var body = new MemoryStream();
        request.Response.Body = body;
        var getError = await Assert.ThrowsAsync<InvalidDataException>(() =>
            CellBridge.AspNetCore.DocumentDelivery.SendAsync(request, new(provider), TestActor.Value, identity));
        Assert.Equal(errorMessage, getError.Message);
        Assert.Equal(expected.LongLength, request.Response.ContentLength);
        Assert.Equal(rangeStart + bytesBeforeLastChunk, body.Length);
    }

    [Fact]
    public async Task V3DownloadsRejectADuplicateAttachmentOffsetThatMakesItAppearEmpty()
    {
        var (graph, _, _, _, _, _) = CreateHeavyAttachmentSection(2, 0, sharedFileDataId: true, lastBlobSize: 64);
        var bytes = OneNoteOnlinePackage.Encode(graph);
        var entry = ReadLastV3BlobEntry(bytes);
        Assert.Equal(64, entry.Length - BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(entry.OffsetField)));
        BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(entry.OffsetField), entry.Length);

        var provider = StorageTestDocuments.Memory();
        using var source = new MemoryStream(bytes, writable: false);
        var store = await OneNoteOnlinePackage.ReadMetadataAsync(source, ".one", provider.Limits, default);
        var error = await Assert.ThrowsAsync<InvalidDataException>(() =>
            OneNoteStandaloneWriter.BuildAsync(store, source, Guid.NewGuid()).AsTask());
        Assert.Equal("OneNote BLOB file data offset disagrees with its directory entry.", error.Message);

        var identity = await StoreTamperedOneNotePackageAsync(provider, bytes);
        await using var services = new ServiceCollection().AddLogging().BuildServiceProvider();
        var service = new CellBridgeDocumentService(provider);
        foreach (var method in new[] { HttpMethods.Head, HttpMethods.Get })
        {
            var request = new DefaultHttpContext { RequestServices = services };
            request.Request.Method = method;
            using var body = new MemoryStream();
            request.Response.Body = body;
            var result = await CellBridge.AspNetCore.DocumentDelivery.SendAsync(request, service, TestActor.Value, identity);
            await result.ExecuteAsync(request);
            Assert.Equal(StatusCodes.Status422UnprocessableEntity, request.Response.StatusCode);
            Assert.Null(request.Response.ContentLength);
            Assert.Equal(0, body.Length);
        }
    }

    private static (int Start, int Length, int OffsetField) ReadLastV3BlobEntry(byte[] bytes)
    {
        const int headerLength = 28;
        int metadataLength = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(20));
        int count = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(24));
        var directory = new BinaryReaderEx(bytes, headerLength, metadataLength);
        ExGuid.Deserialize(directory);
        DataElementPackage.Deserialize(directory);

        (int Start, int Length, int OffsetField) last = default;
        for (int i = 0; i < count; i++)
        {
            ExGuid.Deserialize(directory);
            SerialNumber.Deserialize(directory);
            int start = checked((int)directory.ReadInt64());
            int length = directory.ReadInt32();
            directory.ReadBytes(SHA256.HashSizeInBytes);
            last = (start, length, directory.Position);
            directory.ReadInt32();
        }
        Assert.Equal(headerLength + metadataLength, directory.Position);
        return last;
    }

    private static async Task<DocumentIdentity.Resource> StoreTamperedOneNotePackageAsync(StorageProvider provider, byte[] bytes)
    {
        // Publish opaque bytes first so the chunk digests match the modified package.
        var prepared = await IndexedDocumentPublicationBuilder.CreateAsync(Guid.NewGuid(), "/tampered.bin", bytes,
            DocumentSecurity.Create(TestActor.Value.Identity), provider.Content, provider.Limits);
        var package = prepared.Head.Package with { IsOpaqueHostContent = false, IsOneNoteOnline = true, HostFileExtension = ".one" };
        const string path = "/tampered.one";
        var head = prepared.Head with { Path = path, PathKey = StorageIds.PathKey(path), Package = package };
        Assert.True((await provider.Documents.CreateAsync(prepared with
        {
            Head = head,
            InitialRevision = prepared.InitialRevision with { Package = package },
        })).Created);
        return new(head.ResourceId);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task AttachmentOffsetsKeepHeadAndRangeRequestsBounded(bool legacy)
    {
        const int blobCount = 10;
        const int blobSize = 1024 * 1024;
        const int rangeLength = 64 * 1024;
        var (graph, _, _, _, _, _) = CreateHeavyAttachmentSection(blobCount, blobSize);
        var counting = new CountingOneNoteContentStore(new CellBridge.Storage.InMemory.InMemoryContentStore());
        var provider = new StorageProvider(new CellBridge.Storage.InMemory.InMemoryDocumentRepository(counting), counting);
        await using var services = new ServiceCollection().AddCellBridge(provider, requireDurability: false,
            configure: options => options.EnableOfficeRealTime = false).BuildServiceProvider();
        var service = services.GetRequiredService<CellBridgeDocumentService>();
        var bytes = OneNoteOnlinePackage.Encode(graph);
        if (legacy) bytes = RemoveFileDataOffsets(bytes);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/Notebook/Heavy.one", bytes, TestActor.Value));
        Assert.True(head.Package.IsOneNoteOnline);
        await using var stored = Assert.IsType<ChunkMapStream>(await provider.Packages.OpenReadAsync(head.Package));
        var attachmentReadSizes = stored.ChunkMap.Slices.Where(slice => slice.Length >= blobSize)
            .Select(slice => slice.ElementHandle.Length).ToArray();
        Assert.Equal(blobCount, attachmentReadSizes.Length);
        var identity = new DocumentIdentity.Resource(head.ResourceId);
        var seed = new Guid(Convert.FromHexString(head.Package.ContentSha256!.AsSpan(0, 32)));
        var expected = OneNoteStandaloneWriter.Write(OneNoteOnlineStore.Read(graph), seed);

        counting.Reset();
        await CheckHeadAsync();
        long coldHeadBytes = counting.BytesRead;
        output.WriteLine($"Cold HEAD read {coldHeadBytes} storage bytes.");
        if (legacy)
            Assert.True(coldHeadBytes >= (long)blobCount * blobSize);
        else
            Assert.InRange(coldHeadBytes, 1, 32 * 1024 - 1);

        counting.Reset();
        await CheckHeadAsync();
        long metadataBytes = counting.BytesRead;
        int metadataReads = counting.ReadCount;
        output.WriteLine($"Warm HEAD read {metadataBytes} storage bytes.");
        Assert.InRange(metadataBytes, 1, 32 * 1024 - 1);

        // Select a range well inside the first standalone file data store object.
        var fileDataHeader = new Guid("BDE316E7-2665-4511-A4C4-8D4D0B7A9EAC").ToByteArray();
        int attachmentHeader = expected.AsSpan().IndexOf(fileDataHeader);
        Assert.InRange(attachmentHeader, 1024, expected.Length - blobSize - 36);
        int start = attachmentHeader + 36 + rangeLength;
        int end = start + rangeLength - 1;
        using var body = new MemoryStream();
        var range = new DefaultHttpContext { RequestServices = services };
        range.Request.Method = HttpMethods.Get;
        range.Request.Headers.Range = $"bytes={start}-{end}";
        range.Response.Body = body;

        counting.Reset();
        await CellBridge.AspNetCore.DocumentDelivery.SendAsync(range, service, TestActor.Value, identity);
        Assert.Equal(StatusCodes.Status206PartialContent, range.Response.StatusCode);
        Assert.Equal(head.Etag, range.Response.Headers.ETag.ToString());
        Assert.Equal(rangeLength, range.Response.ContentLength);
        Assert.Equal($"bytes {start}-{end}/{expected.Length}", range.Response.Headers.ContentRange.ToString());
        Assert.Equal(expected.AsSpan(start, rangeLength).ToArray(), body.ToArray());
        Assert.Equal(metadataReads + 1, counting.ReadCount);
        // The content store reads the whole encoded element, including its framing.
        Assert.Contains(counting.BytesRead - metadataBytes, attachmentReadSizes);
        output.WriteLine($"64 KiB GET range read {counting.BytesRead} storage bytes.");

        async Task CheckHeadAsync()
        {
            using var headBody = new MemoryStream();
            var request = new DefaultHttpContext { RequestServices = services };
            request.Request.Method = HttpMethods.Head;
            request.Response.Body = headBody;
            await CellBridge.AspNetCore.DocumentDelivery.SendAsync(request, service, TestActor.Value, identity);
            Assert.Equal(StatusCodes.Status200OK, request.Response.StatusCode);
            Assert.Equal(head.Etag, request.Response.Headers.ETag.ToString());
            Assert.Equal(expected.LongLength, request.Response.ContentLength);
            Assert.Equal(0, headBody.Length);
        }
    }

    private static byte[] RemoveFileDataOffsets(byte[] v3)
    {
        const int headerLength = 28;
        int metadataLength = BinaryPrimitives.ReadInt32LittleEndian(v3.AsSpan(20));
        int blobCount = BinaryPrimitives.ReadInt32LittleEndian(v3.AsSpan(24));
        int removedBytes = blobCount * sizeof(int);
        int payloadStart = headerLength + metadataLength;
        var directory = new BinaryReaderEx(v3, headerLength, metadataLength);
        ExGuid.Deserialize(directory);
        DataElementPackage.Deserialize(directory);

        var legacy = new BinaryWriterEx();
        legacy.WriteBytes("CellBridge\0ONESTORE\x02"u8);
        legacy.WriteInt32(metadataLength - removedBytes);
        legacy.WriteInt32(blobCount);
        legacy.WriteBytes(v3.AsSpan(headerLength, directory.Position - headerLength));
        for (int i = 0; i < blobCount; i++)
        {
            ExGuid.Deserialize(directory).Serialize(legacy);
            SerialNumber.Deserialize(directory).Serialize(legacy);
            legacy.WriteInt64(directory.ReadInt64() - removedBytes);
            legacy.WriteInt32(directory.ReadInt32());
            legacy.WriteBytes(directory.ReadBytes(SHA256.HashSizeInBytes));
            directory.ReadInt32();
        }
        Assert.Equal(payloadStart, directory.Position);
        legacy.WriteBytes(v3.AsSpan(payloadStart));
        return legacy.ToArray();
    }

    [Fact]
    public async Task HeavyAttachmentSectionKeepsHeaderQueryDeltaQueryAndPageEditBoundedToTouchedBytes()
    {
        const int blobCount = 10;
        const int blobSize = 1024 * 1024;
        var (built, section, page, pageRevision, text, containerId) = CreateHeavyAttachmentSection(blobCount, blobSize);
        var elements = built.Elements;

        var counting = new CountingOneNoteContentStore(new CellBridge.Storage.InMemory.InMemoryContentStore());
        var provider = new StorageProvider(new CellBridge.Storage.InMemory.InMemoryDocumentRepository(counting), counting);
        var service = new CellBridgeDocumentService(provider);
        var head = Assert.IsType<DocumentHead>(await service.CreateOneNoteFileAsync("/shared/Notebook/Heavy.one", built, TestActor.Value));
        var headerCell = built.Roots.Single(r => !r.Cell.Equals(section)).Cell;

        // 1) Scoped header query must not read any attachment BLOBs.
        counting.Reset();
        var headerResp = await Query(service, head, TestActor.Value, headerCell);
        Assert.False(Assert.Single(headerResp.SubResponses).Status);
        Assert.True(counting.BytesRead < 128 * 1024, $"Scoped header query read {counting.BytesRead} bytes on a 10 MiB .one section.");

        // 2) Delta query with current knowledge must not read any attachment BLOBs.
        await using var spool = new QueryResponseSpool(maximumBytes: 16 * 1024 * 1024);
        var empty = spool.Mark();
        var fullResp = await Query(service, head, TestActor.Value, spool: spool);
        var firstPage = spool.Mark();
        var repeated = await Query(service, head, TestActor.Value, spool: spool);
        Assert.False(Assert.Single(repeated.SubResponses).Status);
        Assert.Equal(firstPage, spool.Mark());
        await spool.FlushAsync(default);
        var attachments = fullResp.DataElementPackage!.DataElements
            .Where(e => e.DataElementType == DataElementType.ObjectDataBLOBDataElementData).ToList();
        Assert.Equal(blobCount, attachments.Count);
        foreach (var attachment in attachments)
        {
            Assert.Null(attachment.Data);
            var expected = elements.Single(e => e.DataElementExtendedGuid.Equals(attachment.DataElementExtendedGuid));
            Assert.Equal(expected.Data, spool.Materialize(attachment).Data);
        }
        spool.Rewind(empty);
        Assert.Equal(empty, spool.Mark());
        var knowledgeBytes = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(fullResp.SubResponses).Data).KnowledgeBytes!;
        var deltaReq = new FsshttpbCellRequest();
        deltaReq.SubRequests.Add(new(RequestTypes.QueryChanges)
        {
            RequestId = 1,
            Data = new QueryChangesSubRequestData
            {
                IncludeStorageManifest = true,
                IncludeCellChanges = true,
                Knowledge = ClientKnowledge.Deserialize(new BinaryReaderEx(knowledgeBytes)),
            },
        });
        counting.Reset();
        var deltaExec = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, deltaReq,
            new Dictionary<string, string>(), TestActor.Value);
        Assert.False(Assert.Single(deltaExec.Response.SubResponses).Status);
        Assert.True(counting.BytesRead < 128 * 1024, $"Delta query read {counting.BytesRead} bytes on a 10 MiB .one section.");

        // 3) Small page edit must not read or rewrite untouched 10 MiB attachment BLOBs.
        var oldMapping = ReadMappings(built).Single(m => page.Equals(m.Cell));
        var editGroup = Group(NewId(), new Item(text, 1, Properties([], [], (0x1C001C22, Atom("Edited text")))));
        var nextRev = NewId();
        var editRev = Revision(NewId(), nextRev, pageRevision, editGroup.DataElementExtendedGuid);
        var editHead = Cell(NewId(), nextRev);
        var (put, uploadElements) = Upload([CellMapping(page, editHead), RevisionMapping(nextRev, editRev)],
            [oldMapping], editRev, editGroup, editHead);
        var putReq = new FsshttpbCellRequest { DataElementPackage = new() { DataElements = [.. uploadElements] } };
        putReq.SubRequests.Add(new(RequestTypes.PutChanges) { RequestId = 2, Data = put });

        counting.Reset();
        var edited = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, putReq,
            new Dictionary<string, string>(), TestActor.Value);
        Assert.Single(edited.AcceptedSaves);
        Assert.True(counting.BytesRead < 256 * 1024, $"Small OneNote page edit read {counting.BytesRead} bytes on a 10 MiB .one section.");
        Assert.True(counting.BytesWritten < 256 * 1024, $"Small OneNote page edit wrote {counting.BytesWritten} bytes on a 10 MiB .one section.");

        // 4) Measure cold HEAD and range requests before reading the full attachment bodies.
        var identity = new DocumentIdentity.Resource(head.ResourceId);
        counting.Reset();
        var metadata = new DefaultHttpContext();
        metadata.Request.Method = HttpMethods.Head;
        using var headBody = new MemoryStream();
        metadata.Response.Body = headBody;
        await CellBridge.AspNetCore.DocumentDelivery.SendAsync(metadata, new CellBridgeDocumentService(provider), TestActor.Value, identity);
        Assert.Equal(StatusCodes.Status200OK, metadata.Response.StatusCode);
        Assert.Equal(0, headBody.Length);
        long headBytesRead = counting.BytesRead;
        output.WriteLine($"Cold HEAD read {headBytesRead} storage bytes.");

        counting.Reset();
        var range = new DefaultHttpContext();
        range.Request.Method = HttpMethods.Get;
        range.Request.Headers.Range = "bytes=65536-131071";
        using var body = new MemoryStream();
        range.Response.Body = body;
        await CellBridge.AspNetCore.DocumentDelivery.SendAsync(range, new CellBridgeDocumentService(provider), TestActor.Value, identity);
        Assert.Equal(StatusCodes.Status206PartialContent, range.Response.StatusCode);
        Assert.Equal(65536, range.Response.ContentLength);
        long rangeBytesRead = counting.BytesRead;
        output.WriteLine($"Cold 64 KiB GET range read {rangeBytesRead} storage bytes.");

        var get = new DefaultHttpContext();
        get.Request.Method = HttpMethods.Get;
        using var standalone = new MemoryStream();
        get.Response.Body = standalone;
        await CellBridge.AspNetCore.DocumentDelivery.SendAsync(get, service, TestActor.Value, identity);
        Assert.Equal(StatusCodes.Status200OK, get.Response.StatusCode);
        Assert.True(standalone.Length > blobCount * blobSize);
        Assert.Equal(standalone.Length, get.Response.ContentLength);
        Assert.Equal(standalone.Length, metadata.Response.ContentLength);
        Assert.Equal(get.Response.Headers.ETag, metadata.Response.Headers.ETag);
        Assert.Equal(get.Response.Headers.ETag, range.Response.Headers.ETag);
        Assert.Equal(standalone.GetBuffer().AsSpan(65536, 65536).ToArray(), body.ToArray());
        Assert.InRange(headBytesRead, 1, 128 * 1024 - 1);
        Assert.InRange(rangeBytesRead, blobSize, 2 * blobSize - 1);

        var fullStore = await service.ReadOneNoteFileAsync(identity, null, TestActor.Value);
        Assert.Equal(Properties([], [], (0x1C001C22, Atom("Edited text"))),
            fullStore.Graph.GetObjectPartitions(page, text).Single(p => p.Declaration.PartitionId == 1).Content);

        // Upload a new BLOB before the revision records. The on-disk directory orders
        // BLOBs separately, but the acknowledgment must be byte-identical on retry.
        var replacement = NewId();
        var wireData = new BinaryWriterEx();
        new BinaryItem("saved"u8.ToArray()).Serialize(wireData);
        var added = Element(DataElementType.ObjectDataBLOBDataElementData, replacement,
            w => Record(w, StreamObjectTypeHeaderStart.ObjectDataBLOB, b => b.WriteBytes(wireData.ToArray())));
        var fileGroup = Group(NewId(), new Item(containerId, 2, [], Blob: replacement));
        var fileRevision = NewId();
        var record = Revision(NewId(), fileRevision, nextRev, fileGroup.DataElementExtendedGuid);
        var cell = Cell(NewId(), fileRevision);
        var change = Upload([CellMapping(page, cell), RevisionMapping(fileRevision, record)],
            [ReadMappings(fullStore.Graph).Single(m => page.Equals(m.Cell))], added, record, fileGroup, cell);
        var save = new FsshttpbCellRequest { DataElementPackage = new() { DataElements = [.. change.Elements] } };
        save.SubRequests.Add(new(RequestTypes.PutChanges) { RequestId = 3, Data = change.Put });
        var accepted = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, save,
            new Dictionary<string, string>(), TestActor.Value);
        Assert.False(Assert.Single(accepted.AcceptedSaves).IsReplay);
        var replay = await new CellBridgeDocumentService(provider).ExecuteAsync(head.ResourceId,
            DocumentPartitionKind.FileContents, save, new Dictionary<string, string>(), TestActor.Value);
        Assert.True(Assert.Single(replay.AcceptedSaves).IsReplay);
        Assert.Equal(accepted.Response.ToByteArray(), replay.Response.ToByteArray());

        var snapshot = Assert.IsType<NormalizedDocumentSnapshot>(await provider.Documents.ExportDocumentAsync(head.ResourceId));
        await new NormalizedSnapshotGraphSource(snapshot, provider.Content, provider.Limits).VerifyPackagesAsync();
    }

    private static (GenericPartitionGraphSnapshot Graph, CellId Section, CellId Page, ExGuid PageRevision,
        ExGuid Text, ExGuid AttachmentContainer) CreateHeavyAttachmentSection(int blobCount, int blobSize,
        bool sharedFileDataId = false, int? lastBlobSize = null)
    {
        var fileId = new Guid("8DFAB807-A83A-4AC0-9393-E1DD0691CFB8");
        var ancestor = new Guid("E2FA6D4F-08F1-4E6B-B156-0EDFB16FB083");
        var baseGraph = OneNoteOnlineFactory.CreateSection("Heavy.one", fileId, ancestor);
        var baseStore = OneNoteOnlineStore.Read(baseGraph);
        var elements = baseGraph.Elements.ToList();
        var index = elements.Single(e => e.DataElementExtendedGuid.Equals(baseGraph.StorageIndex));
        var mappings = StorageIndexPatch.Read(index).ToList();
        var section = baseStore.DataCell;
        var page = new CellId(section.LongId, OneId(112));
        ExGuid series = OneId(111), manifest = OneId(113), meta = OneId(114), pageNode = OneId(116),
            outline = OneId(117), outlineElement = OneId(118), text = OneId(119);

        var oldSection = baseGraph.GetCurrentRevision(section);
        var sectionManifest = mappings.Single(m => section.Equals(m.Cell)).Target;
        elements.RemoveAll(e => e.DataElementExtendedGuid.Equals(sectionManifest));
        AddCell(section, sectionManifest, OneId(201), oldSection, [],
            new Item(baseStore.ContentRoot, 1, Properties([series], [], (0x24001C20, U32(1))), [series]),
            new Item(series, 4, U32(0x00060008)),
            new Item(series, 1, Properties([], [page], (0x2C001D63, U32(1))), Cells: [page]));

        ExGuid pageRevision = OneId(202), pageCellManifest = OneId(204);
        var pageItems = new List<Item>
        {
            new(manifest, 4, U32(0x00060037)),
            new(manifest, 1, Properties([pageNode], [], (0x24001C1F, U32(1))), [pageNode]),
            new(meta, 4, U32(0x00020030)),
            new(meta, 1, Properties([], [], (0x1C001CF3, Atom("Heavy page")))),
            new(pageNode, 4, U32(0x0006000B)),
            new(pageNode, 1, Properties([outline], [], (0x24001C20, U32(1))), [outline]),
            new(outline, 4, U32(0x0006000C)),
            new(outline, 1, Properties([outlineElement], [], (0x24001C20, U32(1))), [outlineElement]),
            new(outlineElement, 4, U32(0x0006000D)),
            new(text, 4, U32(0x0006000E)),
            new(text, 1, Properties([], [], (0x1C001C22, Atom("Initial")))),
        };
        var children = new List<ExGuid> { text };
        var rng = new Random(77);
        var firstFileDataId = Guid.NewGuid();
        int nextNode = 1;
        for (int i = 0; i < blobCount; i++)
        {
            var blobData = new byte[i == blobCount - 1 ? lastBlobSize ?? blobSize : blobSize];
            var blobRandom = sharedFileDataId ? new Random(77) : rng;
            blobRandom.NextBytes(blobData);
            var wire = new BinaryWriterEx();
            new BinaryItem(blobData).Serialize(wire);
            ExGuid container = new(1, new Guid(nextNode++, 1, 3, 0, 1, 2, 3, 4, 5, 6, 7));
            ExGuid blobId = new(1, new Guid(nextNode++, 1, 3, 0, 1, 2, 3, 4, 5, 6, 7));
            ExGuid owner = new(1, new Guid(nextNode++, 1, 3, 0, 1, 2, 3, 4, 5, 6, 7));
            pageItems.Add(new(container, 4, U32(0x00080036)));
            pageItems.Add(new(container, 1, Properties([], [],
                (0x1C00343E, [.. U32(16), .. (sharedFileDataId ? firstFileDataId : Guid.NewGuid()).ToByteArray()]),
                (0x0800343D, []), (0x1C003424, Atom(".bin")))));
            pageItems.Add(new(container, 2, [], Blob: blobId));
            elements.Add(Element(DataElementType.ObjectDataBLOBDataElementData, blobId,
                w => Record(w, StreamObjectTypeHeaderStart.ObjectDataBLOB, b => b.WriteBytes(wire.ToArray()))));
            children.Add(owner);
            pageItems.Add(new(owner, 4, U32(0x00060035)));
            pageItems.Add(new(owner, 1, Properties([container], [], (0x20001D9B, []),
                (0x1C001D9C, Atom($"f{i}.bin")), (0x1C001C22, Atom($"f{i}.bin"))), [container]));
        }
        pageItems.Add(new(outlineElement, 1, Properties(children.ToArray(), [],
            (0x24001C1F, U32((uint)children.Count))), children.ToArray()));
        AddCell(page, pageCellManifest, pageRevision, ExGuid.Null, [(1, manifest), (2, meta)], pageItems.ToArray());
        index.Data = StorageIndexPatch.Serialize(mappings);
        var built = GenericPartitionGraphSnapshot.Create(elements, baseGraph.StorageIndex);

        return (built, section, page, pageRevision, text, pageItems.First(i => i.Blob is not null).Object);

        static ExGuid OneId(uint v) => new(v, new("11111111-2222-3333-4444-555555555555"));

        void AddCell(CellId cell, ExGuid cellElement, ExGuid revision, ExGuid dependency,
            (uint Role, ExGuid Id)[] roots, params Item[] items)
        {
            var groupId = OneId(revision.Value + 100);
            var revElement = OneId(revision.Value + 200);
            if (!mappings.Any(m => cell.Equals(m.Cell)))
                mappings.Add(new(StreamObjectTypeHeaderStart.StorageIndexCellMapping, null, cell, cellElement, new(cellElement.Guid, cellElement.Value + 1000UL)));
            mappings.Add(new(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, revision, null, revElement, new(revElement.Guid, revElement.Value + 1000UL)));
            elements.Add(Element(DataElementType.CellManifestDataElementData, cellElement,
                w => Record(w, StreamObjectTypeHeaderStart.CellManifestCurrentRevision, revision.Serialize)));
            elements.Add(Element(DataElementType.RevisionManifestDataElementData, revElement, w =>
            {
                Record(w, StreamObjectTypeHeaderStart.RevisionManifest, b => { revision.Serialize(b); dependency.Serialize(b); });
                foreach (var (role, id) in roots)
                    Record(w, StreamObjectTypeHeaderStart.RevisionManifestRootDeclare, b => { new ExGuid(role, new("4A3717F8-1C14-49E7-9526-81D942DE1741")).Serialize(b); id.Serialize(b); });
                Record(w, StreamObjectTypeHeaderStart.RevisionManifestObjectGroupReferences, groupId.Serialize);
            }));
            elements.Add(Group(groupId, items));
        }
    }

    private sealed class CountingOneNoteContentStore(IContentStore inner) : IContentStore
    {
        private long _bytesRead, _bytesWritten;
        private int _readCount;
        public bool Durable => inner.Durable;
        public bool Shared => inner.Shared;
        public long BytesRead => Volatile.Read(ref _bytesRead);
        public long BytesWritten => Volatile.Read(ref _bytesWritten);
        public int ReadCount => Volatile.Read(ref _readCount);
        public void Reset() { _bytesRead = 0; _bytesWritten = 0; _readCount = 0; }
        public async ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken ct = default)
        {
            var handle = await inner.WriteAsync(source, ct);
            Interlocked.Add(ref _bytesWritten, handle.Length);
            return handle;
        }
        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken ct = default)
        {
            Interlocked.Add(ref _bytesRead, handle.Length);
            Interlocked.Increment(ref _readCount);
            return inner.OpenReadAsync(handle, ct);
        }
    }

    private static async Task<FsshttpbResponse> Query(CellBridgeDocumentService service, DocumentHead initial,
        CellBridgeActor actor, CellId? cell = null, QueryResponseSpool? spool = null)
    {
        var request = new FsshttpbCellRequest();
        request.SubRequests.Add(new(RequestTypes.QueryChanges) { RequestId = 1,
            Data = new QueryChangesSubRequestData { IncludeStorageManifest = true, IncludeCellChanges = true, CellId = cell } });
        var read = await service.ExecuteAsync(initial.ResourceId, DocumentPartitionKind.FileContents, request,
            new Dictionary<string, string>(), actor, null, default, resolved: null, ownsPackage: false, querySpool: spool);
        return read.Response;
    }
}
