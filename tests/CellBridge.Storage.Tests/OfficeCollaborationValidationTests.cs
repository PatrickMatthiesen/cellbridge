using System.Buffers.Binary;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using Xunit.Abstractions;

namespace CellBridge.Storage.Tests;

public sealed class OfficeCollaborationValidationTests(ITestOutputHelper output)
{
    private const string Media = "xl/media/test.bin";
    private const int MediaLength = 4099;
    private const int DeflateHeaderLength = 5;
    private const int PaddingLength = 96 * 1024 + 17;
    private const string StoredId = "1+u8r72CigwLjeEL6fp7Hg==";
    private const string DeflatedId = "bcC4mzNVxzvwo6c+vlbZbg==";

    [Fact]
    public async Task CreateAndWholeFileSavePersistVerifiedCompressedIds()
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider) { OfficeCollaborationOptions = new() };
        var stored = CreateWorkbook();
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/book.XLSX", stored, TestActor.Value));
        var created = await ReadVerifiedIndexAsync(provider, head);
        Assert.Equal(StoredId, created.Entries[^1].CollaborationBlobId);

        Assert.True((await new SharedDocumentLocks(service).ApplyAsync(head.ResourceId,
            HostLockOperation.Acquire, "write", TestActor.Value)).Success);
        var deflated = AddPaddedDeflateAndDescriptor(stored, out _);
        using var upload = new MemoryStream(deflated);
        await service.SaveWholeFileAsync(head.ResourceId, upload, "updated", TestActor.Value, "write");
        head = await service.GetDocumentMetadataAsync(head.ResourceId, TestActor.Value);
        var updated = await ReadVerifiedIndexAsync(provider, head);
        Assert.NotEqual(created.PackageDigest, updated.PackageDigest);
        var media = updated.Entries[^1];
        Assert.Equal(DeflatedId, media.CollaborationBlobId);
        Assert.Equal(16, media.LocalRecordLength - media.LocalHeaderLength - media.CompressedSize);

        upload.Position = 0;
        var replay = await service.SaveWholeFileAsync(head.ResourceId, upload, "updated", TestActor.Value, "write");
        Assert.True(replay.IsReplay);
        upload.Position = 0;
        var unchanged = await service.SaveWholeFileAsync(head.ResourceId, upload, "unchanged", TestActor.Value, "write");
        Assert.Equal(head.LatestRevisionNumber, unchanged.Revision.RevisionNumber);
        Assert.Equal(head.Package, unchanged.Revision.Package);
    }

    [Fact]
    public async Task FilePartitionSavePersistsNewIdsWithALegacyParent()
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var stored = CreateWorkbook();
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/book.xlsx", stored, TestActor.Value));
        var parent = Assert.IsType<ValidatedZipIndex>(await provider.Documents.ReadPackageIndexAsync(
            head.ResourceId, head.LifecycleGeneration, head.Package.PackageDigest));
        Assert.Null(head.Package.ZipCollaborationIdsSha256);
        Assert.All(parent.Entries, entry => Assert.Null(entry.CollaborationBlobId));
        service.OfficeCollaborationOptions = new();

        var graph = await StorageTestDocuments.GraphAsync(service, head);
        var unchanged = SyntheticWorkload.Save(graph, [], "delta-chain", 1, new Random(1));
        var saved = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, unchanged,
            new Dictionary<string, string>(), TestActor.Value);
        Assert.Single(saved.AcceptedSaves);
        var deflated = AddPaddedDeflateAndDescriptor(stored, out _);
        var update = await StorageTestDocuments.SaveRequestAsync(service, saved.State, deflated);
        saved = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, update,
            new Dictionary<string, string>(), TestActor.Value);
        Assert.Single(saved.AcceptedSaves);
        head = await service.GetDocumentMetadataAsync(head.ResourceId, TestActor.Value);
        await using var selection = await provider.OpenSelectedPackageAsync(head, head.Package, default);
        var persisted = Assert.IsType<ValidatedZipIndex>(Assert.IsType<ChunkMapStream>(selection).ZipIndex);
        Assert.True(persisted.HasVerifiedCollaborationIds(head.Package));
        var media = Assert.Single(persisted.Entries, entry => entry.FullName == Media);
        Assert.Equal(DeflatedId, media.CollaborationBlobId);
        Assert.False(media.LocalRecordSlices.IsDefaultOrEmpty);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ReusedMediaDoesNotRequireContentReads(bool parentHasIds)
    {
        const int limit = 1024 * 1024;
        var bytes = CreateWorkbook();
        int directory = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(bytes.Length - 6));
        int media = bytes.AsSpan(directory).LastIndexOf("xl/media/test.bin"u8) - 46;
        int local = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(directory + media + 42));
        var store = new TestChunkStore();
        await using var original = new ChunkMapStream(store.Map(bytes[..local], bytes[local..directory], bytes[directory..]), store, limit);
        var parent = await OfficePackageValidation.ValidateChunkedDocumentAsync(original, "/book.xlsx", limit, null, default,
            collectCollaborationIds: parentHasIds);
        var parentPackage = BindIndex(parent);
        // Use the persisted representation, as a fresh host would after restart.
        parent = JsonSerializer.Deserialize<ValidatedZipIndex>(JsonSerializer.SerializeToUtf8Bytes(parent))!;
        parent.ValidateFor(parentPackage, limit);

        bytes[10] ^= 1; // Change the first local record's timestamp and leave the media leaf intact.
        var edited = store.Map(bytes[..local], bytes[local..directory], bytes[directory..]);
        store.Reads.Clear();
        await using var source = new ChunkMapStream(edited, store, limit);
        var updated = await OfficePackageValidation.ValidateChunkedDocumentAsync(source, "/book.xlsx", limit, parent, default,
            collectCollaborationIds: true, parentPackage);
        Assert.NotEqual(parent.PackageDigest, updated.PackageDigest);
        Assert.NotNull(updated.Entries[0].CollaborationBlobId);
        Assert.Equal(Media, updated.Entries[^1].FullName);
        Assert.Same(parent.Entries[^1], updated.Entries[^1]);
        Assert.Equal(parentHasIds ? StoredId : null, updated.Entries[^1].CollaborationBlobId);
        Assert.NotNull(BindIndex(updated).ZipCollaborationIdsSha256);
        Assert.Contains(edited.Slices[0].ElementHandle, store.Reads);
        Assert.DoesNotContain(edited.Slices[1].ElementHandle, store.Reads);
    }

    [Fact]
    public async Task ReadsPaddedDeflatePayloadOnce()
    {
        var bytes = AddPaddedDeflateAndDescriptor(CreateWorkbook(), out int start);
        const int length = DeflateHeaderLength + MediaLength + PaddingLength;
        using var source = new PayloadReadStream(bytes, start, length);
        var result = await OfficePackageValidation.ValidateWholeFileAsync(source, "/book.xlsx", 1024 * 1024,
            default, collectCollaborationIds: true);
        Assert.Equal(length, source.PayloadBytesRead);
        var map = new TestChunkStore().Map(bytes);
        var index = result.ToIndex(map);
        Assert.Equal(DeflatedId, index.Entries[^1].CollaborationBlobId);

        using var baseline = new PayloadReadStream(bytes, start, length);
        var plain = await OfficePackageValidation.ValidateWholeFileAsync(baseline, "/book.xlsx", 1024 * 1024, default);
        Assert.Equal(length, source.PayloadBytesRead);
        Assert.Equal(plain.ToIndex(map).ComputeDigest(), index.ComputeDigest());
        output.WriteLine($"Compressed media bytes read with IDs = {source.PayloadBytesRead}, without IDs = {baseline.PayloadBytesRead}.");

        bytes[start + DeflateHeaderLength + MediaLength] = 0x7f;
        source.Position = 0;
        var invalid = await Assert.ThrowsAsync<InvalidDataException>(() =>
            OfficePackageValidation.ValidateWholeFileAsync(source, "/book.xlsx", 1024 * 1024,
                default, collectCollaborationIds: true).AsTask());
        Assert.Contains("Invalid padding", invalid.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PowerPointCollectsCompressedIdsOnlyWithCollaborationAndWordAlwaysSkipsThem(bool enabled)
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider)
        {
            OfficeCollaborationOptions = new() { EnableOfficeCollaboration = enabled },
        };
        var word = Assert.IsType<DocumentHead>(await service.CreateAsync("/document.docx", MinimalDocx.Create(), TestActor.Value));
        var slides = Assert.IsType<DocumentHead>(await service.CreateAsync("/slides.pptx", MinimalPptx.Create(), TestActor.Value));
        Assert.Null(word.Package.ZipCollaborationIdsSha256);
        var index = Assert.IsType<ValidatedZipIndex>(await provider.Documents.ReadPackageIndexAsync(
            word.ResourceId, word.LifecycleGeneration, word.Package.PackageDigest));
        Assert.All(index.Entries, entry => Assert.Null(entry.CollaborationBlobId));
        if (enabled)
            await ReadVerifiedIndexAsync(provider, slides);
        else
            Assert.Null(slides.Package.ZipCollaborationIdsSha256);
    }

    [Fact]
    public async Task WordPackagesWithPreviouslyCollectedIdsCanBeSavedWithoutBuildingNewIds()
    {
        var provider = StorageTestDocuments.Memory();
        var security = DocumentSecurity.Create(TestActor.Value.Identity);
        var legacy = await IndexedDocumentPublicationBuilder.CreateAsync(Guid.NewGuid(), "/legacy.docx",
            MinimalDocx.Create(), security, provider.Content, provider.Limits, default, collectCollaborationIds: true);
        var created = await provider.Documents.CreateAsync(legacy);
        Assert.True(created.Created);
        var head = Assert.IsType<DocumentHead>(created.Current);
        await ReadVerifiedIndexAsync(provider, head);

        var service = new CellBridgeDocumentService(provider)
        {
            OfficeCollaborationOptions = new() { EnableOfficeCollaboration = false },
        };
        var replacement = MinimalDocx.Create("Saved after disabling Word OCS");
        var request = await StorageTestDocuments.SaveRequestAsync(service, head, replacement);
        var saved = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, request,
            new Dictionary<string, string>(), TestActor.Value);
        Assert.Single(saved.AcceptedSaves);
        Assert.Null(saved.State.Package.ZipCollaborationIdsSha256);
        Assert.Equal(replacement, await StorageTestDocuments.PackageAsync(provider, saved.State.Package));
    }

    [Fact]
    public async Task MacroEnabledCreationDoesNotBuildCollaborationIndex()
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider) { OfficeCollaborationOptions = new() };
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/document.docm",
            InertMacroOfficePackage.Create(".docm"), TestActor.Value));
        Assert.Null(head.Package.ZipCollaborationIdsSha256);
        var index = Assert.IsType<ValidatedZipIndex>(await provider.Documents.ReadPackageIndexAsync(
            head.ResourceId, head.LifecycleGeneration, head.Package.PackageDigest));
        Assert.All(index.Entries, entry => Assert.Null(entry.CollaborationBlobId));
    }

    [Fact]
    public async Task OptionalIdsRoundTripWithoutChangingTheCanonicalIndexDigest()
    {
        var bytes = CreateWorkbook();
        var store = new TestChunkStore();
        await using var source = new ChunkMapStream(store.Map(bytes), store, 1024 * 1024);
        var original = await OfficePackageValidation.ValidateChunkedDocumentAsync(source, "/book.xlsx", 1024 * 1024,
            null, default);
        var canonical = JsonSerializer.SerializeToUtf8Bytes(original);
        var legacyDigest = Convert.ToHexStringLower(SHA256.HashData(canonical));
        var oldIndex = RecoveryJson.Read<ValidatedZipIndex>(canonical);
        var legacyPackage = BindIndex(original);
        oldIndex.ValidateFor(legacyPackage, 1024 * 1024);
        Assert.False(oldIndex.HasVerifiedCollaborationIds(legacyPackage));
        Assert.Equal(canonical, JsonSerializer.SerializeToUtf8Bytes(oldIndex));

        var cached = await OfficePackageValidation.ValidateChunkedDocumentAsync(source, "/book.xlsx", 1024 * 1024,
            null, default, collectCollaborationIds: true);
        var package = BindIndex(cached);
        var json = JsonSerializer.SerializeToUtf8Bytes(cached);
        var roundTrip = RecoveryJson.Read<ValidatedZipIndex>(json);
        var persistedPackage = RecoveryJson.Read<DocumentPackage>(JsonSerializer.SerializeToUtf8Bytes(package));
        Assert.Equal(StoredId, roundTrip.Entries[^1].CollaborationBlobId);
        Assert.Equal(legacyDigest, original.ComputeDigest());
        roundTrip.ValidateFor(persistedPackage, 1024 * 1024);
        Assert.Equal(legacyDigest, persistedPackage.ZipIndexSha256);
        Assert.True(roundTrip.HasVerifiedCollaborationIds(persistedPackage));
        Assert.False(roundTrip.HasVerifiedCollaborationIds(legacyPackage));
        Assert.False(oldIndex.HasVerifiedCollaborationIds(persistedPackage));
    }

    [Fact]
    public async Task IdsCopiedFromAnotherPackageAreIgnored()
    {
        const int limit = 1024 * 1024;
        var bytes = CreateWorkbook();
        var store = new TestChunkStore();
        await using var first = new ChunkMapStream(store.Map(bytes), store, limit);
        var original = await OfficePackageValidation.ValidateChunkedDocumentAsync(first, "/book.xlsx", limit,
            null, default, collectCollaborationIds: true);
        await using var second = new ChunkMapStream(store.Map(AddPaddedDeflateAndDescriptor(bytes, out _)), store, limit);
        var different = await OfficePackageValidation.ValidateChunkedDocumentAsync(second, "/book.xlsx", limit,
            null, default, collectCollaborationIds: true);
        var package = BindIndex(different);
        var substituted = different with
        {
            Entries = different.Entries.SetItem(different.Entries.Length - 1,
                different.Entries[^1] with { CollaborationBlobId = original.Entries[^1].CollaborationBlobId }),
        };
        substituted.ValidateFor(package, limit);
        Assert.True(different.HasVerifiedCollaborationIds(package));
        Assert.False(substituted.HasVerifiedCollaborationIds(package));
    }

    private static DocumentPackage BindIndex(ValidatedZipIndex index)
    {
        var resource = Guid.NewGuid();
        var id = new ExtendedId(1, resource);
        string checksum = index.ComputeDigest();
        return new(resource, 1, 1, DocumentPackage.CurrentReconstructionVersion,
            new(new(resource, 1, 0), id, new(id, id), id, id), index.PackageLength, index.PackageDigest)
        {
            ZipIndexSha256 = checksum,
            ZipCollaborationIdsSha256 = index.ComputeCollaborationIdsDigest(checksum),
        };
    }

    private static async Task<ValidatedZipIndex> ReadVerifiedIndexAsync(StorageProvider provider, DocumentHead head)
    {
        await using var selection = await provider.OpenSelectedPackageAsync(head, head.Package, default);
        var zip = Assert.IsType<ChunkMapStream>(selection);
        var persisted = Assert.IsType<ValidatedZipIndex>(zip.ZipIndex);
        Assert.True(persisted.HasVerifiedCollaborationIds(head.Package));
        Assert.All(persisted.Entries, entry =>
        {
            Assert.False(entry.LocalRecordSlices.IsDefaultOrEmpty);
            Assert.Equal(16, Convert.FromBase64String(Assert.IsType<string>(entry.CollaborationBlobId)).Length);
        });
        return persisted;
    }

    private static byte[] CreateWorkbook()
    {
        using var package = new MemoryStream();
        package.Write(MinimalXlsx.Create());
        using (var zip = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true))
        {
            using var media = zip.CreateEntry(Media, CompressionLevel.NoCompression).Open();
            var bytes = new byte[MediaLength];
            for (int i = 0; i < bytes.Length; i++)
                bytes[i] = unchecked((byte)(i * 29 + (i >> 8) * 71 + 0x80));
            media.Write(bytes);
        }
        return package.ToArray();
    }

    private static byte[] AddPaddedDeflateAndDescriptor(byte[] stored, out int payloadStart)
    {
        int directory = BinaryPrimitives.ReadInt32LittleEndian(stored.AsSpan(stored.Length - 6));
        int media = stored.AsSpan(directory).LastIndexOf("xl/media/test.bin"u8) - 46;
        int local = BinaryPrimitives.ReadInt32LittleEndian(stored.AsSpan(directory + media + 42));
        payloadStart = directory - MediaLength;

        // Wrap the original bytes in a final DEFLATE stored block and add Office's zero padding.
        const int packedLength = DeflateHeaderLength + MediaLength + PaddingLength;
        const int descriptorLength = 16;
        int newDirectory = payloadStart + packedLength + descriptorLength;
        byte[] package = [.. stored.AsSpan(0, payloadStart), 1, 3, 16, 252, 239,
            .. stored.AsSpan(payloadStart, MediaLength), .. new byte[PaddingLength + descriptorLength],
            .. stored.AsSpan(directory)];
        var central = package.AsSpan(newDirectory + media);
        var descriptor = package.AsSpan(newDirectory - descriptorLength, descriptorLength);
        BinaryPrimitives.WriteUInt32LittleEndian(descriptor, 0x08074b50);
        central.Slice(16, 12).CopyTo(descriptor[4..]);
        BinaryPrimitives.WriteInt32LittleEndian(descriptor[8..], packedLength);
        central[8] |= 8;
        central[10] = 8;
        BinaryPrimitives.WriteInt32LittleEndian(central[20..], packedLength);
        package[local + 6] |= 8;
        package[local + 8] = 8;
        package.AsSpan(local + 14, 12).Clear();
        BinaryPrimitives.WriteInt32LittleEndian(package.AsSpan(package.Length - 6), newDirectory);
        return package;
    }

    private sealed class PayloadReadStream(byte[] bytes, int start, int length) : MemoryStream(bytes, writable: false)
    {
        public long PayloadBytesRead { get; private set; }

        public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            long position = Position;
            int read = await base.ReadAsync(buffer, cancellationToken);
            PayloadBytesRead += Math.Max(0, Math.Min(position + read, start + length) - Math.Max(position, start));
            return read;
        }
    }
}
