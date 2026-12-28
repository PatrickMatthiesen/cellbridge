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
    public async Task CreateAndWholeFileSaveBuildCacheFromBoundZipIndex()
    {
        var provider = StorageTestDocuments.Memory();
        var reported = new List<IndexBuild>();
        var service = new CellBridgeDocumentService(provider)
        {
            CollaborationIndexBuilder = (index, parent, identifiers) =>
            {
                reported.Add(new(index, parent, identifiers));
                return ["protected block"];
            },
        };
        var stored = CreateWorkbook();
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/book.XLSX", stored, TestActor.Value));
        var created = Assert.Single(reported);
        await AssertEntriesAsync(provider, head, created);
        Assert.Null(created.Parent);
        Assert.Equal(StoredId, created.Identifiers[^1]);

        Assert.True((await new SharedDocumentLocks(service).ApplyAsync(head.ResourceId,
            HostLockOperation.Acquire, "write", TestActor.Value)).Success);
        var deflated = AddPaddedDeflateAndDescriptor(stored, out _);
        reported.Clear();
        using var upload = new MemoryStream(deflated);
        await service.SaveWholeFileAsync(head.ResourceId, upload, "updated", TestActor.Value, "write");
        head = await service.GetDocumentMetadataAsync(head.ResourceId, TestActor.Value);
        var updated = Assert.Single(reported);
        await AssertEntriesAsync(provider, head, updated);
        Assert.Equal(created.Index.PackageDigest, Assert.IsType<ValidatedZipIndex>(updated.Parent).PackageDigest);
        Assert.Equal(DeflatedId, updated.Identifiers[^1]);
        var media = updated.Index.Entries[^1];
        Assert.Equal(16, media.LocalRecordLength - media.LocalHeaderLength - media.CompressedSize);

        reported.Clear();
        upload.Position = 0;
        var replay = await service.SaveWholeFileAsync(head.ResourceId, upload, "updated", TestActor.Value, "write");
        Assert.True(replay.IsReplay);
        upload.Position = 0;
        var unchanged = await service.SaveWholeFileAsync(head.ResourceId, upload, "unchanged", TestActor.Value, "write");
        Assert.Equal(head.LatestRevisionNumber, unchanged.Revision.RevisionNumber);
        Assert.Empty(reported);
    }

    [Fact]
    public async Task FilePartitionSavePassesParentAndReportsOnlyNewlyValidatedEntries()
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var stored = CreateWorkbook();
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/book.xlsx", stored, TestActor.Value));
        var parent = await provider.Documents.ReadPackageIndexAsync(head.ResourceId, head.LifecycleGeneration, head.Package.PackageDigest);
        var reported = new List<IndexBuild>();
        service.CollaborationIndexBuilder = (index, previous, identifiers) =>
        {
            reported.Add(new(index, previous, identifiers));
            return null;
        };

        var graph = await StorageTestDocuments.GraphAsync(service, head);
        var unchanged = SyntheticWorkload.Save(graph, [], "delta-chain", 1, new Random(1));
        var saved = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, unchanged,
            new Dictionary<string, string>(), TestActor.Value);
        Assert.Single(saved.AcceptedSaves);
        var reused = Assert.Single(reported);
        Assert.Same(parent, reused.Parent);
        Assert.All(reused.Identifiers, Assert.Null);

        reported.Clear();
        var deflated = AddPaddedDeflateAndDescriptor(stored, out _);
        var update = await StorageTestDocuments.SaveRequestAsync(service, saved.State, deflated);
        saved = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, update,
            new Dictionary<string, string>(), TestActor.Value);
        Assert.Single(saved.AcceptedSaves);
        var edited = Assert.Single(reported);
        Assert.Equal(parent!.PackageDigest, Assert.IsType<ValidatedZipIndex>(edited.Parent).PackageDigest);
        Assert.Equal(edited.Index.Entries.Length, edited.Identifiers.Count);
        Assert.Equal(DeflatedId, edited.Identifiers[^1]);
        Assert.Equal(Media, edited.Index.Entries[^1].FullName);
        Assert.False(edited.Index.Entries[^1].LocalRecordSlices.IsDefaultOrEmpty);
        head = await service.GetDocumentMetadataAsync(head.ResourceId, TestActor.Value);
        var persisted = await provider.Documents.ReadPackageIndexAsync(head.ResourceId, head.LifecycleGeneration, head.Package.PackageDigest);
        Assert.Null(Assert.IsType<ValidatedZipIndex>(persisted).ProtectedCollaborationIds);
    }

    [Fact]
    public async Task ReusedMediaDoesNotRequireContentReads()
    {
        const int limit = 1024 * 1024;
        var bytes = CreateWorkbook();
        int directory = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(bytes.Length - 6));
        int media = bytes.AsSpan(directory).LastIndexOf("xl/media/test.bin"u8) - 46;
        int local = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(directory + media + 42));
        var store = new TestChunkStore();
        await using var original = new ChunkMapStream(store.Map(bytes[..local], bytes[local..directory], bytes[directory..]), store, limit);
        var parent = await OfficePackageValidation.ValidateChunkedDocumentAsync(original, "/book.xlsx", limit, null, default,
            (_, _, _) => ["previous block"]);

        bytes[10] ^= 1; // Change the first local record's timestamp and leave the media leaf intact.
        var edited = store.Map(bytes[..local], bytes[local..directory], bytes[directory..]);
        store.Reads.Clear();
        await using var source = new ChunkMapStream(edited, store, limit);
        var reported = new List<IndexBuild>();
        await OfficePackageValidation.ValidateChunkedDocumentAsync(source, "/book.xlsx", limit, parent, default,
            (index, previous, identifiers) =>
            {
                reported.Add(new(index, previous, identifiers));
                return null;
            });
        var build = Assert.Single(reported);
        Assert.Same(parent, build.Parent);
        Assert.Equal(build.Index.Entries.Length, build.Identifiers.Count);
        Assert.NotNull(build.Identifiers[0]);
        Assert.Equal(Media, build.Index.Entries[^1].FullName);
        Assert.Same(parent.Entries[^1], build.Index.Entries[^1]);
        Assert.Null(build.Identifiers[^1]);
        Assert.Contains(edited.Slices[0].ElementHandle, store.Reads);
        Assert.DoesNotContain(edited.Slices[1].ElementHandle, store.Reads);
    }

    [Fact]
    public async Task ReadsPaddedDeflatePayloadOnce()
    {
        var bytes = AddPaddedDeflateAndDescriptor(CreateWorkbook(), out int start);
        const int length = DeflateHeaderLength + MediaLength + PaddingLength;
        using var source = new PayloadReadStream(bytes, start, length);
        var reported = new List<IndexBuild>();
        OfficeCollaborationIndexBuilder buildCache = (index, parent, identifiers) =>
        {
            reported.Add(new(index, parent, identifiers));
            return ["protected block"];
        };
        var result = await OfficePackageValidation.ValidateWholeFileAsync(source, "/book.xlsx", 1024 * 1024,
            default, buildCache);
        Assert.Equal(length, source.PayloadBytesRead);
        Assert.Empty(reported);
        var map = new TestChunkStore().Map(bytes);
        var index = result.ToIndex(map);
        Assert.Equal(DeflatedId, Assert.Single(reported).Identifiers[^1]);

        using var baseline = new PayloadReadStream(bytes, start, length);
        var plain = await OfficePackageValidation.ValidateWholeFileAsync(baseline, "/book.xlsx", 1024 * 1024, default);
        Assert.Equal(length, source.PayloadBytesRead);
        Assert.Equal(plain.ToIndex(map).ComputeDigest(), index.ComputeDigest());
        output.WriteLine($"Compressed media bytes read with the callback = {source.PayloadBytesRead}, without = {baseline.PayloadBytesRead}.");

        bytes[start + DeflateHeaderLength + MediaLength] = 0x7f;
        source.Position = 0;
        reported.Clear();
        var invalid = await Assert.ThrowsAsync<InvalidDataException>(() =>
            OfficePackageValidation.ValidateWholeFileAsync(source, "/book.xlsx", 1024 * 1024,
                default, buildCache).AsTask());
        Assert.Contains("Invalid padding", invalid.Message);
        Assert.Empty(reported);
    }

    [Fact]
    public async Task NonExcelCreationDoesNotBuildCollaborationIndex()
    {
        var service = new CellBridgeDocumentService(StorageTestDocuments.Memory())
        {
            CollaborationIndexBuilder = (_, _, _) => throw new InvalidOperationException("Unexpected collaboration index."),
        };
        Assert.NotNull(await service.CreateAsync("/document.docx", MinimalDocx.Create(), TestActor.Value));
    }

    [Fact]
    public async Task ProtectedCacheRoundTripsWithoutChangingTheIndexDigest()
    {
        var bytes = CreateWorkbook();
        var store = new TestChunkStore();
        await using var source = new ChunkMapStream(store.Map(bytes), store, 1024 * 1024);
        var original = await OfficePackageValidation.ValidateChunkedDocumentAsync(source, "/book.xlsx", 1024 * 1024,
            null, default);
        var canonical = JsonSerializer.SerializeToUtf8Bytes(original);
        var legacyDigest = Convert.ToHexStringLower(SHA256.HashData(canonical));
        using var legacy = JsonDocument.Parse(canonical);
        Assert.False(legacy.RootElement.TryGetProperty("ocs", out _));

        var cached = original with { ProtectedCollaborationIds = ["first block", "second block"] };
        var json = JsonSerializer.SerializeToUtf8Bytes(cached);
        using var persisted = JsonDocument.Parse(json);
        Assert.Equal(2, persisted.RootElement.GetProperty("ocs").GetArrayLength());
        var roundTrip = Assert.IsType<ValidatedZipIndex>(JsonSerializer.Deserialize<ValidatedZipIndex>(json));
        Assert.Equal(new[] { "first block", "second block" }, roundTrip.ProtectedCollaborationIds!.Value.AsEnumerable());
        Assert.Equal(legacyDigest, original.ComputeDigest());
        Assert.Equal(legacyDigest, cached.ComputeDigest());
        Assert.Equal(legacyDigest, roundTrip.ComputeDigest());
        Assert.Equal(canonical, JsonSerializer.SerializeToUtf8Bytes(roundTrip with { ProtectedCollaborationIds = null }));
    }

    private sealed record IndexBuild(ValidatedZipIndex Index, ValidatedZipIndex? Parent, IReadOnlyList<string?> Identifiers);

    private static async Task AssertEntriesAsync(StorageProvider provider, DocumentHead head, IndexBuild build)
    {
        await using var selection = await provider.OpenSelectedPackageAsync(head, head.Package, default);
        var zip = Assert.IsType<ChunkMapStream>(selection);
        var persisted = Assert.IsType<ValidatedZipIndex>(zip.ZipIndex);
        Assert.Equal(head.Package.ZipIndexSha256, build.Index.ComputeDigest());
        Assert.Equal(persisted.Entries.Length, build.Identifiers.Count);
        Assert.Equal("protected block", Assert.Single(persisted.ProtectedCollaborationIds!.Value));
        for (int i = 0; i < persisted.Entries.Length; i++)
        {
            var entry = persisted.Entries[i];
            var observed = build.Index.Entries[i];
            Assert.Equal(entry, observed with { LocalRecordSlices = entry.LocalRecordSlices });
            Assert.Equal(entry.LocalRecordSlices.AsEnumerable(), observed.LocalRecordSlices);
            Assert.Equal(16, Convert.FromBase64String(Assert.IsType<string>(build.Identifiers[i])).Length);
        }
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
