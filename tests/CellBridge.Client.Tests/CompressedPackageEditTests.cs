using System.IO.Compression;
using System.IO.Hashing;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;

namespace CellBridge.Client.Tests;

public sealed class CompressedPackageEditTests
{
    private const int Limit = 1024 * 1024;
    private const string Replacement = "test-change.txt";
    private const string Removed = "test-remove.txt";
    private const string Retained = "test-retain.txt";
    private static readonly CellBridgeActor Owner = new(new("owner", "owner", "owner"), CanCreate: true);

    [Fact]
    public async Task CombinesIndexedRecordsWithRawDeflateAndStoredBlocksWithoutReadingTheParent()
    {
        var (parent, store, service, original) = await OpenParentAsync();
        using var source = parent;
        source.Position = 5;
        var retained = source.ZipIndex!.Entries.Single(entry => entry.FullName == Retained);
        Assert.NotEqual(0, retained.Flags & 8);

        var replacement = new byte[170 * 1024];
        new Random(648).NextBytes(replacement);
        var packed = Deflate(replacement);
        var blocks = Enumerable.Range(0, (packed.Length + 16383) / 16384)
            .Select(i => (ReadOnlyMemory<byte>)packed.AsMemory(i * 16384, Math.Min(16384, packed.Length - i * 16384)))
            .Prepend(ReadOnlyMemory<byte>.Empty).ToArray();
        byte[] stored = "stored bytes"u8.ToArray();
        var changes = new Dictionary<string, CompressedPackagePart?>
        {
            [Replacement] = new(8, blocks, Crc32.HashToUInt32(replacement), replacement.Length),
            ["test-add.bin"] = new(0, [stored.AsMemory(0, 3), stored.AsMemory(3)], Crc32.HashToUInt32(stored), stored.Length),
            ["test-empty.bin"] = new(0, [], 0, 0),
            [Removed] = null,
        };

        using var edit = await CompressedPackageEdit.CreateAsync(source, changes, Limit, default);
        Assert.Empty(store.Opened);
        Assert.Equal(5, source.Position);
        Assert.Equal(0, edit.Position);
        Assert.Same(retained, edit.ProjectedEntries![Retained]);
        Assert.False(edit.ProjectedEntries.ContainsKey(Replacement));
        Assert.All(blocks.Where(block => !block.IsEmpty),
            block => Assert.Contains(edit.Segments, segment => !segment.IsSource && segment.Literal.Equals(block)));
        var retainedRange = Assert.Single(edit.Segments, segment => segment.IsSource);
        Assert.Equal(source.ZipIndex.Entries[2].LocalHeaderOffset, retainedRange.SourceOffset);
        Assert.Equal(source.ZipIndex.Entries.Skip(2).Sum(entry => entry.LocalRecordLength), retainedRange.Length);

        source.Dispose();
        using var buffer = new MemoryStream();
        await edit.CopyToAsync(buffer);
        var bytes = buffer.ToArray();
        using var archive = new ZipArchive(new MemoryStream(bytes));
        Assert.Null(archive.GetEntry(Removed));
        Assert.Equal(replacement, ReadPart(archive, Replacement));
        Assert.Equal(stored, ReadPart(archive, "test-add.bin"));
        Assert.Empty(ReadPart(archive, "test-empty.bin"));
        Assert.Equal("unchanged"u8.ToArray(), ReadPart(archive, Retained));
        var newOffset = (int)(retained.LocalHeaderOffset - retainedRange.SourceOffset);
        int retainedLength = checked((int)retained.LocalRecordLength);
        Assert.Equal(original.AsSpan((int)retained.LocalHeaderOffset, retainedLength).ToArray(),
            bytes.AsSpan(newOffset, retainedLength).ToArray());
        Assert.NotNull(await service.CreateAsync("/combined.xlsx", bytes, Owner));
    }

    [Fact]
    public async Task WritesLargeDirectoriesInBoundedBlocksAndAcceptsContentTypesEdits()
    {
        var (parent, store, _, original) = await OpenParentAsync();
        using var source = parent;
        using var template = new ZipArchive(new MemoryStream(original));
        const string contentTypes = "[Content_Types].xml";
        const int additionCount = 800;
        var changes = Enumerable.Range(0, additionCount).ToDictionary(
            i => $"parts/part{i}.bin", _ => (CompressedPackagePart?)new CompressedPackagePart(0, [], 0, 0));
        changes.Add(contentTypes, DeflatePart(ReadPart(template, contentTypes)));

        using var edit = await CompressedPackageEdit.CreateAsync(source, changes, Limit, default);
        Assert.Empty(store.Opened);
        Assert.Contains(edit.Segments, segment => !segment.IsSource && segment.Length > 31 * 1024);
        Assert.All(edit.Segments.Where(segment => !segment.IsSource), segment => Assert.InRange(segment.Length, 1, 32 * 1024));
        using var archive = new ZipArchive(new MemoryStream(edit.ToArray()));
        Assert.Equal(template.Entries.Count + additionCount, archive.Entries.Count);
        Assert.Equal(ReadPart(template, contentTypes), ReadPart(archive, contentTypes));
        Assert.Empty(ReadPart(archive, "parts/part799.bin"));
    }

    [Theory]
    [InlineData("")]
    [InlineData("/xl/sheet.xml")]
    [InlineData("xl/../sheet.xml")]
    [InlineData("xl/./sheet.xml")]
    [InlineData("xl//sheet.xml")]
    [InlineData("xl/")]
    [InlineData("xl\\sheet.xml")]
    [InlineData("xl/a%2Fb.xml")]
    [InlineData("xl/a%5cb.xml")]
    [InlineData("xl/a%00.xml")]
    [InlineData("xl/a.xml?query")]
    [InlineData("xl/a.xml#fragment")]
    [InlineData("xl/a./sheet.xml")]
    [InlineData("TEST-RETAIN.TXT")]
    public async Task RejectsInvalidPathsAndExistingCaseAliases(string path)
    {
        var (parent, store, _, _) = await OpenParentAsync();
        using var source = parent;
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            CompressedPackageEdit.CreateAsync(source,
                new Dictionary<string, CompressedPackagePart?> { [path] = new(0, [], 0, 0) }, Limit, default).AsTask());
        Assert.Empty(store.Opened);
    }

    [Fact]
    public async Task RejectsNewCaseAliasesEvenWhenOneEditIsADeletion()
    {
        var (parent, store, _, _) = await OpenParentAsync();
        using var source = parent;
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            CompressedPackageEdit.CreateAsync(source, new Dictionary<string, CompressedPackagePart?>
            {
                ["new.xml"] = new(0, [], 0, 0),
                ["New.xml"] = null,
            }, Limit, default).AsTask());
        Assert.Empty(store.Opened);
    }

    [Theory]
    [InlineData(0, 2, 1)]
    [InlineData(8, 1, 0)]
    [InlineData(8, 2, -1)]
    [InlineData(8, 2, uint.MaxValue)]
    [InlineData(99, 2, 2)]
    public async Task RejectsUnsupportedMethodsAndInvalidLengths(int method, int packedLength, long unpackedLength)
    {
        var (parent, store, _, _) = await OpenParentAsync();
        using var source = parent;
        await Assert.ThrowsAsync<InvalidDataException>(() => CompressedPackageEdit.CreateAsync(source,
            new Dictionary<string, CompressedPackagePart?>
            {
                [Replacement] = new((ushort)method, [new byte[packedLength]], 0, unpackedLength),
            }, Limit, default).AsTask());
        Assert.Empty(store.Opened);
    }

    [Theory]
    [InlineData(1L << 31)]
    [InlineData((1L << 32) + 128)] // An unchecked conversion would admit a 128-byte record.
    public async Task RejectsRetainedZip64RecordBeforeNarrowingItsLength(long recordLength)
    {
        const int chunk = 1 << 20;
        const long total = 5L << 30;
        var store = new RecordingStore();
        var hash = new string('a', 64);
        var id = new ExtendedId(1, Guid.NewGuid());
        var leaf = new FileChunkSlice(0, chunk, new(hash, chunk, hash), 0, hash, id, id);
        var map = new FileChunkMap(total, [.. Enumerable.Range(0, (int)(total / chunk))
            .Select(i => leaf with { StartOffset = (long)i * chunk })]);
        var entry = new ValidatedZipEntry(Retained, 8, 0, 0, recordLength - 64, 1, hash, 0, 64,
            recordLength, map.GetCoveringSlices(0, recordLength));
        var index = new ValidatedZipIndex(ValidatedZipIndex.CurrentFormatVersion, map.PackageDigest, total, 1, [entry]);
        var resource = Guid.NewGuid();
        var root = new DocumentPackageRoot(new(resource, 1, 0), id, new(id, id), id, id);
        var package = new DocumentPackage(resource, 1, 1, DocumentPackage.CurrentReconstructionVersion, root,
            total, map.PackageDigest) { ZipIndexSha256 = index.ComputeDigest() };
        var reader = new GraphDocumentPackageReader((_, _) => ValueTask.FromResult(map), store, total, chunk,
            (_, _) => ValueTask.FromResult<ValidatedZipIndex?>(index));
        using var source = Assert.IsType<ChunkMapStream>(await reader.OpenReadAsync(package));

        var error = await Assert.ThrowsAsync<InvalidDataException>(() => CompressedPackageEdit.CreateAsync(source,
            new Dictionary<string, CompressedPackagePart?>(), total, default).AsTask());
        Assert.Contains("package size", error.Message);
        Assert.Empty(store.Opened);
    }

    [Fact]
    public async Task EnforcesPhysicalAndExpandedLimitsAcrossRetainedAndChangedRecords()
    {
        var (parent, store, _, _) = await OpenParentAsync();
        using var source = parent;
        var edits = new Dictionary<string, CompressedPackagePart?> { [Replacement] = new(0, [], 0, 0) };
        using var candidate = await CompressedPackageEdit.CreateAsync(source, edits, Limit, default);
        var physical = await Assert.ThrowsAsync<InvalidDataException>(() =>
            CompressedPackageEdit.CreateAsync(source, edits, candidate.Length - 1, default).AsTask());
        Assert.Contains("package size", physical.Message);

        using var exact = await CompressedPackageEdit.CreateAsync(source, edits, candidate.Length, default);
        Assert.Equal(candidate.Length, exact.Length);
        var part = DeflatePart(new byte[Limit]);
        edits[Replacement] = part;
        var expanded = await Assert.ThrowsAsync<InvalidDataException>(() =>
            CompressedPackageEdit.CreateAsync(source, edits, Limit, default).AsTask());
        Assert.Contains("expanded size", expanded.Message);
        Assert.Empty(store.Opened);
    }

    [Theory]
    [InlineData("malformed")]
    [InlineData("truncated")]
    [InlineData("crc")]
    [InlineData("expanded length")]
    public async Task PackageValidationRejectsCorruptPayloadsAndMetadata(string corruption)
    {
        var (parent, store, service, _) = await OpenParentAsync();
        using var source = parent;
        var part = DeflatePart("new package part"u8);
        part = corruption switch
        {
            "malformed" => part with { Blocks = [new byte[] { 0x07, 0x00 }] },
            "truncated" => part with { Blocks = [part.Blocks[0][..^1]] },
            "crc" => part with { Crc32 = part.Crc32 ^ 1 },
            "expanded length" => part with { UncompressedBytes = part.UncompressedBytes + 1 },
            _ => throw new ArgumentOutOfRangeException(nameof(corruption)),
        };
        using var edit = await CompressedPackageEdit.CreateAsync(source,
            new Dictionary<string, CompressedPackagePart?> { [Replacement] = part }, Limit, default);
        Assert.Empty(store.Opened);
        var bytes = edit.ToArray();
        await Assert.ThrowsAsync<InvalidDataException>(() => service.CreateAsync("/corrupt.xlsx", bytes, Owner).AsTask());
    }

    private static async Task<(ChunkMapStream Parent, RecordingStore Store, CellBridgeDocumentService Service, byte[] Original)>
        OpenParentAsync()
    {
        using var template = new ZipArchive(new MemoryStream(OfficeDocumentTemplates.CreateExcelWorkbook()));
        using var buffer = new NonSeekableMemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            using (var change = zip.CreateEntry(Replacement).Open())
                change.Write("original"u8);
            using (var remove = zip.CreateEntry(Removed).Open())
                remove.Write("remove"u8);
            foreach (var entry in template.Entries)
            {
                using var input = entry.Open();
                using var output = zip.CreateEntry(entry.FullName, CompressionLevel.NoCompression).Open();
                input.CopyTo(output);
            }
            using var retained = zip.CreateEntry(Retained).Open();
            retained.Write("unchanged"u8);
        }
        var original = buffer.ToArray();
        var store = new RecordingStore();
        var provider = new StorageProvider(new InMemoryDocumentRepository(store), store);
        var service = new CellBridgeDocumentService(provider);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/parent.xlsx", original, Owner));
        var parent = Assert.IsType<ChunkMapStream>(await provider.Packages.OpenReadAsync(head.Package));
        store.Opened.Clear();
        return (parent, store, service, original);
    }

    private static CompressedPackagePart DeflatePart(ReadOnlySpan<byte> bytes) =>
        new(8, [Deflate(bytes)], Crc32.HashToUInt32(bytes), bytes.Length);

    private static byte[] Deflate(ReadOnlySpan<byte> bytes)
    {
        using var buffer = new MemoryStream();
        using (var deflate = new DeflateStream(buffer, CompressionLevel.Fastest, leaveOpen: true))
            deflate.Write(bytes);
        return buffer.ToArray();
    }

    private static byte[] ReadPart(ZipArchive zip, string name)
    {
        using var stream = zip.GetEntry(name)!.Open();
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }

    private sealed class NonSeekableMemoryStream : MemoryStream
    {
        public override bool CanSeek => false;
    }

    private sealed class RecordingStore : IContentStore
    {
        private readonly InMemoryContentStore _inner = new();
        internal List<ContentHandle> Opened { get; } = [];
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
