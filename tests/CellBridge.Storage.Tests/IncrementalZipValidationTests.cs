using System.Buffers.Binary;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using static CellBridge.Storage.Tests.MacroPackagePreservationTests;

namespace CellBridge.Storage.Tests;

public sealed class IncrementalZipValidationTests
{
    private const int Limit = 1024 * 1024;
    private const int MediaLength = 256 * 1024;
    private const string Media = "word/media/picture.bin";
    private static readonly byte[] ContentTypes = """
        <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
          <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
        </Types>
        """u8.ToArray();
    private const string MainXml = """<document xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>""";
    private readonly TestChunkStore _store = new();

    [Theory]
    [InlineData(CompressionLevel.NoCompression)]
    [InlineData(CompressionLevel.Optimal)]
    public async Task ChecksEachZipCrcAcrossBufferBoundaries(CompressionLevel compression)
    {
        var payload = new byte[2 * 65536 + 37];
        for (int i = 0; i < payload.Length; i++) payload[i] = (byte)(i % 251);
        using var output = new MemoryStream();
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            using (var manifest = zip.CreateEntry("[Content_Types].xml", compression).Open()) manifest.Write(ContentTypes);
            using (var main = zip.CreateEntry("word/document.xml", compression).Open()) main.Write(Encoding.UTF8.GetBytes(MainXml));
            using (var media = zip.CreateEntry(Media, compression).Open()) media.Write(payload);
            using (var part = zip.CreateEntry("word/media/check.bin", compression).Open()) part.Write("123456789"u8);
            zip.CreateEntry("word/media/empty.bin");
        }

        var bytes = output.ToArray();
        var index = await Validate(_store.Map(bytes));
        Assert.Equal([0x50363f4eu, 0xcbf43926u, 0u], index.Entries.Skip(2).Select(entry => entry.Crc32));

        // Make both headers agree on the wrong checksum. Only the inflated bytes expose it.
        var (_, central, local) = Offsets(bytes);
        bytes[central + 16] ^= 1;
        bytes[local + 14] ^= 1;
        var error = await Assert.ThrowsAsync<InvalidDataException>(() => Validate(_store.Map(bytes), index));
        Assert.Contains("CRC-32 checksum", error.Message);
    }

    [Fact]
    public async Task IndexDigestCoversThePersistedUtf8AcrossMultipleSerializerBuffers()
    {
        using var output = new MemoryStream();
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            using (var manifest = zip.CreateEntry("[Content_Types].xml").Open()) manifest.Write(ContentTypes);
            using (var main = zip.CreateEntry("word/document.xml").Open()) main.Write(Encoding.UTF8.GetBytes(MainXml));
            for (int i = 0; i < 256; i++) zip.CreateEntry($"word/parts/part-{i}.xml");
        }
        var index = await Validate(_store.Map(output.ToArray()));
        var encoded = JsonSerializer.SerializeToUtf8Bytes(index);
        Assert.True(encoded.Length > JsonSerializerOptions.Default.DefaultBufferSize);
        Assert.Equal(Convert.ToHexStringLower(SHA256.HashData(encoded)), index.ComputeDigest());
        Assert.Equal(index.ComputeDigest(), JsonSerializer.Deserialize<ValidatedZipIndex>(encoded)!.ComputeDigest());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ReusesPersistedMacroMetadataWhenOneRelationshipChanges(bool explicitReference)
    {
        var (parts, main, relationships, _) = CreatePackage(".docm");
        if (explicitReference)
            parts[main] = Replace(parts[main], "<w:document ", """<w:document testId=" rId100 " """);
        for (int i = 0; i < 5; i++)
        {
            parts[$"word/other{i}.xml"] = "<inert />"u8.ToArray();
            parts[$"word/_rels/other{i}.xml.rels"] = Encoding.UTF8.GetBytes($"""
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId{i + 1}" Type="urn:inert" Target="https://example.test/" TargetMode="External"/>
                </Relationships>
                """);
        }

        var original = await MapMacro(parts);
        var initial = await ValidateMacro(original);
        // A fresh stream and JSON round trip model the data available after a restart.
        var parent = JsonSerializer.Deserialize<ValidatedZipIndex>(JsonSerializer.SerializeToUtf8Bytes(initial))!;
        parent.Validate(Limit);
        Assert.Equal(initial.ComputeDigest(), parent.ComputeDigest());

        parts[relationships] = Replace(parts[relationships], "rId99", "rId100");
        var edited = await MapMacro(parts);
        _store.Reads.Clear();
        var candidate = await ValidateMacro(edited, parent);
        Assert.NotEqual(parent.MacroPackage!.VbaEnvelopeSha256, candidate.MacroPackage!.VbaEnvelopeSha256);
        var changed = candidate.Entries.Single(entry => entry.FullName == relationships);
        var changedChunk = edited.Slices[edited.FindSliceIndex(changed.LocalHeaderOffset)].ElementHandle;
        Assert.Equal(new[] { edited.Slices[^1].ElementHandle, changedChunk }, _store.Reads);
        Assert.Equal((await ValidateMacro(edited)).ComputeDigest(), candidate.ComputeDigest());

        _store.Reads.Clear();
        await using var oldStream = new ChunkMapStream(original, _store, Limit);
        await using var newStream = new ChunkMapStream(edited, _store, Limit);
        var plan = MacroPackagePreservation.PlanDeltaAsync(oldStream, newStream, parent, candidate,
            parent.MacroPackage, candidate.MacroPackage, Limit, default);
        if (explicitReference)
            await Assert.ThrowsAsync<InvalidDataException>(() => plan.AsTask());
        else
            Assert.Null(await plan);
        Assert.Equal(new[] { original.Slices[^1].ElementHandle, edited.Slices[^1].ElementHandle }, _store.Reads);
    }

    [Fact]
    public async Task RechecksOrdinaryLinksWhenAnOwnedRelationshipAddsAnArbitraryDependentPart()
    {
        var (parts, _, _, _) = CreatePackage(".docm");
        parts["word/dependency.bin"] = "inert"u8.ToArray();
        const string inbound = "word/_rels/other.xml.rels";
        parts[inbound] = """
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="ordinary" Type="urn:inert" Target="dependency.bin"/>
            </Relationships>
            """u8.ToArray();
        var original = await MapMacro(parts);
        var parent = await ValidateMacro(original);
        Assert.Empty(parent.Entries.Single(entry => entry.FullName == inbound).MacroRelationships!.Links);

        parts[WordRelationships] = Replace(parts[WordRelationships], "</Relationships>",
            """<Relationship Id="dependent" Type="urn:inert" Target="dependency.bin"/></Relationships>""");
        var edited = await MapMacro(parts);
        var candidate = await ValidateMacro(edited, parent);
        Assert.NotEqual(parent.MacroRelationshipScopeSha256, candidate.MacroRelationshipScopeSha256);
        var link = Assert.Single(candidate.Entries.Single(entry => entry.FullName == inbound).MacroRelationships!.Links);
        Assert.Equal("word/dependency.bin", link.Resolved);
        Assert.Equal((await ValidateMacro(edited)).ComputeDigest(), candidate.ComputeDigest());
    }

    private async Task<FileChunkMap> MapMacro(Dictionary<string, byte[]> parts)
    {
        var bytes = InertMacroOfficePackage.WriteParts(parts);
        using var stream = new MemoryStream(bytes);
        var (directory, size, count, _) = await OfficePackageValidation.ReadCentralDirectoryBoundsAsync(
            stream, stream.Length, Limit, default);
        var records = OfficePackageValidation.ParseCentralDirectory(bytes.AsSpan((int)directory, (int)size).ToArray(),
            count, directory, Limit, out _);
        var boundaries = records.Select(record => (int)record.LocalHeaderOffset).Order().Append((int)directory).ToArray();
        return _store.Map([.. boundaries.Zip(boundaries.Skip(1), (start, end) => bytes[start..end]), bytes[(int)directory..]]);
    }

    private async Task<ValidatedZipIndex> ValidateMacro(FileChunkMap map, ValidatedZipIndex? parent = null)
    {
        await using var stream = new ChunkMapStream(map, _store, Limit);
        return await OfficePackageValidation.ValidateChunkedDocumentAsync(stream, "candidate.docm", Limit, parent, default);
    }

    [Fact]
    public async Task InitialOfficeUploadWithPrefixChecksExpandedSizeBeforeAnyWrites()
    {
        var bytes = Create(16, prefix: true);
        Assert.True(bytes.Length < MediaLength);
        await Assert.ThrowsAsync<StorageQuotaExceededException>(() => IndexedDocumentPublicationBuilder.CreateAsync(
            Guid.NewGuid(), "/prefixed.docx", bytes, DocumentSecurity.Create(new("user", "user", "User")),
            _store, new StorageLimits { MaxDocumentBytes = MediaLength - 1 }).AsTask());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ReusesOnlyExactLocalRecordSlicesAfterAnEarlierRecordChangesSize(bool descriptors)
    {
        var original = Map(Create(16, descriptors));
        var parent = await Validate(original);
        var media = parent.Entries.Single(e => e.FullName == Media);
        Assert.True(media.LocalRecordSlices.Length >= 2);

        var editedBytes = Create(4096, descriptors);
        var edited = Map(editedBytes);
        _store.Reads.Clear();
        var result = await Validate(edited, parent);
        var moved = result.Entries.Single(e => e.FullName == Media);
        Assert.NotEqual(media.LocalHeaderOffset, moved.LocalHeaderOffset);
        Assert.Equal(media.LocalRecordSlices.AsEnumerable(), moved.LocalRecordSlices);
        Assert.Equal(parent.TotalExpandedBytes + 4096 - 16, result.TotalExpandedBytes);
        Assert.Equal(edited.PackageDigest, result.PackageDigest);
        Assert.Equal(new[] { edited.Slices[^1].ElementHandle, edited.Slices[0].ElementHandle }, _store.Reads);

        // A change only to the local timestamp must invalidate the entire record,
        // even though the compressed bytes, name, CRC and sizes are all identical.
        editedBytes[(int)moved.LocalHeaderOffset + 10] ^= 1;
        var localChange = Map(editedBytes);
        _store.Reads.Clear();
        var rechecked = await Validate(localChange, result);
        Assert.Equal(moved.UncompressedSha256, rechecked.Entries[^1].UncompressedSha256);
        Assert.Contains(localChange.Slices[^2].ElementHandle, _store.Reads);
        Assert.DoesNotContain(localChange.Slices[0].ElementHandle, _store.Reads);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task DeflateRequiresAFinalBlockAndOnlyAllowsOfficeZeroPaddingEvenWhenSizeAndCrcMatch(bool missingEnd)
    {
        var original = Create(16, mediaBytes: 1024);
        var (directory, central, local) = Offsets(original);
        int start = directory - GetInt(original, central + 20);
        // One DEFLATE stored block enclosing the original 1024 zero bytes.
        // Its final bit changes framing without changing any expanded bytes.
        byte[] valid = [1, 0, 4, 255, 251, .. new byte[1024]];
        var parent = await Validate(WithPayload(valid));
        var padded = await Validate(WithPayload([.. valid, .. new byte[17]]), parent);
        Assert.Equal(parent.Entries[^1].UncompressedSha256, padded.Entries[^1].UncompressedSha256);
        byte[] changed = missingEnd ? [0, .. valid[1..]] : [.. valid, 0x7f, .. new byte[17]];
        await Assert.ThrowsAsync<InvalidDataException>(() => Validate(WithPayload(changed), parent));
        await Assert.ThrowsAsync<InvalidDataException>(() => Validate(WithPayload(changed)));

        FileChunkMap WithPayload(byte[] payload)
        {
            byte[] candidate = [.. original[..start], .. payload, .. original[directory..]];
            int offset = start + payload.Length;
            PutInt(candidate, local + 18, payload.Length);
            PutInt(candidate, offset + central - directory + 20, payload.Length);
            PutInt(candidate, candidate.Length - 6, offset);
            return Map(candidate);
        }
    }

    [Fact]
    public async Task UnsignedDataDescriptorIsValidatedAndIncludedInTheReusableRecord()
    {
        var original = Create(16, descriptors: true);
        var (directory, _, _) = Offsets(original);
        Assert.Equal(0x08074b50, GetInt(original, directory - 16));
        byte[] unsigned = [.. original[..(directory - 16)], .. original[(directory - 12)..]];
        PutInt(unsigned, unsigned.Length - 6, directory - 4);
        var parent = await Validate(Map(unsigned));
        var entry = parent.Entries.Single(e => e.FullName == Media);
        Assert.Equal(entry.LocalHeaderLength + entry.CompressedSize + 12, entry.LocalRecordLength);
        unsigned[directory - 5] ^= 1;
        await Assert.ThrowsAsync<InvalidDataException>(() => Validate(Map(unsigned), parent));
    }

    [Fact]
    public async Task ReusedExpandedBytesCountTowardTheNewLimitWithoutReadingCompressedMedia()
    {
        var parent = await Validate(Map(Create(16)));
        var edited = Map(Create(4096));
        long required = parent.TotalExpandedBytes + 4096 - 16;
        _store.Reads.Clear();
        var error = await Assert.ThrowsAsync<StorageQuotaExceededException>(() => Validate(edited, parent, required - 1));
        Assert.Equal("expanded package bytes", error.Budget);
        Assert.Equal(required, error.Used);
        Assert.DoesNotContain(edited.Slices[^2].ElementHandle, _store.Reads);
        Assert.Equal(required, (await Validate(edited, parent, required)).TotalExpandedBytes);
        Assert.DoesNotContain(edited.Slices[^2].ElementHandle, _store.Reads);
    }

    [Fact]
    public async Task DeflatedPayloadCannotHideItsExpandedSizeBehindMatchingForgedHeaders()
    {
        var bytes = Create(16);
        var parent = await Validate(Map(bytes));
        var (_, media, local) = Offsets(bytes);
        PutInt(bytes, media + 24, 1024);
        PutInt(bytes, local + 22, 1024);
        var map = Map(bytes);
        await Assert.ThrowsAnyAsync<IOException>(() => Validate(map, parent, 32 * 1024));
        await Assert.ThrowsAsync<InvalidDataException>(() => Validate(map, parent));
        var quota = await Assert.ThrowsAsync<StorageQuotaExceededException>(() => Validate(Map(Create(16)), null, 32 * 1024));
        Assert.Equal("expanded package bytes", quota.Budget);
    }

    [Theory]
    [InlineData("overlapping header")]
    [InlineData("duplicate offset")]
    [InlineData("overlapping payload")]
    [InlineData("central directory overlap")]
    [InlineData("encrypted")]
    [InlineData("method")]
    [InlineData("local filename")]
    [InlineData("local extra length")]
    [InlineData("central CRC")]
    [InlineData("body and header CRC")]
    [InlineData("bad UTF8")]
    [InlineData("truncated directory")]
    [InlineData("descriptor")]
    public async Task RejectsMalformedRecordsWithAndWithoutParentIndex(string fault)
    {
        var bytes = Create(16, fault == "descriptor");
        var parent = await Validate(Map(bytes));
        var (directory, media, local) = Offsets(bytes);
        switch (fault)
        {
            case "overlapping header": PutInt(bytes, media + 42, 3); break;
            case "duplicate offset": PutInt(bytes, media + 42, 0); break;
            case "overlapping payload": PutInt(bytes, media + 42, local - 1); break;
            case "central directory overlap": PutInt(bytes, media + 42, directory - 10); break;
            case "encrypted": bytes[media + 8] |= 1; bytes[local + 6] |= 1; break;
            case "method": bytes[local + 8] ^= 8; break;
            case "local filename": bytes[local + 30] ^= 1; break;
            case "local extra length": bytes[local + 29] = 255; break;
            case "central CRC": bytes[media + 16] ^= 1; break;
            case "body and header CRC": bytes[media + 16] ^= 1; bytes[local + 14] ^= 1; break;
            case "bad UTF8": bytes[media + 46] = 255; bytes[local + 30] = 255; break;
            case "truncated directory": PutInt(bytes, bytes.Length - 10, directory - 1); break;
            case "descriptor": bytes[directory - 1] ^= 1; break;
        }
        // Keep the original boundaries even when the candidate offsets are invalid.
        var malformed = MapAt(bytes, directory, local);
        await Assert.ThrowsAsync<InvalidDataException>(() => Validate(malformed, parent));
        await Assert.ThrowsAsync<InvalidDataException>(() => Validate(malformed));
    }

    [Fact]
    public async Task RejectsWrongDocumentTypeDuplicatesAndMissingFooter()
    {
        var map = Map(Create(16));
        var parent = await Validate(map);
        await using var stream = new ChunkMapStream(map, _store, Limit);
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            OfficePackageValidation.ValidateChunkedDocumentAsync(stream, "wrong.pptx", Limit, parent, default).AsTask());
        await Assert.ThrowsAsync<InvalidDataException>(() => Validate(_store.Map(Create(16, duplicate: true)), parent));
        await Assert.ThrowsAsync<InvalidDataException>(() => Validate(_store.Map(Create(16)[..^1]), parent));
    }

    [Fact]
    public async Task RechunkingUnchangedBytesRequiresFreshInflationAndIntegrityChecks()
    {
        var bytes = Create(16);
        var parent = await Validate(Map(bytes));
        var (directory, _, local) = Offsets(bytes);
        var rechunked = _store.Map(bytes[..local], bytes[local..(local + 32)], bytes[(local + 32)..directory], bytes[directory..]);
        _store.Reads.Clear();
        var result = await Validate(rechunked, parent);
        Assert.NotEqual(parent.PackageDigest, result.PackageDigest);
        Assert.Contains(rechunked.Slices[2].ElementHandle, _store.Reads);
        Assert.Equal(parent.TotalExpandedBytes, result.TotalExpandedBytes);
        _store.Data[rechunked.Slices[2].ElementHandle.Key][2] ^= 1;
        await Assert.ThrowsAsync<StorageCorruptionException>(() => Validate(rechunked, parent));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public async Task WholeFileValidationIsolatesSmallMediaAndTheDirectoryWithoutReopeningTheZip(bool descriptors, bool prefix)
    {
        var bytes = Create(16, descriptors, mediaBytes: 32, prefix: prefix);
        var (directory, _, media) = Offsets(bytes);
        bytes[^2] = 3;
        using var stream = new MemoryStream([.. bytes, 1, 2, 3]);
        var validated = await OfficePackageValidation.ValidateWholeFileAsync(stream, "/file.docx", Limit, default);
        Assert.Equal([media, directory], validated.ChunkBoundaries);
    }

    [Fact]
    public async Task ValidatesZip64EndRecordsAndRejectsMismatchedOrOverflowingBounds()
    {
        var bytes = Create(16);
        int eocd = bytes.Length - 22;
        int directory = GetInt(bytes, eocd + 16);
        using var buffer = new MemoryStream();
        buffer.Write(bytes.AsSpan(0, eocd));
        using var writer = new BinaryWriter(buffer);
        writer.Write(0x06064b50);
        writer.Write(44L);
        writer.Write((ushort)45);
        writer.Write((ushort)45);
        writer.Write(0L);
        writer.Write(3L);
        writer.Write(3L);
        writer.Write((long)eocd - directory);
        writer.Write((long)directory);
        writer.Write(0x07064b50);
        writer.Write(0);
        writer.Write((long)eocd);
        writer.Write(1);
        bytes.AsSpan(eocd + 8, 12).Fill(0xFF);
        writer.Write(bytes.AsSpan(eocd));
        var zip64 = buffer.ToArray();
        var whole = await OfficePackageValidation.ValidateWholeFileAsync(buffer, "/file.docx", Limit, default);
        Assert.Empty(whole.ChunkBoundaries);
        var index = await Validate(_store.Map(zip64));
        Assert.Equal(3, index.Entries.Length);
        zip64[eocd + 32] = 4;
        await Assert.ThrowsAsync<InvalidDataException>(() => Validate(_store.Map(zip64), index));
        zip64[eocd + 32] = 3;
        zip64.AsSpan(eocd + 64, 8).Fill(0xFF);
        await Assert.ThrowsAsync<InvalidDataException>(() => Validate(_store.Map(zip64), index));
    }

    [Fact]
    public async Task LongZipCommentDoesNotRequireReadingTheLastPicture()
    {
        var bytes = Create(16);
        var (directory, _, local) = Offsets(bytes);
        bytes[^1] = 255;
        bytes[^2] = 255;
        Array.Resize(ref bytes, bytes.Length + ushort.MaxValue);
        var map = MapAt(bytes, directory, local);
        var index = await Validate(map);
        _store.Reads.Clear();
        await Validate(map, index);
        Assert.Equal(map.Slices[^1].ElementHandle, Assert.Single(_store.Reads));
    }

    private async Task<ValidatedZipIndex> Validate(FileChunkMap map, ValidatedZipIndex? parent = null, long maxBytes = Limit)
    {
        await using var stream = new ChunkMapStream(map, _store, Limit);
        return await OfficePackageValidation.ValidateChunkedDocumentAsync(stream, "candidate.docx", maxBytes, parent, default);
    }

    private FileChunkMap Map(byte[] bytes)
    {
        var (directory, _, local) = Offsets(bytes);
        return MapAt(bytes, directory, local);
    }

    private FileChunkMap MapAt(byte[] bytes, int directory, int local) =>
        _store.Map(bytes[..local], bytes[local..(local + 64)], bytes[(local + 64)..directory], bytes[directory..]);

    private static (int Directory, int Media, int Local) Offsets(byte[] bytes)
    {
        int directory = GetInt(bytes, bytes.Length - 6);
        int central = directory;
        for (int i = 0; i < 2; i++)
            central += 46 + U16(central + 28) + U16(central + 30) + U16(central + 32);
        return (directory, central, GetInt(bytes, central + 42));

        ushort U16(int offset) => BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(offset));
    }

    private static int GetInt(byte[] bytes, int offset) => BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(offset));
    private static void PutInt(byte[] bytes, int offset, int value) => BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(offset), value);

    private static byte[] Create(int xmlBytes, bool descriptors = false, bool duplicate = false, int mediaBytes = MediaLength, bool prefix = false)
    {
        using MemoryStream output = descriptors ? new WriteOnlyBuffer() : new MemoryStream();
        if (prefix) output.Write("prefix"u8);
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            Write("[Content_Types].xml", ContentTypes);
            Write("word/document.xml", Encoding.UTF8.GetBytes(MainXml + new string(' ', xmlBytes)));
            Write(Media, new byte[mediaBytes], CompressionLevel.Optimal);
            if (duplicate) Write("WORD/document.xml", "duplicate"u8);

            void Write(string name, ReadOnlySpan<byte> bytes, CompressionLevel level = CompressionLevel.NoCompression)
            {
                var entry = zip.CreateEntry(name, level);
                entry.LastWriteTime = new DateTimeOffset(2025, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var part = entry.Open();
                part.Write(bytes);
            }
        }
        return output.ToArray();
    }

    private sealed class WriteOnlyBuffer : MemoryStream
    {
        public override bool CanSeek => false;
    }
}
