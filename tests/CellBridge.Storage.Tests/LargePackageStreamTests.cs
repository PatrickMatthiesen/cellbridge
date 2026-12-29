using System.Buffers.Binary;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.Storage.Tests;

public sealed class LargePackageStreamTests
{
    private const int MiB = 1 << 20;

    [Fact]
    public async Task RejectsOversizedDirectoryBeforeLoadingItsBytes()
    {
        // The 42-byte end probe is in a separate chunk from the directory.
        const int padding = 16 * MiB;
        var tail = new byte[42];
        BinaryPrimitives.WriteUInt32LittleEndian(tail.AsSpan(20), 0x06054b50);
        BinaryPrimitives.WriteUInt16LittleEndian(tail.AsSpan(28), 1000);
        BinaryPrimitives.WriteUInt16LittleEndian(tail.AsSpan(30), 1000);
        BinaryPrimitives.WriteUInt32LittleEndian(tail.AsSpan(32), padding + 20);
        BinaryPrimitives.WriteUInt32LittleEndian(tail.AsSpan(36), 1);
        var store = new TestChunkStore();
        await using var stream = WithPadding(store, [0], padding, tail);
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            OfficePackageValidation.ValidateWholeFileAsync(stream, "/video.pptx", 10L << 30, default).AsTask());
        Assert.Equal(stream.ChunkMap.Slices[^1].ElementHandle, Assert.Single(store.Reads));
    }

    [Fact]
    public async Task MacroPreservationAllowsLargePackagesWithSmallVbaProjects()
    {
        var (parts, _, _, project) = MacroPackagePreservationTests.CreatePackage(".xlsm");
        var module = new VbaProjectComparisonTests.Module("Module1", "' CellBridge test\r\n");
        parts[project] = VbaProjectComparisonTests.MakeProject([module]);
        var provider = StorageTestDocuments.Memory(limits: new() { MaxDocumentBytes = 10L << 30 });
        var service = new CellBridgeDocumentService(provider);
        var head = (await service.CreateAsync("/large.xlsm", InertMacroOfficePackage.WriteParts(parts), TestActor.Value))!;
        var operation = new SaveOperationIdentity(head.LifecycleGeneration, SaveOperationFamily.WholeFile, 0, "rewrite");
        var preparation = (await provider.Documents.PrepareSaveAsync(head.ResourceId, new(0, operation, [])
            { IncludeBindings = true }))!;

        // Move only the central directory past 2 GiB. The unchanged offsets in the
        // directory still point to the original small local records.
        parts[project] = VbaProjectComparisonTests.MakeProject([module], cacheBytes: 120);
        var bytes = InertMacroOfficePackage.WriteParts(parts);
        const long gap = 3L << 30;
        int offset = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(bytes.Length - 6));
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(bytes.Length - 6), checked((uint)(offset + gap)));
        await using var stream = WithPadding(new TestChunkStore(), bytes[..offset], gap, bytes[offset..]);
        var validated = await OfficePackageValidation.ValidateWholeFileAsync(stream, head.Path,
            provider.Limits.MaxDocumentBytes, default);
        await using var preserved = await PreservedMacroFile.PrepareAsync(preparation, stream, validated.MacroPackage,
            true, provider.Documents, provider.Content, provider.Limits, default, wholeCandidate: validated);
        Assert.NotNull(preserved);
        Assert.Equal(preparation.CurrentZipIndex!.MacroPackage, preserved.File!.Value.ValidatedZip!.MacroPackage);
    }

    private static ChunkMapStream WithPadding(TestChunkStore store, byte[] prefix, long gap, byte[] tail)
    {
        var slices = store.Map(prefix, new byte[MiB], tail).Slices;
        var padding = Enumerable.Range(0, checked((int)(gap / MiB)))
            .Select(i => slices[1] with { StartOffset = prefix.Length + (long)i * MiB });
        var map = new FileChunkMap(prefix.Length + gap + tail.Length,
            [slices[0], .. padding, slices[2] with { StartOffset = prefix.Length + gap }]);
        return new ChunkMapStream(map, store, MiB + 2);
    }

    [Fact]
    public async Task TenGiBGraphCanResumeAndReuseARecordLargerThanFourGiB()
    {
        // Repeat a verified leaf so this exercises real offsets and slice counts without storing 10 GiB.
        const int leafLength = MiB;
        const long totalLength = 10L << 30;
        byte[] bytes = new byte[leafLength];
        bytes[0] = 0x12;
        bytes[^1] = 0x34;
        var store = new TestChunkStore();
        var leaf = Assert.Single(store.Map(bytes).Slices);
        var map = new FileChunkMap(totalLength, [.. Enumerable.Range(0, (int)(totalLength / leafLength))
            .Select(i => leaf with { StartOffset = (long)i * leafLength })]);

        const long start = (5L << 30) + 17;
        const long payload = (4L << 30) + 19;
        const int header = 60;
        const long recordLength = header + payload;
        var record = new ValidatedZipEntry("ppt/media/video.bin", 0, 0, 0, payload, payload,
            leaf.DataSha256, start, header, recordLength, default);
        var index = new OfficePackageValidation.ValidatedDocumentResult(payload, [record], [], null, null, collectsCollaborationIds: false)
            .ToIndex(map);
        var restored = JsonSerializer.Deserialize<ValidatedZipIndex>(JsonSerializer.SerializeToUtf8Bytes(index))!;
        var scope = new IndexedGraphScope(Guid.NewGuid(), 1, 0);
        var id = leaf.DataObjectId;
        var root = new DocumentPackageRoot(scope, id, new(id, id), id, id);
        var package = new DocumentPackage(scope.ResourceId, 1, 1, DocumentPackage.CurrentReconstructionVersion,
            root, totalLength, map.PackageDigest) { ZipIndexSha256 = index.ComputeDigest() };
        var reader = new GraphDocumentPackageReader((_, _) => ValueTask.FromResult(map), store,
            totalLength, leaf.ElementHandle.Length, (_, _) => ValueTask.FromResult<ValidatedZipIndex?>(restored));
        await using var stream = Assert.IsType<ChunkMapStream>(await reader.OpenReadAsync(package));
        var entry = Assert.Single(stream.ZipIndex!.Entries);
        Assert.Equal(recordLength, entry.LocalRecordLength);
        Assert.True(map.MatchesCoveringSlices(start, recordLength, entry.LocalRecordSlices));
        Assert.False(map.MatchesCoveringSlices(start, recordLength - 1, entry.LocalRecordSlices));
        var truncated = entry with { LocalRecordSlices = entry.LocalRecordSlices[..^1] };
        Assert.Throws<StorageCorruptionException>(() => (restored with { Entries = [truncated] }).Validate(totalLength));
        Assert.Empty(store.Reads);

        const long resume = (9L << 30) - 1;
        Assert.Equal(resume, stream.Seek(resume - totalLength, SeekOrigin.End));
        byte[] boundary = new byte[2];
        await stream.ReadExactlyAsync(boundary);
        Assert.Equal(new byte[] { 0x34, 0x12 }, boundary);
        Assert.Equal(resume + 2, stream.Position);
        Assert.Single(store.Reads);
    }
}
