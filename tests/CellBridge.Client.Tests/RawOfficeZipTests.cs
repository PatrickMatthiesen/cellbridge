using System.Buffers.Binary;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Client.Tests;

public sealed class RawOfficeZipTests
{
    private const string ArchiveComment = "package comment";
    private const string EmbeddedWorkbook = "ppt/embeddings/workbook.xlsx";
    private static ReadOnlySpan<byte> Prefix => "package prefix"u8;
    private static readonly OfficePackageLimits Limits = new();

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(true, false, false)]
    [InlineData(true, true, false)]
    [InlineData(true, true, true)]
    public async Task WarmedDirectoryAndPartsOpenAcrossViewsWithoutReadingMedia(bool comment, bool mediaBetweenParts,
        bool splitDirectory)
    {
        var (source, store, kept, changed, media, tail) = await IndexedArchiveAsync(comment,
            mediaBetweenParts: mediaBetweenParts, splitDirectory: splitDirectory);
        using (source)
        {
            await OfficePackagePrefetch.WarmAsync(source, CancellationToken.None);
            Assert.Equal(0, source.Position);
            Assert.Equal(splitDirectory ? [tail, source.ChunkMap.Slices[^2].ElementHandle, changed, kept]
                : new[] { tail, changed, kept }, store.Reads);
            Assert.Equal(splitDirectory ? new[] { 1, 3 } : [3], store.BatchSizes);
            store.AllowReads = false;
            using var raw = new RawOfficeZip(ReadEditorInput(source), Limits, Budget());
            Assert.Equal("kept", raw.ReadXml("keep.xml", Budget()).Root!.Name.LocalName);
            using var edit = raw.RewriteForEditor(new Dictionary<string, XDocument> { ["change.xml"] = new(new XElement("larger-replacement")) },
                new HashSet<string>(), Limits, Budget());
            Assert.IsType<CompositePackageStream>(edit);
            await OfficePackagePrefetch.WarmAsync(edit, CancellationToken.None);
            source.Dispose();
            using var reopened = new RawOfficeZip(ReadEditorInput(edit), Limits, Budget());
            Assert.Equal("larger-replacement", reopened.ReadXml("change.xml", Budget()).Root!.Name.LocalName);
            Assert.Equal("kept", reopened.ReadXml("keep.xml", Budget()).Root!.Name.LocalName);
            Assert.DoesNotContain(media, store.Reads);
        }
    }

    [Fact]
    public async Task WarmEditEdgesBatchesPartialSlicesWhileKeepingReusableMediaCold()
    {
        var (source, store, kept, changed, media, _) = await IndexedArchiveAsync(comment: false, mediaBetweenParts: true);
        using (source)
        {
            var slices = source.ChunkMap.Slices;
            using var edit = new CompositePackageStream(source, [
                ZipSegment.FromParent(slices[0].StartOffset + 1, slices[0].Length - 1),
                ZipSegment.FromParent(slices[1].StartOffset, slices[1].Length),
                ZipSegment.FromParent(slices[2].StartOffset, slices[2].Length - 1),
            ], slices[0].Length + slices[1].Length + slices[2].Length - 2, null);

            await OfficePackagePrefetch.WarmEditEdgesAsync(edit, CancellationToken.None);

            Assert.Equal(new[] { changed, kept }, store.Reads);
            Assert.Equal(2, Assert.Single(store.BatchSizes));
            Assert.DoesNotContain(media, store.Reads);
            Assert.Equal(0, edit.Position);
        }
    }

    [Fact]
    public async Task WarmUpCanCancelAndHonorsThePhysicalCacheBudget()
    {
        var (source, store, kept, changed, media, tail) = await IndexedArchiveAsync(comment: false, largePart: true);
        using (source)
        {
            using var cancellation = new CancellationTokenSource();
            store.BeforeRead = ct =>
            {
                cancellation.Cancel();
                return Task.FromCanceled(ct);
            };
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                OfficePackagePrefetch.WarmAsync(source, cancellation.Token).AsTask());
            Assert.Equal(0, source.Position);
            Assert.Equal(tail, Assert.Single(store.Reads));
            store.Reads.Clear();
            store.BeforeRead = null;
            await OfficePackagePrefetch.WarmAsync(source, CancellationToken.None);
            Assert.Equal(new[] { tail, kept }, store.Reads);
            Assert.DoesNotContain(changed, store.Reads);
            Assert.DoesNotContain(media, store.Reads);
        }
    }

    private static async Task<(ChunkMapStream Stream, AsyncZipStore Store, ContentHandle Kept, ContentHandle Changed,
        ContentHandle Media, ContentHandle Tail)> IndexedArchiveAsync(bool comment, bool largePart = false,
        bool mediaBetweenParts = false, bool splitDirectory = false)
    {
        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            var change = largePart ? "<original>" + new string('a', 4 * 1024 * 1024) + "</original>" : "<original/>";
            var parts = new[] { ("change.xml", change), ("keep.xml", "<kept/>"), ("media.bin", new string('a', 2000)) };
            if (mediaBetweenParts) (parts[1], parts[2]) = (parts[2], parts[1]);
            foreach (var (name, value) in parts)
            {
                using var output = zip.CreateEntry(name, CompressionLevel.NoCompression).Open();
                output.Write(Encoding.UTF8.GetBytes(value));
            }
            zip.Comment = ArchiveComment;
        }

        var bytes = buffer.ToArray();
        var records = ReadCentralDirectory(bytes);
        if (!comment)
        {
            Array.Resize(ref bytes, bytes.Length - ArchiveComment.Length);
            BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(bytes.Length - 2), 0);
        }
        var store = new AsyncZipStore();
        var directory = records[0].Offset;
        var starts = records.Select(record => record.LocalOffset).Append(directory);
        if (splitDirectory) starts = starts.Append(records[1].Offset);
        var boundaries = starts.Append(bytes.Length).ToArray();
        var slices = new List<FileChunkSlice>();
        for (int i = 0; i < boundaries.Length - 1; i++)
        {
            byte[] element = bytes[boundaries[i]..boundaries[i + 1]];
            string key = Convert.ToHexStringLower(SHA256.HashData(element));
            var handle = new ContentHandle(key, element.Length, key);
            store.Objects.Add(key, element);
            var elementId = new ExtendedId((uint)i + 1, Guid.Empty);
            slices.Add(new(boundaries[i], element.Length, handle, 0, key, elementId, elementId, elementId, elementId));
        }
        var map = new FileChunkMap(bytes.Length, [.. slices]);
        var entries = records.Select((record, i) =>
        {
            int header = 30 + ReadUInt16(bytes, record.LocalOffset + 26) + ReadUInt16(bytes, record.LocalOffset + 28);
            var size = ReadInt32(bytes, record.Offset + 24);
            var hash = Convert.ToHexStringLower(SHA256.HashData(bytes.AsSpan(record.LocalOffset + header, size)));
            return new ValidatedZipEntry(record.Name, 0, 0, 0, size, size, hash, record.LocalOffset, header,
                slices[i].Length, map.GetCoveringSlices(record.LocalOffset, slices[i].Length));
        }).ToArray();
        var zipIndex = new ValidatedZipIndex(ValidatedZipIndex.CurrentFormatVersion, map.PackageDigest, bytes.Length,
            entries.Sum(entry => entry.UncompressedBytes), [.. entries]);
        var id = Guid.NewGuid();
        var rootId = new ExtendedId(1, id);
        var root = new DocumentPackageRoot(new IndexedGraphScope(id, 1, 0), rootId, new(rootId, rootId), rootId, rootId);
        var package = new DocumentPackage(id, 1, 1, DocumentPackage.CurrentReconstructionVersion, root, bytes.Length, map.PackageDigest)
        {
            ZipIndexSha256 = zipIndex.ComputeDigest(),
        };
        var reader = new GraphDocumentPackageReader((_, _) => ValueTask.FromResult(map), store, bytes.Length, bytes.Length,
            (_, _) => ValueTask.FromResult<ValidatedZipIndex?>(zipIndex));
        var stream = Assert.IsType<ChunkMapStream>(await reader.OpenReadAsync(package));
        return (stream, store, slices[mediaBetweenParts ? 2 : 1].ElementHandle, slices[0].ElementHandle,
            slices[mediaBetweenParts ? 1 : 2].ElementHandle, slices[^1].ElementHandle);
    }

    private sealed class AsyncZipStore : IContentStore, IContentBatchReader
    {
        internal Dictionary<string, byte[]> Objects { get; } = new(StringComparer.Ordinal);
        internal List<ContentHandle> Reads { get; } = [];
        internal List<int> BatchSizes { get; } = [];
        internal bool AllowReads { get; set; } = true;
        internal Func<CancellationToken, Task>? BeforeRead { get; set; }
        public bool Durable => false;
        public bool Shared => false;

        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken ct = default) =>
            throw new NotSupportedException();

        public async ValueTask<IReadOnlyDictionary<string, byte[]>> ReadManyAsync(
            IReadOnlyCollection<ContentHandle> handles, CancellationToken ct = default)
        {
            BatchSizes.Add(handles.Count);
            var result = new Dictionary<string, byte[]>(StringComparer.Ordinal);
            foreach (var handle in handles)
            {
                await using var stream = await OpenReadAsync(handle, ct);
                var bytes = new byte[handle.Length];
                await stream.ReadExactlyAsync(bytes, ct);
                result.Add(handle.Key, bytes);
            }
            return result;
        }

        public async ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken ct = default)
        {
            Assert.True(AllowReads, "The synchronous ZIP reader missed a warmed chunk.");
            Reads.Add(handle);
            if (BeforeRead is { } before) await before(ct);
            await Task.Yield();
            return new MemoryStream(Objects[handle.Key], writable: false);
        }
    }

    [Fact]
    public void ReusingASnapshotStillChecksLimitsAndNeverCachesFailedValidation()
    {
        var snapshot = new RawOfficeZip.Snapshot(CreateCompressedArchive(2));
        using (var first = snapshot.Open(Limits, Budget()))
            Assert.Equal(2048, first.ExpandedBytes);
        Assert.Throws<InvalidDataException>(() => snapshot.Open(Limits with { MaxExpandedBytes = 2047 }, Budget()));
        Assert.Throws<InvalidDataException>(() => snapshot.Open(Limits with { MaxPartBytes = 1023 }, Budget()));
        Assert.Throws<InvalidDataException>(() => snapshot.Open(Limits with { MaxEntries = 1 }, Budget()));

        var malformed = CreateCompressedArchive(1);
        UnderstateFirstEntrySize(malformed);
        var invalid = new RawOfficeZip.Snapshot(malformed);
        Assert.Throws<InvalidDataException>(() => invalid.Open(Limits, Budget()));
        Assert.Throws<InvalidDataException>(() => invalid.Open(Limits, Budget()));
    }

    [Theory]
    [InlineData("ordinary")]
    [InlineData("owned")]
    [InlineData("slice")]
    [InlineData("positioned")]
    public void EditorProjectionVerifiesActualExpandedSizesOfExternalStreams(string streamKind)
    {
        var archive = CreateCompressedArchive(1);
        UnderstateFirstEntrySize(archive);
        var prefixed = new byte[archive.Length + 1];
        archive.CopyTo(prefixed, 1);
        using var stream = streamKind switch
        {
            "owned" => BrowserPackageInput.CreateOwnedStream(archive),
            "slice" => new MemoryStream(prefixed, 1, archive.Length, writable: false, publiclyVisible: true),
            "positioned" => new MemoryStream(prefixed, writable: false) { Position = 1 },
            _ => new MemoryStream(archive, writable: false)
        };
        var input = ReadEditorInput(stream, projectSavedPackage: true);

        Assert.False(input.VerifiedProjection);
        Assert.Throws<InvalidDataException>(() => new RawOfficeZip(input, Limits, Budget()));
    }

    [Fact]
    public void OwnedCandidateSharesBytesForOneProjectionAndCommitButRequiresValidation()
    {
        var archive = CreateCompressedArchive(1);
        using var candidate = BrowserPackageInput.CreateOwnedStream(archive);
        var input = ReadEditorInput(candidate, projectSavedPackage: true);
        Assert.False(input.VerifiedProjection);
        Assert.Same(archive, input.Bytes);
        Assert.Equal(candidate.Length, candidate.Position);
        Assert.True(MemoryMarshal.TryGetArray(BrowserPackageInput.GetCommitBytes(candidate), out var committed));
        Assert.Same(input.Bytes, committed.Array);
        candidate.Position = 0;
        Assert.NotSame(input.Bytes, ReadEditorInput(candidate, projectSavedPackage: true).Bytes);
    }

    [Fact]
    public void AuthoringTransfersOnlyTheLogicalZipWithoutCopyingSpareCapacity()
    {
        var archive = CreateCompressedArchive(1);
        using var author = new MemoryStream(archive.Length + 100_000);
        author.Write(archive);
        var storage = author.GetBuffer();
        storage.AsSpan(archive.Length).Fill(0x7f);

        using var candidate = BrowserPackageInput.TakeAuthoringStream(author);
        Assert.False(author.CanWrite);
        Assert.False(candidate.CanWrite);
        Assert.False(candidate.TryGetBuffer(out _));
        Assert.Equal(0, candidate.Position);
        Assert.Equal(archive, candidate.ToArray());
        Assert.Throws<InvalidDataException>(() =>
            RawOfficeZip.EditorInput.Read(candidate, archive.Length - 1, "Size limit", projectSavedPackage: true));
        var projection = RawOfficeZip.EditorInput.Read(candidate, archive.Length, "Size limit", projectSavedPackage: true);
        Assert.Same(storage, projection.Bytes);
        Assert.False(projection.VerifiedProjection);
        Assert.Equal(archive.Length, candidate.Position);
        Assert.True(projection.Content.SequenceEqual(archive));
        using var zip = new RawOfficeZip(projection, Limits, Budget());
        Assert.Equal(archive.Length, zip.PackageBytes);
        using var unchanged = zip.UnchangedForEditor();
        Assert.Equal(archive, unchanged.ToArray());
        var commit = BrowserPackageInput.GetCommitBytes(candidate);
        Assert.True(MemoryMarshal.TryGetArray(commit, out var segment));
        Assert.Same(storage, segment.Array);
        Assert.True(commit.Span.SequenceEqual(archive));
    }

    [Fact]
    public void VerifiedProjectionCanOnlyUseTheWholeEditorStreamOnce()
    {
        var bytes = CreateCompressedArchive(1);
        using var source = BrowserPackageInput.CreateOwnedStream(bytes);
        var sourceInput = ReadEditorInput(source);
        using var zip = new RawOfficeZip(sourceInput, Limits, Budget());
        using var output = zip.UnchangedForEditor();
        UnderstateFirstEntrySize(bytes);

        output.Position = 1;
        Assert.False(ReadEditorInput(output, projectSavedPackage: true).VerifiedProjection);
        output.Position = 0;
        Assert.False(ReadEditorInput(output).VerifiedProjection);
        output.Position = 0;
        var projection = ReadEditorInput(output, projectSavedPackage: true);
        Assert.True(projection.VerifiedProjection);
        Assert.NotSame(bytes, projection.Bytes);
        Assert.Same(sourceInput.Bytes, projection.Bytes);
        using var verified = new RawOfficeZip(projection, Limits, Budget());
        Assert.Equal(1024, verified.ExpandedBytes);
        output.Position = 0;
        Assert.False(ReadEditorInput(output, projectSavedPackage: true).VerifiedProjection);
    }

    [Fact]
    public void ArbitraryStreamCannotRetainTheEditorSnapshotThroughRead()
    {
        var archive = CreateCompressedArchive(1);
        using var source = new RetainingReadStream(archive);
        var input = ReadEditorInput(source);

        Assert.NotEmpty(source.Buffers);
        Assert.All(source.Buffers, buffer => Assert.NotSame(input.Bytes, buffer));
        using var zip = new RawOfficeZip(input, Limits, Budget());
        using var output = zip.UnchangedForEditor();
        Assert.Equal(archive, output.ToArray());
    }

    [Fact]
    public async Task EditorOutputDoesNotExposeItsBufferThroughStreamCopies()
    {
        var bytes = CreateCompressedArchive(1);
        using var source = new MemoryStream(bytes);
        using var zip = new RawOfficeZip(ReadEditorInput(source), Limits, Budget());
        using var output = zip.UnchangedForEditor();
        using var destination = new ClearingWriteStream();

        Assert.False(output.CanWrite);
        Assert.False(output.TryGetBuffer(out _));
        output.WriteTo(destination);
        output.CopyTo(destination);
        output.Position = 0;
        await output.CopyToAsync(destination);
        Assert.Equal(bytes, output.ToArray());
    }

    [Fact]
    public void ExposingCommitBytesRevokesProjectionProvenance()
    {
        using var source = new MemoryStream(CreateCompressedArchive(1));
        using var zip = new RawOfficeZip(ReadEditorInput(source), Limits, Budget());
        using var output = zip.UnchangedForEditor();
        Assert.True(MemoryMarshal.TryGetArray(BrowserPackageInput.GetCommitBytes(output), out var committed));
        UnderstateFirstEntrySize(committed.AsSpan());

        var input = ReadEditorInput(output, projectSavedPackage: true);
        Assert.False(input.VerifiedProjection);
        Assert.Throws<InvalidDataException>(() => new RawOfficeZip(input, Limits, Budget()));
    }

    [Fact]
    public void VerifiedRewriteSkipsInflationOnProjectionAndRechecksDeclaredLimits()
    {
        using var source = new MemoryStream(CreateCompressedArchive(512));
        using var zip = new RawOfficeZip(ReadEditorInput(source), Limits, Budget());
        var changes = new Dictionary<string, XDocument> { ["added.xml"] = new(new XElement("added")) };
        using var output = zip.RewriteForEditor(changes, new HashSet<string>(), Limits, Budget());
        Assert.Throws<InvalidDataException>(() => RawOfficeZip.EditorInput.Read(output, output.Length - 1, "Size limit",
            projectSavedPackage: true));
        var projection = ReadEditorInput(output, projectSavedPackage: true);
        Assert.True(projection.VerifiedProjection);
        using var regularStream = new MemoryStream(output.ToArray());
        var regular = ReadEditorInput(regularStream, projectSavedPackage: true);
        Assert.False(regular.VerifiedProjection);

        using var warmProjection = new RawOfficeZip(projection, Limits, Budget());
        using var warmRegular = new RawOfficeZip(regular, Limits, Budget());
        var allocatedBefore = GC.GetAllocatedBytesForCurrentThread();
        using var verified = new RawOfficeZip(projection, Limits, Budget());
        var projectionBytes = GC.GetAllocatedBytesForCurrentThread() - allocatedBefore;
        allocatedBefore = GC.GetAllocatedBytesForCurrentThread();
        using var fullyValidated = new RawOfficeZip(regular, Limits, Budget());
        var regularBytes = GC.GetAllocatedBytesForCurrentThread() - allocatedBefore;

        Assert.True(regularBytes - projectionBytes > 64 * 1024,
            $"Expected allocations for full inflation, got {regularBytes:N0} vs. {projectionBytes:N0} bytes.");
        Assert.Equal(fullyValidated.ExpandedBytes, verified.ExpandedBytes);
        Assert.Equal("added", verified.ReadXml("added.xml", Budget()).Root!.Name.LocalName);
        Assert.Throws<InvalidDataException>(() => new RawOfficeZip(projection, Limits with { MaxPartBytes = 1023 }, Budget()));
        Assert.Throws<InvalidDataException>(() => new RawOfficeZip(projection,
            Limits with { MaxExpandedBytes = verified.ExpandedBytes - 1 }, Budget()));
        Assert.Throws<InvalidDataException>(() => new RawOfficeZip(projection, Limits with { MaxEntries = 512 }, Budget()));
        Assert.True(MemoryMarshal.TryGetArray(BrowserPackageInput.GetCommitBytes(output), out var committed));
        Assert.Same(projection.Bytes, committed.Array);
        Assert.Equal(projection.Bytes.Length, committed.Count);
    }

    [Fact]
    public void RewritePreservesPrefixCommentAndUntouchedRecordsWithReversedCentralDirectory()
    {
        using var buffer = new NonSeekableMemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            zip.Comment = ArchiveComment;
            foreach (var name in new[] { "remove.xml", "keep.xml", "change.xml" })
            {
                var entry = zip.CreateEntry(name);
                entry.Comment = $"Comment for {name}";
                using var stream = entry.Open();
                stream.Write("<original />"u8);
            }
        }

        var original = ReverseCentralDirectoryAndAddPrefix(buffer.ToArray());
        var before = ReadCentralDirectory(original);
        Assert.Equal(new[] { "change.xml", "keep.xml", "remove.xml" }, before.Select(entry => entry.Name));
        Assert.NotEqual(0, original[before[1].LocalOffset + 6] & 8);

        var budget = new PackageMemoryBudget(Limits.MaxSessionBytes);
        using var raw = new RawOfficeZip(original, Limits.MaxExpandedBytes, budget);
        var changes = new Dictionary<string, XDocument>
        {
            ["add.xml"] = new(new XElement("added")),
            ["CHANGE.xml"] = new(new XElement("changed"))
        };
        var edited = raw.Rewrite(changes, new HashSet<string> { "remove.xml" }, Limits, budget);

        var after = ReadCentralDirectory(edited);
        Assert.Equal(new[] { "change.xml", "keep.xml", "add.xml" }, after.Select(entry => entry.Name));
        Assert.Equal(Prefix.ToArray(), edited[..Prefix.Length]);
        Assert.Equal(Prefix.Length, after[1].LocalOffset);
        Assert.Equal(original[before[1].LocalOffset..before[0].LocalOffset],
            edited[after[1].LocalOffset..after[0].LocalOffset]);
        var keptCentral = original.AsSpan(before[1].Offset, before[1].Length).ToArray();
        BinaryPrimitives.WriteInt32LittleEndian(keptCentral.AsSpan(42), after[1].LocalOffset);
        Assert.Equal(keptCentral, edited.AsSpan(after[1].Offset, after[1].Length).ToArray());

        using var reopened = new ZipArchive(new MemoryStream(edited));
        Assert.Equal(ArchiveComment, reopened.Comment);
        Assert.Equal("original", ReadRoot(reopened, "keep.xml"));
        Assert.Equal("changed", ReadRoot(reopened, "change.xml"));
        Assert.Equal("added", ReadRoot(reopened, "add.xml"));
    }

    [Fact]
    public void EditorRewriteReopensWithChangedXmlAndBinaryPartAndPreservesUntouchedRecords()
    {
        var original = CreateRewriteArchive(EmbeddedWorkbook, "keep.bin", "chart.xml");
        using var source = new MemoryStream(original);
        using var raw = new RawOfficeZip(ReadEditorInput(source), Limits, Budget());
        var changes = new Dictionary<string, XDocument> { ["CHART.xml"] = new(new XElement("chart")) };
        byte[] replacement = [0, 3, 5, 255, 13];
        byte[] addition = [2, 4, 8];

        using var edited = raw.RewriteForEditor(changes, new HashSet<string>(), Limits, Budget(),
            addedPart: ("added.bin", addition), replacedPart: (EmbeddedWorkbook, replacement));
        var output = edited.ToArray();
        var before = ReadCentralDirectory(original);
        var after = ReadCentralDirectory(output);
        Assert.Equal(new[] { EmbeddedWorkbook, "keep.bin", "chart.xml", "added.bin" }, after.Select(entry => entry.Name));
        Assert.NotEqual(before[1].LocalOffset, after[1].LocalOffset);
        Assert.Equal(original[before[1].LocalOffset..before[2].LocalOffset], output[after[1].LocalOffset..after[2].LocalOffset]);
        var keptCentral = original.AsSpan(before[1].Offset, before[1].Length).ToArray();
        BinaryPrimitives.WriteInt32LittleEndian(keptCentral.AsSpan(42), after[1].LocalOffset);
        Assert.Equal(keptCentral, output.AsSpan(after[1].Offset, after[1].Length).ToArray());

        using var reopened = new RawOfficeZip(ReadEditorInput(edited), Limits, Budget());
        Assert.Equal("chart", reopened.ReadXml("chart.xml", Budget()).Root!.Name.LocalName);
        using var buffer = new MemoryStream();
        using (var binary = reopened.OpenPart(EmbeddedWorkbook))
            binary.CopyTo(buffer);
        Assert.Equal(replacement, buffer.ToArray());
        buffer.SetLength(0);
        using (var binary = reopened.OpenPart("added.bin"))
            binary.CopyTo(buffer);
        Assert.Equal(addition, buffer.ToArray());
    }

    [Fact]
    public void EditorRewriteAvoidsCopyingLargeReplacementZipAndProjectsItsExactLength()
    {
        var media = new byte[2 * 1024 * 1024];
        new Random(17).NextBytes(media);
        using var source = new MemoryStream(CreateRewriteArchive("document.xml"));
        using var raw = new RawOfficeZip(ReadEditorInput(source), Limits, Budget());
        var changes = new Dictionary<string, XDocument> { ["document.xml"] = new(new XElement("edited")) };
        var removed = new HashSet<string>();
        var added = (Path: "media.bin", Data: new ReadOnlyMemory<byte>(media));
        using var warm = raw.RewriteForEditor(changes, removed, Limits, Budget(), addedPart: added);
        var exactLimits = Limits with { MaxPackageBytes = warm.Length };

        var before = GC.GetAllocatedBytesForCurrentThread();
        using var output = raw.RewriteForEditor(changes, removed, exactLimits, Budget(), addedPart: added);
        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        // Allow for growth of the temporary stream and the final ZIP, with room for ZIP metadata.
        Assert.True(allocated < media.Length * 15L / 4,
            $"Expected the rewrite to avoid a second copy of the replacement ZIP. Allocated {allocated:N0} bytes.");
        Assert.Equal(exactLimits.MaxPackageBytes, output.Length);
        var input = ReadEditorInput(output, projectSavedPackage: true);
        Assert.True(input.VerifiedProjection);
        using var projection = new RawOfficeZip(input, exactLimits, Budget());
        Assert.Equal("edited", projection.ReadXml("document.xml", Budget()).Root!.Name.LocalName);
        using var part = projection.OpenPart(added.Path);
        var read = new byte[media.Length];
        part.ReadExactly(read);
        Assert.Equal(-1, part.ReadByte());
        Assert.True(media.AsSpan().SequenceEqual(read));
    }

    [Theory]
    [InlineData("ppt/embeddings/missing.xlsx", false)]
    [InlineData("PPT/embeddings/workbook.xlsx", false)]
    [InlineData("", false)]
    [InlineData("/ppt/embeddings/workbook.xlsx", true)]
    [InlineData("ppt/embeddings/./workbook.xlsx", true)]
    [InlineData("ppt/embeddings/other/../workbook.xlsx", true)]
    [InlineData("ppt/embeddings//workbook.xlsx", true)]
    [InlineData("ppt/embeddings/workbook.xlsx/", true)]
    [InlineData("ppt\\embeddings\\workbook.xlsx", true)]
    [InlineData("ppt/embeddings/workbook.xlsx?query", true)]
    [InlineData("ppt/embeddings/workbook.xlsx#fragment", true)]
    [InlineData("ppt/embeddings/%77orkbook.xlsx", true)]
    [InlineData("ppt/embeddings%2fworkbook.xlsx", true)]
    [InlineData("ppt/embeddings%5cworkbook.xlsx", true)]
    [InlineData("C:/ppt/embeddings/workbook.xlsx", true)]
    public void RewriteRejectsMissingAndNoncanonicalReplacementPaths(string path, bool storePath)
    {
        var source = CreateRewriteArchive(storePath ? path : EmbeddedWorkbook);
        using var raw = new RawOfficeZip(source, Limits.MaxExpandedBytes, Budget());

        Assert.Throws<InvalidDataException>(() => raw.Rewrite(new Dictionary<string, XDocument>(),
            new HashSet<string>(), Limits, Budget(), replacedPart: (path, new byte[] { 1 })));
    }

    [Theory]
    [InlineData("ppt/embeddings")]
    [InlineData(EmbeddedWorkbook + "/")]
    [InlineData(EmbeddedWorkbook + "/child.bin")]
    public void RewriteRejectsReplacementWithConflictingPackageDirectory(string otherPath)
    {
        using var raw = new RawOfficeZip(CreateRewriteArchive(EmbeddedWorkbook, otherPath), Limits.MaxExpandedBytes, Budget());

        Assert.Throws<InvalidDataException>(() => raw.Rewrite(new Dictionary<string, XDocument>(),
            new HashSet<string>(), Limits, Budget(), replacedPart: (EmbeddedWorkbook, new byte[] { 1 })));
    }

    [Theory]
    [InlineData(0x10)]
    [InlineData(0x41ed0000)]
    public void RewriteRejectsReplacingAnEntryMarkedAsADirectory(int attributes)
    {
        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
            zip.CreateEntry(EmbeddedWorkbook).ExternalAttributes = attributes;
        using var raw = new RawOfficeZip(buffer.ToArray(), Limits.MaxExpandedBytes, Budget());

        Assert.Throws<InvalidDataException>(() => raw.Rewrite(new Dictionary<string, XDocument>(),
            new HashSet<string>(), Limits, Budget(), replacedPart: (EmbeddedWorkbook, new byte[] { 1 })));
    }

    [Theory]
    [InlineData("xml", EmbeddedWorkbook)]
    [InlineData("xml", "PPT/embeddings/workbook.xlsx")]
    [InlineData("xml", "ppt/embeddings/./workbook.xlsx")]
    [InlineData("remove", "PPT/embeddings/workbook.xlsx")]
    [InlineData("add", EmbeddedWorkbook)]
    [InlineData("add", "ppt/embeddings/%77orkbook.xlsx")]
    [InlineData("add", EmbeddedWorkbook + "/child.bin")]
    public void RewriteRejectsOtherEditsToTheReplacementPath(string operation, string otherPath)
    {
        using var raw = new RawOfficeZip(CreateRewriteArchive(EmbeddedWorkbook), Limits.MaxExpandedBytes, Budget());
        var changed = new Dictionary<string, XDocument>();
        var removed = new HashSet<string>();
        (string Path, ReadOnlyMemory<byte> Data)? added = null;
        switch (operation)
        {
            case "xml":
                changed.Add(otherPath, new XDocument(new XElement("change")));
                break;
            case "remove":
                removed.Add(otherPath);
                break;
            case "add":
                added = (otherPath, new byte[] { 1 });
                break;
        }

        var error = Assert.Throws<InvalidDataException>(() => raw.Rewrite(changed, removed, Limits, Budget(),
            addedPart: added, replacedPart: (EmbeddedWorkbook, new byte[] { 2 })));
        Assert.Contains("conflicts with another package edit", error.Message);
    }

    [Fact]
    public void RewriteReplacementChecksPartPackageExpandedEntryAndSessionLimits()
    {
        using var raw = new RawOfficeZip(CreateCompressedArchive(2), Limits.MaxExpandedBytes, Budget());
        var changes = new Dictionary<string, XDocument>();
        var removed = new HashSet<string>();
        var part = (Path: "part0.bin", Data: new ReadOnlyMemory<byte>(new byte[1500]));
        var exactLimits = Limits with { MaxExpandedBytes = 2524, MaxPartBytes = 1500, MaxEntries = 2 };
        var output = raw.Rewrite(changes, removed, exactLimits, Budget(), replacedPart: part);
        exactLimits = exactLimits with { MaxPackageBytes = output.Length };
        Assert.Equal(output, raw.Rewrite(changes, removed, exactLimits, Budget(), replacedPart: part));
        using var reopened = new RawOfficeZip(output, exactLimits.MaxExpandedBytes, Budget(), exactLimits.MaxPartBytes, exactLimits.MaxEntries);
        Assert.Equal(2524, reopened.ExpandedBytes);
        Assert.Equal(1500, reopened.PartLength(part.Path));

        InvalidDataException RewriteWithLimits(OfficePackageLimits limits) => Assert.Throws<InvalidDataException>(
            () => raw.Rewrite(changes, removed, limits, Budget(), replacedPart: part));

        Assert.Contains("expanded size", RewriteWithLimits(exactLimits with { MaxExpandedBytes = 2523 }).Message);
        Assert.Contains("part", RewriteWithLimits(exactLimits with { MaxPartBytes = 1499 }).Message);
        Assert.Contains("entry limit", RewriteWithLimits(exactLimits with { MaxEntries = 1 }).Message);
        Assert.Contains("package size limit", RewriteWithLimits(exactLimits with { MaxPackageBytes = output.Length - 1 }).Message);
        var sessionError = Assert.Throws<InvalidDataException>(() => raw.Rewrite(changes, removed, exactLimits,
            new PackageMemoryBudget(0), replacedPart: part));
        Assert.Contains("session memory budget", sessionError.Message);
    }

    [Fact]
    public void BinaryAdditionRetainsItsExistingPathAndSizeChecks()
    {
        using var raw = new RawOfficeZip(CreateRewriteArchive(EmbeddedWorkbook), Limits.MaxExpandedBytes, Budget());
        var changes = new Dictionary<string, XDocument>();
        var removed = new HashSet<string>();
        byte[] bytes = [1, 2];

        var output = raw.Rewrite(changes, removed, Limits, Budget(), ("added.bin", bytes));
        using var reopened = new RawOfficeZip(output, Limits.MaxExpandedBytes, Budget());
        Assert.Equal(2, reopened.PartLength("added.bin"));
        Assert.Throws<InvalidDataException>(() => raw.Rewrite(changes, removed, Limits, Budget(),
            (EmbeddedWorkbook.ToUpperInvariant(), bytes)));
        Assert.Throws<InvalidDataException>(() => raw.Rewrite(changes, removed, Limits with { MaxPartBytes = 1 }, Budget(),
            ("added.bin", bytes)));
        Assert.Throws<InvalidOperationException>(() => raw.RewriteForEditor(changes, removed, Limits, Budget(),
            replacedPart: (EmbeddedWorkbook, bytes)));
    }

    [Fact]
    public void MultipleBinaryAdditionsRespectThePackageEntryLimit()
    {
        using var raw = new RawOfficeZip(CreateCompressedArchive(1), Limits.MaxExpandedBytes, Budget());
        var changes = new Dictionary<string, XDocument>();
        var removed = new HashSet<string>();
        (string Path, ReadOnlyMemory<byte> Data)[] added = [("one.bin", new byte[2]), ("two.bin", new byte[3])];
        var limits = Limits with { MaxEntries = 3 };

        var output = raw.Rewrite(changes, removed, limits, Budget(), additionalParts: added);
        using var reopened = new RawOfficeZip(output, limits.MaxExpandedBytes, Budget(), maxEntries: limits.MaxEntries);
        Assert.Equal(2, reopened.PartLength("one.bin"));
        Assert.Equal(3, reopened.PartLength("two.bin"));
        Assert.Throws<InvalidDataException>(() =>
            raw.Rewrite(changes, removed, limits with { MaxEntries = 2 }, Budget(), additionalParts: added));
        Assert.Throws<InvalidDataException>(() =>
            raw.Rewrite(changes, removed, Limits, Budget(), ("TWO.bin", new byte[1]), additionalParts: added));
    }

    [Fact]
    public void RewriteChecksEncodedXmlAndBinaryBytesAgainstExactExpandedLimits()
    {
        using var raw = new RawOfficeZip(CreateRewriteArchive("edit.xml", "keep.xml"), Limits.MaxExpandedBytes, Budget());
        var xml = new XDocument(new XElement("edit", new string('é', 9000)));
        var changes = new Dictionary<string, XDocument> { ["edit.xml"] = xml };
        var removed = new HashSet<string>();
        (string Path, ReadOnlyMemory<byte> Data)[] added = [("data.bin", new byte[3]), ("empty.bin", ReadOnlyMemory<byte>.Empty)];
        using var encoded = new MemoryStream();
        xml.Save(encoded, SaveOptions.DisableFormatting);
        var expanded = encoded.Length + raw.PartLength("keep.xml") + 3;
        var limits = Limits with { MaxPartBytes = encoded.Length, MaxExpandedBytes = expanded };

        var output = raw.Rewrite(changes, removed, limits, Budget(), additionalParts: added);
        using var reopened = new RawOfficeZip(output, limits.MaxExpandedBytes, Budget(), limits.MaxPartBytes);
        Assert.Equal(expanded, reopened.ExpandedBytes);
        Assert.Equal(0, reopened.PartLength("empty.bin"));
        using var stream = reopened.OpenPart("edit.xml");
        var actual = new byte[encoded.Length];
        stream.ReadExactly(actual);
        Assert.Equal(encoded.ToArray(), actual);
        Assert.Throws<InvalidDataException>(() => raw.Rewrite(changes, removed,
            limits with { MaxPartBytes = encoded.Length - 1 }, Budget(), additionalParts: added));
        Assert.Throws<InvalidDataException>(() => raw.Rewrite(changes, removed,
            limits with { MaxExpandedBytes = expanded - 1 }, Budget(), additionalParts: added));
    }

    [Theory]
    [InlineData(".png")]
    [InlineData(".JpG")]
    [InlineData(".JPEG")]
    public void RewriteStoresImageAdditionsAndReplacementsWithoutCompression(string extension)
    {
        var replacement = "media/replacement" + extension;
        var addition = "media/addition" + extension;
        using var raw = new RawOfficeZip(CreateRewriteArchive(replacement), Limits.MaxExpandedBytes, Budget());
        var data = new byte[1024];

        var output = raw.Rewrite(new Dictionary<string, XDocument>(), new HashSet<string>(), Limits, Budget(),
            addedPart: (addition, data), replacedPart: (replacement, data), additionalParts: [("data.bin", data)]);
        using var zip = new ZipArchive(new MemoryStream(output));
        Assert.Equal(new[] { "data.bin", addition, replacement }, zip.Entries.Select(entry => entry.FullName).Order(StringComparer.Ordinal));
        foreach (var record in ReadCentralDirectory(output))
        {
            var method = record.Name == "data.bin" ? 8 : 0;
            Assert.Equal(method, ReadUInt16(output, record.Offset + 10));
            Assert.Equal(method, ReadUInt16(output, record.LocalOffset + 8));
            using var stream = zip.GetEntry(record.Name)!.Open();
            var actual = new byte[data.Length];
            stream.ReadExactly(actual);
            Assert.Equal(data, actual);
            Assert.Equal(-1, stream.ReadByte());
        }
    }

    [Fact]
    public void RewriteChecksExactPackageLimitBeforeAllocatingTheOutput()
    {
        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        using (var stream = zip.CreateEntry("keep.bin", CompressionLevel.NoCompression).Open())
            stream.Write(new byte[2 * 1024 * 1024]);
        var budget = new PackageMemoryBudget(Limits.MaxSessionBytes);
        using var raw = new RawOfficeZip(buffer.ToArray(), Limits.MaxExpandedBytes, budget);
        var changes = new Dictionary<string, XDocument> { ["add.xml"] = new(new XElement("added")) };
        var removed = new HashSet<string>();
        var packageLength = raw.Rewrite(changes, removed, Limits, budget).Length;

        var exactLimit = Limits with { MaxPackageBytes = packageLength };
        var before = GC.GetAllocatedBytesForCurrentThread();
        var edited = raw.Rewrite(changes, removed, exactLimit, budget);
        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.Equal(packageLength, edited.Length);
        Assert.InRange(allocated, packageLength, packageLength + 1024 * 1024L);

        var tooSmall = Limits with { MaxPackageBytes = packageLength - 1 };
        before = GC.GetAllocatedBytesForCurrentThread();
        var error = Assert.Throws<InvalidDataException>(() => raw.Rewrite(changes, removed, tooSmall, budget));
        allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.Contains("package size limit", error.Message);
        Assert.InRange(allocated, 0, 1024 * 1024L);
    }

    [Fact]
    public void RewriteRetainsPrefixAndCommentWhenRemovingTheLastEntryAndAddingToTheEmptyPackage()
    {
        using var buffer = new MemoryStream();
        buffer.Write(Prefix);
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            zip.Comment = ArchiveComment;
            zip.CreateEntry("remove.xml");
        }

        var budget = new PackageMemoryBudget(Limits.MaxSessionBytes);
        using var raw = new RawOfficeZip(buffer.ToArray(), Limits.MaxExpandedBytes, budget);
        var empty = raw.Rewrite(new Dictionary<string, XDocument>(), new HashSet<string> { "remove.xml" }, Limits, budget);
        Assert.Equal(Prefix.Length + 22 + ArchiveComment.Length, empty.Length);
        Assert.Equal(Prefix.ToArray(), empty[..Prefix.Length]);
        Assert.Empty(ReadCentralDirectory(empty));

        using var emptyZip = new RawOfficeZip(empty, Limits.MaxExpandedBytes, budget);
        var changes = new Dictionary<string, XDocument> { ["add.xml"] = new(new XElement("added")) };
        var edited = emptyZip.Rewrite(changes, new HashSet<string>(), Limits, budget);
        Assert.Equal(Prefix.ToArray(), edited[..Prefix.Length]);
        Assert.Equal(Prefix.Length, Assert.Single(ReadCentralDirectory(edited)).LocalOffset);
        using var reopened = new ZipArchive(new MemoryStream(edited));
        Assert.Equal(ArchiveComment, reopened.Comment);
        Assert.Equal("added", ReadRoot(reopened, "add.xml"));
    }

    private static byte[] ReverseCentralDirectoryAndAddPrefix(byte[] package)
    {
        var end = package.Length - 22 - ArchiveComment.Length;
        var directory = ReadInt32(package, end + 16);
        var result = new byte[Prefix.Length + package.Length];
        Prefix.CopyTo(result);
        package.AsSpan(0, directory).CopyTo(result.AsSpan(Prefix.Length));
        var position = Prefix.Length + directory;
        foreach (var entry in ReadCentralDirectory(package).AsEnumerable().Reverse())
        {
            package.AsSpan(entry.Offset, entry.Length).CopyTo(result.AsSpan(position));
            BinaryPrimitives.WriteInt32LittleEndian(result.AsSpan(position + 42), Prefix.Length + entry.LocalOffset);
            position += entry.Length;
        }
        package.AsSpan(end).CopyTo(result.AsSpan(position));
        BinaryPrimitives.WriteInt32LittleEndian(result.AsSpan(position + 16), Prefix.Length + directory);
        return result;
    }

    private static RawOfficeZip.EditorInput ReadEditorInput(Stream stream, bool projectSavedPackage = false) =>
        RawOfficeZip.EditorInput.Read(stream, Limits.MaxPackageBytes, "Size limit", projectSavedPackage);

    private static PackageMemoryBudget Budget() => new(Limits.MaxSessionBytes);

    private static byte[] CreateRewriteArchive(params string[] names)
    {
        using var output = new NonSeekableMemoryStream();
        using (var archive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            archive.Comment = ArchiveComment;
            foreach (var name in names)
            {
                var part = archive.CreateEntry(name);
                if (!name.EndsWith('/'))
                {
                    using var stream = part.Open();
                    stream.Write("<original />"u8);
                }
            }
        }
        return output.ToArray();
    }

    private static byte[] CreateCompressedArchive(int count)
    {
        using var output = new MemoryStream();
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            var bytes = new byte[1024];
            for (var index = 0; index < count; index++)
            {
                using var entry = zip.CreateEntry($"part{index}.bin").Open();
                entry.Write(bytes);
            }
        }
        return output.ToArray();
    }

    private static void UnderstateFirstEntrySize(Span<byte> archive)
    {
        var directory = BinaryPrimitives.ReadInt32LittleEndian(archive[^6..]);
        BinaryPrimitives.WriteUInt32LittleEndian(archive[(directory + 24)..], 1);
    }

    private static List<CentralRecord> ReadCentralDirectory(byte[] package)
    {
        var end = package.Length - 22 - ArchiveComment.Length;
        var entries = new List<CentralRecord>();
        for (var offset = ReadInt32(package, end + 16); offset < end;)
        {
            var nameLength = ReadUInt16(package, offset + 28);
            var length = 46 + nameLength + ReadUInt16(package, offset + 30) + ReadUInt16(package, offset + 32);
            var name = Encoding.UTF8.GetString(package, offset + 46, nameLength);
            entries.Add(new(name, ReadInt32(package, offset + 42), offset, length));
            offset += length;
        }
        return entries;
    }

    private static string ReadRoot(ZipArchive zip, string name)
    {
        using var stream = zip.GetEntry(name)!.Open();
        return XDocument.Load(stream).Root!.Name.LocalName;
    }

    private static int ReadInt32(byte[] bytes, int offset) => BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(offset));
    private static int ReadUInt16(byte[] bytes, int offset) => BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(offset));

    private sealed record CentralRecord(string Name, int LocalOffset, int Offset, int Length);

    private sealed class NonSeekableMemoryStream : MemoryStream
    {
        public override bool CanSeek => false;
    }

    private sealed class RetainingReadStream(byte[] bytes) : MemoryStream(bytes, writable: false)
    {
        internal List<byte[]> Buffers { get; } = [];

        public override int Read(byte[] buffer, int offset, int count)
        {
            Buffers.Add(buffer);
            return base.Read(buffer, offset, count);
        }
    }

    private sealed class ClearingWriteStream : MemoryStream
    {
        public override void Write(byte[] buffer, int offset, int count) => buffer.AsSpan(offset, count).Clear();

        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
        {
            Assert.True(MemoryMarshal.TryGetArray(buffer, out var segment));
            segment.AsSpan().Clear();
            return ValueTask.CompletedTask;
        }
    }
}
