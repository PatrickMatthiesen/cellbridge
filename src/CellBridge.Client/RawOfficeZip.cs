using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Storage.Abstractions;
using CellBridge.Xml;

namespace CellBridge.Client;

/// <summary>Rebuilds the ZIP directory and copies untouched local records verbatim, supporting lazy stream backing.</summary>
internal sealed class RawOfficeZip : IDisposable
{
    private const uint DirectorySignature = 0x02014b50;
    private const uint LocalSignature = 0x04034b50;
    private static readonly Uri PackageRoot = new("https://package.invalid/");
    private readonly byte[]? _bytes;
    private readonly ChunkMapStream? _chunkMapStream;
    private readonly CompositePackageStream? _compositeStream;
    private readonly Stream _stream;
    private readonly int _packageLength;
    private readonly ZipArchive? _archive;
    private readonly int _end;
    private readonly int _directory;
    private readonly byte[] _centralAndEnd;
    private readonly Entry[] _entries;
    private readonly Entry[] _localEntries;
    private readonly Dictionary<string, Entry> _parts;
    private readonly IReadOnlyDictionary<string, ValidatedZipEntry>? _validatedEntries;
    private bool _ownsValidatedEditorInput;

    // A revision is backed by private bytes or a host-selected immutable chunk map.
    // A fresh archive still checks the directory and all caller limits.
    internal sealed class Snapshot
    {
        private bool _validated;
        private readonly byte[]? _bytes;
        internal ChunkMapStream? Stream { get; }

        internal Snapshot(byte[] bytes) => _bytes = bytes;
        internal Snapshot(ChunkMapStream stream) => Stream = stream;

        internal byte[] Bytes => _bytes ?? throw new InvalidOperationException("The selected revision is stream-backed.");
        internal long Length => _bytes?.LongLength ?? Stream!.Length;
        internal long AllocatedBytes => _bytes?.LongLength ?? 0;

        internal bool ContentEquals(Snapshot other) =>
            ReferenceEquals(this, other) ||
            (_bytes is { } bytes && other._bytes is { } previous && bytes.AsSpan().SequenceEqual(previous)) ||
            (Stream is { } stream && other.Stream is { } previousStream &&
                stream.ChunkMap.PackageDigest == previousStream.ChunkMap.PackageDigest);

        internal RawOfficeZip Open(OfficePackageLimits limits, PackageMemoryBudget budget)
        {
            var indexed = Stream?.ZipIndex is not null;
            var zip = new RawOfficeZip(_bytes, Stream, null, checked((int)Length), limits.MaxExpandedBytes,
                budget, limits.MaxPartBytes, limits.MaxEntries, validateExpanded: !indexed && !Volatile.Read(ref _validated),
                skipLocalHeaderReads: indexed);
            Volatile.Write(ref _validated, true);
            return zip;
        }
    }

    internal sealed class EditorInput
    {
        private readonly byte[]? _bytes;

        private EditorInput(byte[] bytes, int length, int bufferCapacity, bool verifiedProjection)
        {
            _bytes = bytes;
            Length = length;
            BufferCapacity = bufferCapacity;
            VerifiedProjection = verifiedProjection;
        }

        private EditorInput(ChunkMapStream chunkMapStream, int length)
        {
            ChunkMapStream = chunkMapStream;
            Length = length;
            VerifiedProjection = chunkMapStream.ZipIndex is not null;
        }

        private EditorInput(CompositePackageStream compositeStream, int length)
        {
            CompositeStream = compositeStream;
            Length = length;
            VerifiedProjection = true;
        }

        internal byte[] Bytes => _bytes ?? throw new InvalidOperationException("Stream-backed editor input has no contiguous byte buffer.");
        internal bool HasBytes => _bytes is not null;
        internal ChunkMapStream? ChunkMapStream { get; }
        internal CompositePackageStream? CompositeStream { get; }
        internal int Length { get; }
        internal long AllocatedBytes => _bytes?.LongLength ?? 0;
        internal ReadOnlySpan<byte> Content => Bytes.AsSpan(0, Length);
        internal int BufferCapacity { get; }
        internal bool VerifiedProjection { get; }
        internal string? KnownPackageDigest => ChunkMapStream?.ChunkMap.PackageDigest ??
            (CompositeStream is { } edit ? DocumentSessionGraph.ComputeEditDigest(edit) : null);

        internal static EditorInput Read(Stream input, long maxBytes, string sizeError, bool projectSavedPackage = false)
        {
            if (input is ChunkMapStream chunkMap && chunkMap.CanSeek && chunkMap.Position == 0)
            {
                if (chunkMap.Length > maxBytes || chunkMap.Length > Array.MaxLength)
                    throw new InvalidDataException(sizeError);
                chunkMap.Position = chunkMap.Length;
                return new EditorInput(chunkMap, (int)chunkMap.Length);
            }

            if (input is CompositePackageStream composite && composite.CanSeek && composite.Position == 0)
            {
                if (composite.Length > maxBytes || composite.Length > Array.MaxLength)
                    throw new InvalidDataException(sizeError);
                composite.Position = composite.Length;
                return new EditorInput(composite, (int)composite.Length);
            }

            if (projectSavedPackage && input is EditorOutputStream output &&
                output.CanSeek && output.Position == 0)
            {
                if (output.Length > maxBytes)
                    throw new InvalidDataException(sizeError);
                if (output.TakeProjectionBytes() is { } bytes)
                {
                    output.Position = output.Length;
                    return new EditorInput(bytes, (int)output.Length, 0, output.Verified);
                }
            }

            // An editor can return this snapshot as a no-op, or copy its local ZIP records into a rewrite.
            var (snapshot, capacity) = BrowserPackageInput.Read(input, maxBytes, sizeError);
            return new EditorInput(snapshot, snapshot.Length, capacity, verifiedProjection: false);
        }
    }

    // Ownership permits one projection of the exact bytes that will be
    // committed. Historical and Open XML packages still need ZIP validation.
    internal static MemoryStream CreateEditorCandidate(byte[] bytes, int? length = null) =>
        new EditorOutputStream(bytes, verified: false, length);

    private sealed class EditorOutputStream : MemoryStream
    {
        private readonly ReadOnlyMemory<byte> _bytes;
        private byte[]? _projectionBytes;

        internal bool Verified { get; }

        internal EditorOutputStream(byte[] bytes, bool verified, int? length = null)
            : base(bytes, 0, length ?? bytes.Length, writable: false)
        {
            Verified = verified;
            _bytes = bytes.AsMemory(0, length ?? bytes.Length);
            _projectionBytes = bytes;
        }

        internal byte[]? TakeProjectionBytes() => Interlocked.Exchange(ref _projectionBytes, null);

        internal ReadOnlyMemory<byte> GetCommitBytes()
        {
            // Commit gets the backing memory. A subsequent projection must validate its own snapshot.
            TakeProjectionBytes();
            return _bytes;
        }

        // MemoryStream.WriteTo passes its backing array to the destination.
        public override void WriteTo(Stream stream)
        {
            ArgumentNullException.ThrowIfNull(stream);
            var length = (int)Length;
            stream.Write(ToArray(), 0, length);
        }
    }

    internal static ReadOnlyMemory<byte>? GetEditorCommitBytes(MemoryStream package) =>
        package is EditorOutputStream output ? output.GetCommitBytes() : default(ReadOnlyMemory<byte>?);

    private sealed record Entry(string Name, int CentralOffset, int CentralLength, int LocalOffset, int CompressedSize,
        long Length, uint ExternalAttributes, ZipArchiveEntry? ArchiveEntry)
    {
        internal int LocalLength { get; set; }
    }

    internal RawOfficeZip(byte[] bytes, long maxExpandedBytes, PackageMemoryBudget budget,
        long maxPartBytes = long.MaxValue, int maxEntries = ushort.MaxValue - 1)
        : this(bytes, bytes.Length, maxExpandedBytes, budget, maxPartBytes, maxEntries, validateExpanded: true)
    {
    }

    // Test only the observed 2.0 to 4.5 change in the low byte of "version made by".
    // Locate the field through the directory. A signature can also occur inside a part.
    internal static byte[]? TryNormalizeWordWriterVersion(byte[] proposal, int offset)
    {
        if (proposal[offset] != 20 || offset < 4 || U32(proposal, offset - 4) != DirectorySignature)
            return null;
        var limits = new OfficePackageLimits();
        try
        {
            using var zip = new RawOfficeZip(proposal, proposal.Length, limits.MaxExpandedBytes,
                new PackageMemoryBudget(limits.MaxSessionBytes), limits.MaxPartBytes, limits.MaxEntries,
                validateExpanded: false);
            if (!zip._parts.TryGetValue("word/document.xml", out var entry) ||
                offset != entry.CentralOffset + 4 || U16(proposal, entry.CentralOffset + 6) != 20)
                return null;

            var candidate = proposal.ToArray();
            candidate[entry.CentralOffset + 4] = 45;
            return candidate;
        }
        catch (InvalidDataException)
        {
            // Raw document sessions can submit files outside the supported ZIP format.
            return null;
        }
    }

    internal RawOfficeZip(EditorInput input, OfficePackageLimits limits, PackageMemoryBudget budget)
        : this(
            input.HasBytes ? input.Bytes : null,
            input.ChunkMapStream,
            input.CompositeStream,
            input.Length,
            limits.MaxExpandedBytes,
            budget,
            limits.MaxPartBytes,
            limits.MaxEntries,
            validateExpanded: !input.VerifiedProjection,
            skipLocalHeaderReads: input.VerifiedProjection)
    {
        _ownsValidatedEditorInput = !input.VerifiedProjection || input.ChunkMapStream is not null;
    }

    private RawOfficeZip(byte[] buffer, int packageLength, long maxExpandedBytes, PackageMemoryBudget budget,
        long maxPartBytes, int maxEntries, bool validateExpanded, IReadOnlyList<long>? writtenPartLengths = null)
        : this(buffer, null, null, packageLength, maxExpandedBytes, budget, maxPartBytes, maxEntries,
            validateExpanded, skipLocalHeaderReads: false, writtenPartLengths)
    {
    }

    private RawOfficeZip(byte[]? buffer, ChunkMapStream? chunkMapStream, CompositePackageStream? compositeStream,
        int packageLength, long maxExpandedBytes, PackageMemoryBudget budget,
        long maxPartBytes, int maxEntries, bool validateExpanded, bool skipLocalHeaderReads,
        IReadOnlyList<long>? writtenPartLengths = null)
    {
        _bytes = buffer;
        _chunkMapStream = chunkMapStream;
        _compositeStream = compositeStream;
        _packageLength = packageLength;

        if (chunkMapStream?.ZipIndex is { } zipIndex)
        {
            var dict = new Dictionary<string, ValidatedZipEntry>(zipIndex.Entries.Length, StringComparer.OrdinalIgnoreCase);
            foreach (var entry in zipIndex.Entries)
                dict.TryAdd(entry.FullName, entry);
            _validatedEntries = dict;
        }
        else if (compositeStream?.ProjectedEntries is { } projected)
        {
            _validatedEntries = projected;
        }

        if (buffer is not null)
        {
            _stream = new MemoryStream(buffer, 0, packageLength, writable: false);
        }
        else if (chunkMapStream is not null)
        {
            _stream = chunkMapStream.CreateIndependentView();
        }
        else if (compositeStream is not null)
        {
            _stream = compositeStream.CreateIndependentView();
        }
        else
        {
            throw new ArgumentException("RawOfficeZip requires a byte buffer or seekable package stream.");
        }

        try
        {
            int tailStart = 0;
            byte[] tailBuf;
            if (buffer is not null)
            {
                _end = OfficePackageValidation.FindEnd(buffer.AsSpan(0, packageLength));
                tailBuf = [];
            }
            else
            {
                int maxTail = Math.Min(packageLength, 22 + ushort.MaxValue);
                int lastLeaf = chunkMapStream?.ChunkMap.Slices.LastOrDefault().Length
                    ?? compositeStream?.TailProbeLength ?? maxTail;
                int tailLength = Math.Min(22, maxTail);
                while (true)
                {
                    tailStart = packageLength - tailLength;
                    tailBuf = new byte[tailLength];
                    ReadExactFromStream(_stream, tailStart, tailBuf);
                    int relEnd = OfficePackageValidation.FindEnd(tailBuf);
                    _end = relEnd < 0 ? -1 : tailStart + relEnd;
                    if (_end >= 0 || tailLength == maxTail) break;
                    tailLength = lastLeaf > tailLength ? Math.Min(lastLeaf, maxTail) : maxTail;
                }
            }
            if (_end < 0)
                throw new InvalidDataException("The package ZIP directory is missing.");

            ReadOnlySpan<byte> eocdSpan = buffer is not null
                ? buffer.AsSpan(_end, packageLength - _end)
                : tailBuf.AsSpan(_end - tailStart);
            var directory = U32(eocdSpan, 16);
            var size = U32(eocdSpan, 12);
            var count = U16(eocdSpan, 10);
            if (U32(eocdSpan, 4) != 0 || count != U16(eocdSpan, 8) ||
                count == ushort.MaxValue || (long)directory + size != _end)
                throw new InvalidDataException("A single-disk ZIP32 package is required.");
            if (count > maxEntries)
                throw new InvalidDataException("The package exceeds the ZIP entry limit.");
            _directory = (int)directory;
            budget.Charge(count * 640L + size * 2L + 65_536);

            int centralAndEndLength = packageLength - _directory;
            _centralAndEnd = new byte[centralAndEndLength];
            if (buffer is not null)
                buffer.AsSpan(_directory, centralAndEndLength).CopyTo(_centralAndEnd);
            else
                ReadExactFromStream(_stream, _directory, _centralAndEnd);

            // ZipArchive scans backwards past the directory, even with no ZIP comment.
            // On a validated stream that probe alone can fetch the last image. Use our
            // parsed directory and open only requested records for these packages.
            if (buffer is not null || !skipLocalHeaderReads)
            {
                _stream.Position = 0;
                _archive = new ZipArchive(_stream, ZipArchiveMode.Read, leaveOpen: true);
            }
            if ((_archive is not null && _archive.Entries.Count != count) ||
                (writtenPartLengths is not null && writtenPartLengths.Count != count))
                throw new InvalidDataException("The ZIP directory entry count is invalid.");
            _entries = new Entry[count];
            _parts = new Dictionary<string, Entry>(count, StringComparer.OrdinalIgnoreCase);
            var centralOffset = _directory;
            long expanded = 0;
            Span<byte> expandedBuffer = validateExpanded ? stackalloc byte[8192] : [];
            for (var i = 0; i < count; i++)
            {
                int rel = centralOffset - _directory;
                if (centralOffset > _end - 46 || U32(_centralAndEnd, rel) != DirectorySignature ||
                    U16(_centralAndEnd, rel + 34) != 0 || (U16(_centralAndEnd, rel + 8) & 1) != 0)
                    throw new InvalidDataException("The ZIP directory contains an unsupported entry.");
                var nameSize = U16(_centralAndEnd, rel + 28);
                var centralLength = 46 + nameSize + U16(_centralAndEnd, rel + 30) + U16(_centralAndEnd, rel + 32);
                var localOffset = U32(_centralAndEnd, rel + 42);
                var compressedSize = U32(_centralAndEnd, rel + 20);
                if (centralLength > _end - centralOffset || localOffset > int.MaxValue || compressedSize > int.MaxValue)
                    throw new InvalidDataException("The ZIP entry extends past the directory or uses ZIP64.");
                var archiveEntry = _archive?.Entries[i];
                var name = archiveEntry?.FullName ?? Encoding.UTF8.GetString(_centralAndEnd, rel + 46, nameSize);
                var part = new Entry(name, centralOffset, centralLength, (int)localOffset, (int)compressedSize,
                    archiveEntry?.Length ?? U32(_centralAndEnd, rel + 24), U32(_centralAndEnd, rel + 38), archiveEntry);
                if (!_parts.TryAdd(name, part))
                    throw new InvalidDataException("The package contains duplicate part names.");
                _entries[i] = part;
                centralOffset += centralLength;
                if (part.Length > maxPartBytes || part.Length > maxExpandedBytes - expanded)
                    throw new InvalidDataException("The package exceeds the expanded size limit.");
                if (writtenPartLengths is not null && writtenPartLengths[i] != part.Length)
                    throw new InvalidDataException("The ZIP entry expanded size does not match its header.");
                if (validateExpanded)
                    ValidateExpandedSize(archiveEntry!, expandedBuffer, maxExpandedBytes - expanded);
                expanded += part.Length;
            }
            if (centralOffset != _end)
                throw new InvalidDataException("The ZIP directory length is invalid.");
            _localEntries = _entries.OrderBy(entry => entry.LocalOffset).ToArray();
            ValidateLocalRecords(skipLocalHeaderReads);
            ExpandedBytes = expanded;
        }
        catch
        {
            _archive?.Dispose();
            _stream.Dispose();
            throw;
        }
    }

    private static void ReadExactFromStream(Stream stream, long offset, Span<byte> destination)
    {
        stream.Position = offset;
        stream.ReadExactly(destination);
    }

    private static void ValidateExpandedSize(ZipArchiveEntry part, Span<byte> buffer, long remainingBytes)
    {
        using var stream = part.Open();
        long partLength = 0;
        int read;
        while ((read = stream.Read(buffer)) != 0)
        {
            partLength += read;
            if (partLength > remainingBytes || partLength > part.Length)
                throw new InvalidDataException("The package exceeds its declared or allowed expanded size.");
        }
        if (partLength != part.Length)
            throw new InvalidDataException("The ZIP entry expanded size does not match its header.");
    }

    internal int PackageBytes => _packageLength;
    internal long ExpandedBytes { get; }
    internal IEnumerable<string> PartPaths => _parts.Keys;
    internal bool Contains(string part) => _parts.ContainsKey(part);
    internal bool ContainsPathPrefix(string prefix) =>
        _parts.Keys.Any(path => path.StartsWith(prefix, StringComparison.OrdinalIgnoreCase));
    internal long PartLength(string part) => GetPart(part).Length;
    internal string? FindPartPath(string part) => _parts.GetValueOrDefault(part)?.Name;
    internal BrowserImage ImageReference(string contentType, ValidatedZipEntry entry) =>
        BrowserImage.CreateLazy(contentType, entry, _chunkMapStream?.ChunkMap ?? _compositeStream!.ParentChunkMap);

    internal ValidatedZipEntry? TryGetValidatedEntry(string part) => _validatedEntries?.GetValueOrDefault(part);
    internal Stream OpenPart(string part) => OpenPart(GetPart(part));

    private Stream OpenPart(Entry entry)
    {
        if (entry.ArchiveEntry is { } original)
            return original.Open();

        int headerLength;
        if (TryGetValidatedEntry(entry.Name) is { } retained)
        {
            // An edit may have moved this record, but its header is unchanged.
            headerLength = retained.LocalHeaderLength;
        }
        else
        {
            // A generated replacement is absent from the source validation index.
            Span<byte> header = stackalloc byte[30];
            ReadExactFromStream(_stream, entry.LocalOffset, header);
            if (U32(header, 0) != LocalSignature)
                throw new InvalidDataException("The ZIP local record is invalid.");
            headerLength = 30 + U16(header, 26) + U16(header, 28);
        }

        if (headerLength > entry.LocalLength - entry.CompressedSize)
            throw new InvalidDataException("The ZIP entry overlaps another record.");
        var payload = new OfficePackageValidation.BoundedSubStream(_stream,
            entry.LocalOffset + headerLength, entry.CompressedSize);
        return U16(_centralAndEnd, entry.CentralOffset - _directory + 10) switch
        {
            0 => payload,
            8 => new DeflateStream(payload, CompressionMode.Decompress),
            _ => throw new InvalidDataException("The ZIP entry uses unsupported compression."),
        };
    }

    internal Stream OpenPackageStream()
    {
        if (_bytes is not null)
            return new MemoryStream(_bytes, 0, _packageLength, writable: false);
        if (_chunkMapStream is not null)
            return _chunkMapStream.CreateIndependentView();
        if (_compositeStream is not null)
            return _compositeStream.CreateIndependentView();
        throw new InvalidOperationException("No backing stream available.");
    }

    internal string? ReadRootAttribute(string part, XName name)
    {
        var entry = GetPart(part);
        using var stream = OpenPart(entry);
        using var reader = XmlReader.Create(stream, new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            MaxCharactersInDocument = entry.Length,
        });
        if (reader.MoveToContent() != XmlNodeType.Element)
            throw new InvalidDataException($"'{part}' has no XML root element.");
        return reader.GetAttribute(name.LocalName, name.NamespaceName);
    }

    internal XDocument ReadXml(string part, PackageMemoryBudget budget, int maxDepth = 128,
        Action<XmlReader>? validateNode = null)
    {
        var entry = GetPart(part);
        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            MaxCharactersInDocument = entry.Length,
        };
        budget.Charge(entry.Length * 4);
        using var stream = OpenPart(entry);
        using var reader = XmlReader.Create(stream, settings);
        Action<XmlReader> checkNode = node =>
        {
            if (node.Depth > maxDepth)
                throw new InvalidDataException("The package XML exceeds the nesting limit.");
            budget.Charge(96L + node.AttributeCount * 96L);
        };
        if (validateNode is not null)
            checkNode += validateNode;
        using var checkedReader = new CheckedXmlReader(reader, checkNode);
        // LINQ to XML keeps the original markup, including compatibility and revision attributes.
        return XDocument.Load(checkedReader, LoadOptions.PreserveWhitespace);
    }

    private Entry GetPart(string part) => _parts.TryGetValue(part, out var entry)
        ? entry : throw new InvalidDataException($"The package is missing '{part}'.");

    internal MemoryStream RewriteForEditor(IReadOnlyDictionary<string, XDocument> changes, IReadOnlySet<string> removed,
        OfficePackageLimits limits, PackageMemoryBudget budget, (string Path, ReadOnlyMemory<byte> Data)? addedPart = null,
        (string Path, ReadOnlyMemory<byte> Data)? replacedPart = null,
        IReadOnlyList<(string Path, ReadOnlyMemory<byte> Data)>? additionalParts = null,
        IReadOnlyDictionary<string, ReadOnlyMemory<byte>>? sdkParts = null)
    {
        RequireValidatedEditorInput();
        var edit = PlanRewrite(changes, removed, limits, budget, addedPart, replacedPart, additionalParts, sdkParts);
        return _chunkMapStream is not null
            ? new CompositePackageStream(_chunkMapStream, edit.Segments, edit.Length, edit.ProjectedEntries)
            : new EditorOutputStream(Materialize(edit), verified: true);
    }

    internal MemoryStream UnchangedForEditor()
    {
        RequireValidatedEditorInput();
        _ownsValidatedEditorInput = false;
        return _chunkMapStream is not null
            ? new CompositePackageStream(_chunkMapStream, UnchangedSegments(), _packageLength, _validatedEntries)
            : new EditorOutputStream(_bytes!, verified: true, _packageLength);
    }

    private ZipSegment[] UnchangedSegments() =>
        _packageLength == 0 ? [] : [ZipSegment.FromParent(0, _packageLength)];

    private void RequireValidatedEditorInput()
    {
        if (!_ownsValidatedEditorInput)
            throw new InvalidOperationException("Editor output requires a fully validated editor input snapshot.");
    }

    private readonly record struct RewritePlan(ZipSegment[] Segments, int Length,
        IReadOnlyDictionary<string, ValidatedZipEntry>? ProjectedEntries);

    // One rewrite plan serves the byte-returning client API and the browser's
    // stream. Only the former needs to copy the retained local records.
    private RewritePlan PlanRewrite(IReadOnlyDictionary<string, XDocument> changes, IReadOnlySet<string> removed,
        OfficePackageLimits limits, PackageMemoryBudget budget, (string Path, ReadOnlyMemory<byte> Data)? addedPart,
        (string Path, ReadOnlyMemory<byte> Data)? replacedPart,
        IReadOnlyList<(string Path, ReadOnlyMemory<byte> Data)>? additionalParts,
        IReadOnlyDictionary<string, ReadOnlyMemory<byte>>? sdkParts = null)
    {
        var binaryAdditions = additionalParts ?? [];
        if (addedPart is { } binaryAddition)
            binaryAdditions = [binaryAddition, .. binaryAdditions];

        if (changes.Count == 0 && removed.Count == 0 && binaryAdditions.Count == 0 && replacedPart is null && sdkParts is not { Count: > 0 })
        {
            if (_packageLength > limits.MaxPackageBytes)
                throw new InvalidDataException("The edited file exceeds the package size limit.");
            return new(UnchangedSegments(), _packageLength, _validatedEntries);
        }

        var (changedZip, changedNames, added, entryCount, prefixLength, endLength, packageLength) =
            BuildChangedParts(changes, removed, limits, budget, binaryAdditions, replacedPart, sdkParts);
        using (changedZip)
        {
            var segments = new List<ZipSegment>();
            if (prefixLength > 0)
                AppendSourceSegment(segments, 0, prefixLength);

            var position = prefixLength;
            var offsets = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (var entry in _localEntries)
            {
                if (removed.Contains(entry.Name))
                    continue;
                offsets.Add(entry.Name, position);
                if (changedNames.TryGetValue(entry.Name, out var replacement))
                {
                    segments.Add(changedZip.LocalRecord(replacement));
                    position += replacement.LocalLength;
                }
                else
                {
                    AppendSourceSegment(segments, entry.LocalOffset, entry.LocalLength, CanPackXml(entry));
                    position += entry.LocalLength;
                }
            }
            foreach (var entry in added)
            {
                offsets.Add(entry.Name, position);
                segments.Add(changedZip.LocalRecord(entry));
                position += entry.LocalLength;
            }

            var directoryOffset = position;
            int tailCapacity = (int)packageLength - directoryOffset;
            var tailBytes = new byte[tailCapacity];
            int tailPos = 0;
            foreach (var entry in _entries)
            {
                if (removed.Contains(entry.Name))
                    continue;
                if (changedNames.TryGetValue(entry.Name, out var replacement))
                    changedZip.WriteCentral(tailBytes, ref tailPos, replacement, offsets[entry.Name]);
                else
                    WriteCentral(tailBytes, ref tailPos, entry, offsets[entry.Name]);
            }
            foreach (var entry in added)
                changedZip.WriteCentral(tailBytes, ref tailPos, entry, offsets[entry.Name]);

            if (directoryOffset + tailPos != packageLength - endLength)
                throw new InvalidDataException("The edited package ZIP length does not match the calculated size.");
            var end = tailBytes.AsSpan(tailPos);
            _centralAndEnd.AsSpan(_end - _directory, endLength).CopyTo(end);
            var count = checked((ushort)entryCount);
            BinaryPrimitives.WriteUInt16LittleEndian(end[8..], count);
            BinaryPrimitives.WriteUInt16LittleEndian(end[10..], count);
            BinaryPrimitives.WriteUInt32LittleEndian(end[12..], (uint)tailPos);
            BinaryPrimitives.WriteUInt32LittleEndian(end[16..], (uint)directoryOffset);
            segments.Add(ZipSegment.FromBytes(tailBytes));

            Dictionary<string, ValidatedZipEntry>? projectedEntries = null;
            if (_validatedEntries is not null)
            {
                projectedEntries = new Dictionary<string, ValidatedZipEntry>(_validatedEntries.Count, StringComparer.OrdinalIgnoreCase);
                foreach (var (name, validated) in _validatedEntries)
                {
                    if (!changedNames.ContainsKey(name) && !removed.Contains(name))
                        projectedEntries[name] = validated;
                }
            }
            return new(segments.ToArray(), checked((int)packageLength), projectedEntries);
        }
    }

    private ZipSegment LocalRecord(Entry entry) =>
        ZipSegment.FromBytes(_bytes!.AsMemory(entry.LocalOffset, entry.LocalLength)) with { CanPackXml = CanPackXml(entry) };

    private bool CanPackXml(Entry entry)
    {
        if (entry.LocalLength >= ZipChunking.DefaultMinAlignedRecordSize) return false;
        int offset = entry.CentralOffset - _directory;
        return ZipChunking.IsXmlPart(_centralAndEnd.AsSpan(offset + 46, U16(_centralAndEnd, offset + 28)));
    }

    private static void AppendSourceSegment(List<ZipSegment> segments, long sourceOffset, int length, bool canPackXml = false)
    {
        if (length <= 0) return;
        if (segments.Count > 0 && segments[^1] is { IsSource: true } last &&
            last.SourceOffset + last.Length == sourceOffset &&
            (long)last.Length + length <= int.MaxValue)
        {
            segments[^1] = last with { Length = last.Length + length, CanPackXml = last.CanPackXml && canPackXml };
            return;
        }
        segments.Add(ZipSegment.FromParent(sourceOffset, length) with { CanPackXml = canPackXml });
    }

    internal byte[] Rewrite(IReadOnlyDictionary<string, XDocument> changes, IReadOnlySet<string> removed,
        OfficePackageLimits limits, PackageMemoryBudget budget, (string Path, ReadOnlyMemory<byte> Data)? addedPart = null,
        (string Path, ReadOnlyMemory<byte> Data)? replacedPart = null,
        IReadOnlyList<(string Path, ReadOnlyMemory<byte> Data)>? additionalParts = null) =>
        Materialize(PlanRewrite(changes, removed, limits, budget, addedPart, replacedPart, additionalParts));

    internal OfficePackageUpdate RewriteForSession(IReadOnlyDictionary<string, XDocument> changes,
        IReadOnlySet<string> removed, OfficePackageLimits limits, PackageMemoryBudget budget)
    {
        var edit = PlanRewrite(changes, removed, limits, budget, null, null, null);
        return _chunkMapStream is { } parent
            ? new(new CompositePackageStream(parent, edit.Segments, edit.Length, edit.ProjectedEntries))
            : new(Materialize(edit));
    }

    private byte[] Materialize(RewritePlan edit)
    {
        var output = new byte[edit.Length];
        int position = 0;
        foreach (var segment in edit.Segments)
        {
            var target = output.AsSpan(position, segment.Length);
            if (!segment.IsSource)
                segment.Literal.Span.CopyTo(target);
            else if (_bytes is not null)
                _bytes.AsSpan(checked((int)segment.SourceOffset), segment.Length).CopyTo(target);
            else
                ReadExactFromStream(_stream, segment.SourceOffset, target);
            position += segment.Length;
        }
        if (position != edit.Length)
            throw new InvalidDataException("Edited package length disagrees with its ZIP records.");
        return output;
    }

    private (RawOfficeZip ChangedZip, Dictionary<string, Entry> ChangedNames, Entry[] Added, int EntryCount,
        int PrefixLength, int EndLength, long PackageLength) BuildChangedParts(
        IReadOnlyDictionary<string, XDocument> changes,
        IReadOnlySet<string> removed,
        OfficePackageLimits limits,
        PackageMemoryBudget budget,
        IReadOnlyList<(string Path, ReadOnlyMemory<byte> Data)> binaryAdditions,
        (string Path, ReadOnlyMemory<byte> Data)? replacedPart,
        IReadOnlyDictionary<string, ReadOnlyMemory<byte>>? sdkParts)
    {
        if (replacedPart is { } binaryReplacement)
        {
            var path = binaryReplacement.Path;
            ValidateReplacementPath(path, changes.Keys, removed, binaryAdditions.Select(part => part.Path));
            if (binaryReplacement.Data.Length > limits.MaxPartBytes || binaryReplacement.Data.Length > limits.MaxExpandedBytes)
                throw new InvalidDataException("The replacement part exceeds the package part or expanded size limit.");
        }

        using var replacements = new MemoryStream();
        var writtenPartLengths = new List<long>();
        using (var zip = new ZipArchive(replacements, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, xml) in changes)
            {
                var replacement = CreateReplacementEntry(zip, FindPartPath(name) ?? name);
                using var target = replacement.Open();
                var counted = new CountingWriteStream(target);
                xml.Save(counted, SaveOptions.DisableFormatting);
                writtenPartLengths.Add(counted.BytesWritten);
            }
            foreach (var part in binaryAdditions)
            {
                if (Contains(part.Path) || part.Data.Length > limits.MaxPartBytes)
                    throw new InvalidDataException("The added part already exists or exceeds the package part size limit.");
                writtenPartLengths.Add(WriteBinaryPart(zip, part.Path, part.Data.Span));
            }
            if (replacedPart is { } replacementPart)
                writtenPartLengths.Add(WriteBinaryPart(zip, replacementPart.Path, replacementPart.Data.Span));
            if (sdkParts is not null)
                foreach (var (name, data) in sdkParts)
                {
                    if (removed.Contains(name) || data.Length > limits.MaxPartBytes)
                        throw new InvalidDataException("Invalid edited package part.");
                    writtenPartLengths.Add(WriteBinaryPart(zip, FindPartPath(name) ?? name, data.Span));
                }
        }
        // The private stream no longer writes. Its buffer stays alive through any
        // literal slices retained by the composite output.
        var replacementBytes = replacements.GetBuffer();
        // The private archive writes its directory in entry creation order. Check its structure and
        // compare each expanded size to the bytes supplied to the writer.
        var changedZip = new RawOfficeZip(replacementBytes, checked((int)replacements.Length),
            limits.MaxExpandedBytes, budget, limits.MaxPartBytes, limits.MaxEntries, validateExpanded: false,
            writtenPartLengths: writtenPartLengths);
        try
        {
            var changedNames = changedZip._entries.ToDictionary(entry => entry.Name, StringComparer.OrdinalIgnoreCase);
            var added = changedZip._entries.Where(entry => !_parts.ContainsKey(entry.Name)).ToArray();
            long expanded = ExpandedBytes + changedZip.ExpandedBytes;
            foreach (var name in changedNames.Keys)
                if (Contains(name))
                    expanded -= PartLength(name);
            foreach (var name in removed)
                expanded -= PartLength(name);
            var entryCount = _entries.Length - removed.Count + added.Length;
            if (expanded > limits.MaxExpandedBytes || entryCount > limits.MaxEntries || entryCount >= ushort.MaxValue)
                throw new InvalidDataException("The edited package exceeds the expanded size or ZIP32 entry limit.");

            var prefixLength = _localEntries.Length == 0 ? _directory : _localEntries[0].LocalOffset;
            var endLength = _packageLength - _end;
            long packageLength = (long)prefixLength + endLength;
            foreach (var entry in _entries)
            {
                if (removed.Contains(entry.Name))
                    continue;
                var source = changedNames.GetValueOrDefault(entry.Name) ?? entry;
                packageLength += (long)source.LocalLength + source.CentralLength;
            }
            foreach (var entry in added)
                packageLength += (long)entry.LocalLength + entry.CentralLength;
            if (packageLength > limits.MaxPackageBytes || packageLength > Array.MaxLength)
                throw new InvalidDataException("The edited file exceeds the package size limit.");

            return (changedZip, changedNames, added, entryCount, prefixLength, endLength, packageLength);
        }
        catch
        {
            changedZip.Dispose();
            throw;
        }
    }

    private void ValidateReplacementPath(string path, IEnumerable<string> changed, IReadOnlySet<string> removed,
        IEnumerable<string> added)
    {
        if (string.IsNullOrEmpty(path) || !_parts.TryGetValue(path, out var part) || part.Name != path ||
            Uri.TryCreate(path, UriKind.Absolute, out _) || CanonicalPartPath(path) != path ||
            path.Split('/').Any(segment => segment.Length == 0 || segment.EndsWith('.')) ||
            path.Contains("%2f", StringComparison.OrdinalIgnoreCase) || path.Contains("%5c", StringComparison.OrdinalIgnoreCase) ||
            path.Contains("%00", StringComparison.Ordinal) || IsDirectory(part) || ContainsPathPrefix(path + "/"))
            throw new InvalidDataException("The replacement path must name an existing package file.");

        for (var separator = path.LastIndexOf('/'); separator >= 0; separator = path.LastIndexOf('/', separator - 1))
            if (Contains(path[..separator]))
                throw new InvalidDataException("The replacement path has a package file as a parent directory.");

        if (changed.Any(ConflictsWithReplacement) || removed.Any(ConflictsWithReplacement) || added.Any(ConflictsWithReplacement))
            throw new InvalidDataException("The replacement part conflicts with another package edit.");
        bool ConflictsWithReplacement(string other)
        {
            var candidate = CanonicalPartPath(other.TrimStart('/')) ?? other;
            return string.Equals(candidate, path, StringComparison.OrdinalIgnoreCase) ||
                candidate.StartsWith(path + "/", StringComparison.OrdinalIgnoreCase) ||
                path.StartsWith(candidate + "/", StringComparison.OrdinalIgnoreCase);
        }
    }

    private static string? CanonicalPartPath(string path) =>
        Uri.TryCreate(PackageRoot, "./" + path, out var uri) ? uri.AbsolutePath[1..] : null;

    private static bool IsDirectory(Entry entry)
    {
        const int DosDirectory = 0x10;
        const int UnixTypeMask = 0xf000;
        const int UnixDirectory = 0x4000;
        return (entry.ExternalAttributes & DosDirectory) != 0 ||
            ((entry.ExternalAttributes >> 16) & UnixTypeMask) == UnixDirectory;
    }

    private static ZipArchiveEntry CreateReplacementEntry(ZipArchive zip, string path)
    {
        var extension = Path.GetExtension(path.AsSpan());
        var compression = extension.Equals(".png", StringComparison.OrdinalIgnoreCase) ||
            extension.Equals(".jpg", StringComparison.OrdinalIgnoreCase) ||
            extension.Equals(".jpeg", StringComparison.OrdinalIgnoreCase)
            ? CompressionLevel.NoCompression : CompressionLevel.Optimal;
        var entry = zip.CreateEntry(path, compression);
        entry.LastWriteTime = new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);
        return entry;
    }

    private static int WriteBinaryPart(ZipArchive zip, string path, ReadOnlySpan<byte> data)
    {
        using var target = CreateReplacementEntry(zip, path).Open();
        target.Write(data);
        return data.Length;
    }

    private sealed class CountingWriteStream(Stream target) : Stream
    {
        internal long BytesWritten { get; private set; }
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override void Flush() => target.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count)
        {
            target.Write(buffer, offset, count);
            BytesWritten += count;
        }

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            target.Write(buffer);
            BytesWritten += buffer.Length;
        }
    }

    private void WriteCentral(Span<byte> output, ref int position, Entry entry, int localOffset)
    {
        var central = output.Slice(position, entry.CentralLength);
        _centralAndEnd.AsSpan(entry.CentralOffset - _directory, entry.CentralLength).CopyTo(central);
        BinaryPrimitives.WriteInt32LittleEndian(central[42..], localOffset);
        position += entry.CentralLength;
    }

    private void ValidateLocalRecords(bool skipLocalHeaderReads)
    {
        byte[]? headerBuf = _bytes is null && !skipLocalHeaderReads ? new byte[30] : null;
        byte[]? nameBuf = null;
        for (var i = 0; i < _localEntries.Length; i++)
        {
            var entry = _localEntries[i];
            var next = i + 1 == _localEntries.Length ? _directory : _localEntries[i + 1].LocalOffset;
            var start = entry.LocalOffset;
            int cdRel = entry.CentralOffset - _directory;
            var cdNameSize = U16(_centralAndEnd, cdRel + 28);
            if (start > next - 30)
                throw new InvalidDataException("The ZIP local record is invalid.");
            if (skipLocalHeaderReads)
            {
                if ((long)start + 30 + cdNameSize + entry.CompressedSize > next)
                    throw new InvalidDataException("ZIP local records overlap or disagree with the directory.");
                entry.LocalLength = next - start;
                continue;
            }

            if (_bytes is not null)
            {
                if (U32(_bytes, start) != LocalSignature)
                    throw new InvalidDataException("The ZIP local record is invalid.");
                var nameSize = U16(_bytes, start + 26);
                if ((long)start + 30 + nameSize + U16(_bytes, start + 28) + entry.CompressedSize > next ||
                    nameSize != cdNameSize ||
                    !_bytes.AsSpan(start + 30, nameSize).SequenceEqual(_centralAndEnd.AsSpan(cdRel + 46, nameSize)))
                    throw new InvalidDataException("ZIP local records overlap or disagree with the directory.");
            }
            else
            {
                ReadExactFromStream(_stream, start, headerBuf!);
                if (U32(headerBuf, 0) != LocalSignature)
                    throw new InvalidDataException("The ZIP local record is invalid.");
                var nameSize = U16(headerBuf, 26);
                var extraSize = U16(headerBuf, 28);
                if ((long)start + 30 + nameSize + extraSize + entry.CompressedSize > next || nameSize != cdNameSize)
                    throw new InvalidDataException("ZIP local records overlap or disagree with the directory.");
                if (nameBuf is null || nameBuf.Length < nameSize)
                    nameBuf = new byte[Math.Max((int)nameSize, 256)];
                ReadExactFromStream(_stream, start + 30, nameBuf.AsSpan(0, nameSize));
                if (!nameBuf.AsSpan(0, nameSize).SequenceEqual(_centralAndEnd.AsSpan(cdRel + 46, nameSize)))
                    throw new InvalidDataException("ZIP local records overlap or disagree with the directory.");
            }
            // The copied span includes any data descriptor and padding after the compressed bytes.
            entry.LocalLength = next - start;
        }
    }

    private static uint U32(ReadOnlySpan<byte> bytes, int offset) => BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(offset, 4));
    private static ushort U16(ReadOnlySpan<byte> bytes, int offset) => BinaryPrimitives.ReadUInt16LittleEndian(bytes.Slice(offset, 2));

    public void Dispose()
    {
        _archive?.Dispose();
        _stream.Dispose();
    }
}
