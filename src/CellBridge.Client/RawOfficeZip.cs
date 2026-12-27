using System.Buffers.Binary;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Xml;

namespace CellBridge.Client;

/// <summary>Rebuilds the ZIP directory and copies untouched local records verbatim.</summary>
internal sealed class RawOfficeZip : IDisposable
{
    private const uint EndSignature = 0x06054b50;
    private const uint DirectorySignature = 0x02014b50;
    private const uint LocalSignature = 0x04034b50;
    private static readonly Uri PackageRoot = new("https://package.invalid/");
    private readonly byte[] _bytes;
    private readonly int _packageLength;
    private readonly ZipArchive _archive;
    private readonly int _end;
    private readonly int _directory;
    private readonly Entry[] _entries;
    private readonly Entry[] _localEntries;
    private readonly Dictionary<string, ZipArchiveEntry> _parts;
    private bool _ownsValidatedEditorInput;

    // The owner supplies private, immutable bytes for a single revision. A fresh archive still
    // checks the directory and all caller limits, but only the first open needs to inflate every part.
    internal sealed class Snapshot(byte[] bytes)
    {
        private bool _validated;
        internal byte[] Bytes => bytes;

        internal RawOfficeZip Open(OfficePackageLimits limits, PackageMemoryBudget budget)
        {
            var zip = new RawOfficeZip(bytes, bytes.Length, limits.MaxExpandedBytes, budget, limits.MaxPartBytes,
                limits.MaxEntries, validateExpanded: !Volatile.Read(ref _validated));
            Volatile.Write(ref _validated, true);
            return zip;
        }
    }

    internal sealed class EditorInput
    {
        private EditorInput(byte[] bytes, int length, int bufferCapacity, bool verifiedProjection)
        {
            Bytes = bytes;
            Length = length;
            BufferCapacity = bufferCapacity;
            VerifiedProjection = verifiedProjection;
        }

        // The budget charges the entire allocation. Only the logical package
        // is available to ZIP readers, hashes and the commit.
        internal byte[] Bytes { get; }
        internal int Length { get; }
        internal ReadOnlySpan<byte> Content => Bytes.AsSpan(0, Length);
        internal int BufferCapacity { get; }
        internal bool VerifiedProjection { get; }

        internal static EditorInput Read(Stream input, long maxBytes, string sizeError, bool projectSavedPackage = false)
        {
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

    private sealed record Entry(string Name, int CentralOffset, int CentralLength, int LocalOffset, int CompressedSize)
    {
        internal int LocalLength { get; set; }
    }

    internal RawOfficeZip(byte[] bytes, long maxExpandedBytes, PackageMemoryBudget budget,
        long maxPartBytes = long.MaxValue, int maxEntries = ushort.MaxValue - 1)
        : this(bytes, bytes.Length, maxExpandedBytes, budget, maxPartBytes, maxEntries, validateExpanded: true)
    {
    }

    internal RawOfficeZip(EditorInput input, OfficePackageLimits limits, PackageMemoryBudget budget)
        : this(input.Bytes, input.Length, limits.MaxExpandedBytes, budget, limits.MaxPartBytes, limits.MaxEntries,
            validateExpanded: !input.VerifiedProjection)
    {
        _ownsValidatedEditorInput = !input.VerifiedProjection;
    }

    private RawOfficeZip(byte[] buffer, int packageLength, long maxExpandedBytes, PackageMemoryBudget budget,
        long maxPartBytes, int maxEntries, bool validateExpanded, IReadOnlyList<long>? writtenPartLengths = null)
    {
        _bytes = buffer;
        _packageLength = packageLength;
        var bytes = buffer.AsSpan(0, packageLength);
        _end = FindEnd(bytes);
        if (_end < 0)
            throw new InvalidDataException("The package ZIP directory is missing.");
        var directory = U32(bytes, _end + 16);
        var size = U32(bytes, _end + 12);
        var count = U16(bytes, _end + 10);
        if (U32(bytes, _end + 4) != 0 || count != U16(bytes, _end + 8) ||
            count == ushort.MaxValue || (long)directory + size != _end)
            throw new InvalidDataException("A single-disk ZIP32 package is required.");
        if (count > maxEntries)
            throw new InvalidDataException("The package exceeds the ZIP entry limit.");
        _directory = (int)directory;
        budget.Charge(count * 640L + size * 2L + 65_536);

        _archive = new ZipArchive(new MemoryStream(buffer, 0, packageLength, writable: false));
        try
        {
            if (_archive.Entries.Count != count || (writtenPartLengths is not null && writtenPartLengths.Count != count))
                throw new InvalidDataException("The ZIP directory entry count is invalid.");
            _entries = new Entry[count];
            _parts = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
            var centralOffset = _directory;
            long expanded = 0;
            Span<byte> expandedBuffer = validateExpanded ? stackalloc byte[8192] : [];
            for (var i = 0; i < count; i++)
            {
                if (centralOffset > _end - 46 || U32(bytes, centralOffset) != DirectorySignature ||
                    U16(bytes, centralOffset + 34) != 0 || (U16(bytes, centralOffset + 8) & 1) != 0)
                    throw new InvalidDataException("The ZIP directory contains an unsupported entry.");
                var nameSize = U16(bytes, centralOffset + 28);
                var centralLength = 46 + nameSize + U16(bytes, centralOffset + 30) + U16(bytes, centralOffset + 32);
                var localOffset = U32(bytes, centralOffset + 42);
                var compressedSize = U32(bytes, centralOffset + 20);
                if (centralLength > _end - centralOffset || localOffset > int.MaxValue || compressedSize > int.MaxValue)
                    throw new InvalidDataException("The ZIP entry extends past the directory or uses ZIP64.");
                var part = _archive.Entries[i];
                if (!_parts.TryAdd(part.FullName, part))
                    throw new InvalidDataException("The package contains duplicate part names.");
                _entries[i] = new Entry(part.FullName, centralOffset, centralLength, (int)localOffset, (int)compressedSize);
                centralOffset += centralLength;
                if (part.Length > maxPartBytes || part.Length > maxExpandedBytes - expanded)
                    throw new InvalidDataException("The package exceeds the expanded size limit.");
                if (writtenPartLengths is not null && writtenPartLengths[i] != part.Length)
                    throw new InvalidDataException("The ZIP entry expanded size does not match its header.");
                if (validateExpanded)
                    ValidateExpandedSize(part, expandedBuffer, maxExpandedBytes - expanded);
                expanded += part.Length;
            }
            if (centralOffset != _end)
                throw new InvalidDataException("The ZIP directory length is invalid.");
            _localEntries = _entries.OrderBy(entry => entry.LocalOffset).ToArray();
            ValidateLocalRecords();
            ExpandedBytes = expanded;
        }
        catch
        {
            _archive.Dispose();
            throw;
        }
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
    internal string? FindPartPath(string part) => _parts.GetValueOrDefault(part)?.FullName;
    internal Stream OpenPart(string part) => GetPart(part).Open();
    internal Stream OpenPackageStream() => new MemoryStream(_bytes, 0, _packageLength, writable: false);

    internal string? ReadRootAttribute(string part, XName name)
    {
        var entry = GetPart(part);
        using var stream = entry.Open();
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
        using var stream = entry.Open();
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

    private ZipArchiveEntry GetPart(string part) => _parts.TryGetValue(part, out var entry)
        ? entry : throw new InvalidDataException($"The package is missing '{part}'.");

    internal MemoryStream RewriteForEditor(IReadOnlyDictionary<string, XDocument> changes, IReadOnlySet<string> removed,
        OfficePackageLimits limits, PackageMemoryBudget budget, (string Path, ReadOnlyMemory<byte> Data)? addedPart = null,
        (string Path, ReadOnlyMemory<byte> Data)? replacedPart = null,
        IReadOnlyList<(string Path, ReadOnlyMemory<byte> Data)>? additionalParts = null)
    {
        RequireValidatedEditorInput();
        return new EditorOutputStream(Rewrite(changes, removed, limits, budget, addedPart, replacedPart, additionalParts), verified: true);
    }

    internal MemoryStream UnchangedForEditor()
    {
        RequireValidatedEditorInput();
        _ownsValidatedEditorInput = false;
        return new EditorOutputStream(_bytes, verified: true, _packageLength);
    }

    private void RequireValidatedEditorInput()
    {
        if (!_ownsValidatedEditorInput)
            throw new InvalidOperationException("Editor output requires a fully validated editor input snapshot.");
    }

    internal byte[] Rewrite(IReadOnlyDictionary<string, XDocument> changes, IReadOnlySet<string> removed,
        OfficePackageLimits limits, PackageMemoryBudget budget, (string Path, ReadOnlyMemory<byte> Data)? addedPart = null,
        (string Path, ReadOnlyMemory<byte> Data)? replacedPart = null,
        IReadOnlyList<(string Path, ReadOnlyMemory<byte> Data)>? additionalParts = null)
    {
        var binaryAdditions = additionalParts ?? [];
        if (addedPart is { } binaryAddition)
            binaryAdditions = [binaryAddition, .. binaryAdditions];

        if (changes.Count == 0 && removed.Count == 0 && binaryAdditions.Count == 0 && replacedPart is null)
        {
            if (_packageLength > limits.MaxPackageBytes)
                throw new InvalidDataException("The edited file exceeds the package size limit.");
            return _bytes.AsSpan(0, _packageLength).ToArray();
        }

        long replacedLength = 0;
        if (replacedPart is { } binaryReplacement)
        {
            var path = binaryReplacement.Path;
            replacedLength = ValidateReplacementPath(path, changes.Keys, removed, binaryAdditions.Select(part => part.Path));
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
        }
        // The private archive writes its directory in entry creation order. Check its structure and
        // compare each expanded size to the bytes supplied to the writer.
        using var changedZip = new RawOfficeZip(replacements.GetBuffer(), (int)replacements.Length,
            limits.MaxExpandedBytes, budget, limits.MaxPartBytes, limits.MaxEntries, validateExpanded: false,
            writtenPartLengths: writtenPartLengths);
        var changedNames = changedZip._entries.ToDictionary(entry => entry.Name, StringComparer.OrdinalIgnoreCase);
        var added = changedZip._entries.Where(entry => !_parts.ContainsKey(entry.Name)).ToArray();
        long expanded = ExpandedBytes - replacedLength + changedZip.ExpandedBytes;
        foreach (var name in changes.Keys)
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

        var output = new byte[(int)packageLength];
        _bytes.AsSpan(0, prefixLength).CopyTo(output);
        var position = prefixLength;
        var offsets = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (var entry in _localEntries)
        {
            if (removed.Contains(entry.Name))
                continue;
            offsets.Add(entry.Name, position);
            if (changedNames.TryGetValue(entry.Name, out var replacement))
                changedZip.WriteLocal(output, ref position, replacement);
            else
                WriteLocal(output, ref position, entry);
        }
        foreach (var entry in added)
        {
            offsets.Add(entry.Name, position);
            changedZip.WriteLocal(output, ref position, entry);
        }
        var directoryOffset = position;
        foreach (var entry in _entries)
        {
            if (removed.Contains(entry.Name))
                continue;
            if (changedNames.TryGetValue(entry.Name, out var replacement))
                changedZip.WriteCentral(output, ref position, replacement, offsets[entry.Name]);
            else
                WriteCentral(output, ref position, entry, offsets[entry.Name]);
        }
        foreach (var entry in added)
            changedZip.WriteCentral(output, ref position, entry, offsets[entry.Name]);

        if (position != output.Length - endLength)
            throw new InvalidDataException("The edited package ZIP length does not match the calculated size.");
        var end = output.AsSpan(position);
        _bytes.AsSpan(_end, endLength).CopyTo(end);
        var count = checked((ushort)entryCount);
        BinaryPrimitives.WriteUInt16LittleEndian(end[8..], count);
        BinaryPrimitives.WriteUInt16LittleEndian(end[10..], count);
        BinaryPrimitives.WriteUInt32LittleEndian(end[12..], (uint)(position - directoryOffset));
        BinaryPrimitives.WriteUInt32LittleEndian(end[16..], (uint)directoryOffset);
        return output;
    }

    private long ValidateReplacementPath(string path, IEnumerable<string> changed, IReadOnlySet<string> removed,
        IEnumerable<string> added)
    {
        if (string.IsNullOrEmpty(path) || !_parts.TryGetValue(path, out var part) || part.FullName != path ||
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
        return part.Length;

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

    private static bool IsDirectory(ZipArchiveEntry entry)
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

    private void WriteLocal(Span<byte> output, ref int position, Entry entry)
    {
        _bytes.AsSpan(entry.LocalOffset, entry.LocalLength).CopyTo(output[position..]);
        position += entry.LocalLength;
    }

    private void WriteCentral(Span<byte> output, ref int position, Entry entry, int localOffset)
    {
        var central = output.Slice(position, entry.CentralLength);
        _bytes.AsSpan(entry.CentralOffset, entry.CentralLength).CopyTo(central);
        BinaryPrimitives.WriteInt32LittleEndian(central[42..], localOffset);
        position += entry.CentralLength;
    }

    private void ValidateLocalRecords()
    {
        for (var i = 0; i < _localEntries.Length; i++)
        {
            var entry = _localEntries[i];
            var next = i + 1 == _localEntries.Length ? _directory : _localEntries[i + 1].LocalOffset;
            var start = entry.LocalOffset;
            if (start > next - 30 || U32(_bytes, start) != LocalSignature)
                throw new InvalidDataException("The ZIP local record is invalid.");
            var nameSize = U16(_bytes, start + 26);
            if ((long)start + 30 + nameSize + U16(_bytes, start + 28) + entry.CompressedSize > next ||
                nameSize != U16(_bytes, entry.CentralOffset + 28) ||
                !_bytes.AsSpan(start + 30, nameSize).SequenceEqual(_bytes.AsSpan(entry.CentralOffset + 46, nameSize)))
                throw new InvalidDataException("ZIP local records overlap or disagree with the directory.");
            // The copied span includes any data descriptor and padding after the compressed bytes.
            entry.LocalLength = next - start;
        }
    }

    // Read local record boundaries without opening or decompressing the package.
    // Unsupported ZIP layouts can still use the default file chunking.
    internal static int[] LargeRecordBoundaries(ReadOnlySpan<byte> bytes, int minimumSize)
    {
        int end = FindEnd(bytes);
        if (end < 0 || U32(bytes, end + 4) != 0)
            return [];
        uint directory = U32(bytes, end + 16);
        uint directorySize = U32(bytes, end + 12);
        int count = U16(bytes, end + 10);
        if (count == ushort.MaxValue || count != U16(bytes, end + 8) ||
            (long)directory + directorySize != end || count > directorySize / 46)
            return [];

        var offsets = new int[count + 1];
        int central = (int)directory;
        for (int i = 0; i < count; i++)
        {
            if (central > end - 46 || U32(bytes, central) != DirectorySignature)
                return [];
            uint local = U32(bytes, central + 42);
            if ((long)local + 30 > directory || U32(bytes, (int)local) != LocalSignature)
                return [];
            offsets[i] = (int)local;
            int length = 46 + U16(bytes, central + 28) + U16(bytes, central + 30) + U16(bytes, central + 32);
            if (length > end - central)
                return [];
            central += length;
        }
        if (central != end)
            return [];
        offsets[count] = (int)directory;
        Array.Sort(offsets);
        var boundaries = new List<int>();
        for (int i = 0; i < count; i++)
        {
            int start = offsets[i];
            int next = offsets[i + 1];
            if (next - start < 30)
                return [];
            if (next - start < minimumSize)
                continue;
            if (start != 0 && (boundaries.Count == 0 || boundaries[^1] != start))
                boundaries.Add(start);
            boundaries.Add(next);
        }
        return boundaries.ToArray();
    }

    private static int FindEnd(ReadOnlySpan<byte> bytes)
    {
        for (int i = bytes.Length - 22, min = Math.Max(0, bytes.Length - 22 - ushort.MaxValue); i >= min; i--)
            if (U32(bytes, i) == EndSignature && U16(bytes, i + 20) == bytes.Length - i - 22)
                return i;
        return -1;
    }

    private static uint U32(ReadOnlySpan<byte> bytes, int offset) => BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(offset, 4));
    private static ushort U16(ReadOnlySpan<byte> bytes, int offset) => BinaryPrimitives.ReadUInt16LittleEndian(bytes.Slice(offset, 2));
    public void Dispose() => _archive.Dispose();
}
