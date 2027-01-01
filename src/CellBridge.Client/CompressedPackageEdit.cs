using System.Buffers.Binary;
using System.Text;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Client;

internal sealed record CompressedPackagePart(
    ushort Method, IReadOnlyList<ReadOnlyMemory<byte>> Blocks, uint Crc32, long UncompressedBytes);

/// <summary>Builds a ZIP32 candidate from indexed local records and uploaded ZIP payloads.</summary>
internal static class CompressedPackageEdit
{
    private const int LocalHeaderSize = 30;
    private const int CentralHeaderSize = 46;
    private const int EndRecordSize = 22;
    private const ushort Utf8Flag = 0x0800;
    private const ushort ZipVersion = 20;
    private const ushort FirstDosDate = 0x21;
    private static readonly UTF8Encoding Utf8 = new(false, throwOnInvalidBytes: true);
    private static readonly Uri PackageRoot = new("https://package.invalid/");

    internal readonly record struct ReplacementBudget(long PackedBytes, long ExpandedBytes)
    {
        internal bool Fits(long packedBytes, long expandedBytes) =>
            packedBytes <= PackedBytes && expandedBytes <= ExpandedBytes;
    }

    // The writer keeps the original local records of retained entries and
    // rebuilds the central directory and the replacement entry's local header.
    internal static ReplacementBudget GetReplacementBudget(
        ValidatedZipIndex index, ValidatedZipEntry replaced, long maxDocumentBytes)
    {
        int nameLength = GetNameLength(replaced.FullName);
        long overhead = EndRecordSize + LocalHeaderSize + nameLength + CentralHeaderSize + nameLength;
        foreach (var entry in index.Entries)
            if (entry.FullName != replaced.FullName)
                overhead += (long)entry.LocalRecordLength + CentralHeaderSize + GetNameLength(entry.FullName);

        return new(GetPackageLimit(maxDocumentBytes) - overhead,
            maxDocumentBytes - (index.TotalExpandedBytes - replaced.UncompressedBytes));
    }

    // Publication validates the supplied CRC, expanded size and compressed content
    // against the candidate graph. The builder uses those values to frame the upload.
    internal static ValueTask<CompositePackageStream> CreateAsync(
        ChunkMapStream parent, IReadOnlyDictionary<string, CompressedPackagePart?> changes,
        long maxDocumentBytes, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxDocumentBytes);
        var index = parent.ZipIndex ?? throw new InvalidDataException("A validated parent ZIP index is required.");
        long packageLimit = GetPackageLimit(maxDocumentBytes);
        CheckPackageSize(EndRecordSize, packageLimit);
        var updates = new Dictionary<string, KeyValuePair<string, CompressedPackagePart?>>(StringComparer.OrdinalIgnoreCase);
        foreach (var update in changes)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!IsCanonicalPartName(update.Key) || !updates.TryAdd(update.Key, update))
                throw new InvalidDataException("The ZIP edit contains an invalid or duplicate part name.");
        }

        var segments = new List<ZipSegment>();
        var directory = new List<ZipSegment>();
        var projected = new Dictionary<string, ValidatedZipEntry>(StringComparer.OrdinalIgnoreCase);
        byte[] directoryBlock = [];
        int directoryUsed = 0;
        int directoryLength = 0;
        int localLength = 0;
        int entryCount = 0;
        long expanded = 0;
        foreach (var entry in index.Entries)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (updates.TryGetValue(entry.FullName, out var update))
            {
                if (!StringComparer.Ordinal.Equals(update.Key, entry.FullName))
                    throw new InvalidDataException("The ZIP edit uses a case alias for an existing part.");
                if (update.Value is null)
                    updates.Remove(entry.FullName);
                continue;
            }

            var name = entry.FullName;
            int nameLength = GetNameLength(name);
            var (offset, recordLength) = ReserveRecord(nameLength, entry.LocalRecordLength, entry.UncompressedBytes);
            var encodedName = WriteDirectoryRecord(name, nameLength, offset, entry.Flags,
                entry.CompressionMethod, entry.Crc32, entry.CompressedSize, entry.UncompressedBytes);
            bool packXml = CanPackXml(encodedName, recordLength);
            // A parent leaf can cover multiple adjacent records. Retain the
            // entire range so the graph writer can also retain that leaf.
            if (segments.Count > 0 && segments[^1] is { IsSource: true } previous &&
                previous.SourceOffset + previous.Length == entry.LocalHeaderOffset)
                segments[^1] = previous with
                {
                    Length = checked(previous.Length + recordLength),
                    CanPackXml = previous.CanPackXml && packXml,
                };
            else
                segments.Add(ZipSegment.FromParent(entry.LocalHeaderOffset, recordLength) with
                {
                    CanPackXml = packXml,
                });
            projected.Add(name, entry);
        }

        // Append replacements and additions after the retained runs, using
        // each submitted block as its own literal instead of joining payloads.
        foreach (var (name, part) in updates.Values)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (part is null)
                continue;
            int nameLength = GetNameLength(name);
            int headerLength = LocalHeaderSize + nameLength;
            long payloadLimit = packageLimit - EndRecordSize - localLength - directoryLength -
                headerLength - CentralHeaderSize - nameLength;
            CheckPackageSize(0, payloadLimit);
            long packedLength = 0;
            foreach (var block in part.Blocks)
            {
                cancellationToken.ThrowIfCancellationRequested();
                packedLength += block.Length;
                CheckPackageSize(packedLength, payloadLimit);
            }
            if (part.Method is not (0 or 8) ||
                (part.Method == 0 ? packedLength != part.UncompressedBytes : packedLength < 2))
                throw new InvalidDataException("The ZIP edit contains an unsupported method or invalid payload size.");

            var (offset, recordLength) = ReserveRecord(nameLength, headerLength + packedLength, part.UncompressedBytes);
            var encodedName = WriteDirectoryRecord(name, nameLength, offset, Utf8Flag,
                part.Method, part.Crc32, packedLength, part.UncompressedBytes);
            var header = new byte[headerLength];
            BinaryPrimitives.WriteUInt32LittleEndian(header, 0x04034b50);
            WriteEntryFields(header.AsSpan(4), Utf8Flag, part.Method, part.Crc32,
                packedLength, part.UncompressedBytes, nameLength);
            encodedName.CopyTo(header.AsSpan(LocalHeaderSize));
            bool packXml = CanPackXml(encodedName, recordLength);
            segments.Add(ZipSegment.FromBytes(header) with { CanPackXml = packXml });
            foreach (var block in part.Blocks)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!block.IsEmpty)
                    segments.Add(ZipSegment.FromBytes(block) with { CanPackXml = packXml });
            }
        }

        var end = ReserveDirectorySpace(EndRecordSize);
        BinaryPrimitives.WriteUInt32LittleEndian(end, 0x06054b50);
        BinaryPrimitives.WriteUInt16LittleEndian(end[8..], (ushort)entryCount);
        BinaryPrimitives.WriteUInt16LittleEndian(end[10..], (ushort)entryCount);
        BinaryPrimitives.WriteUInt32LittleEndian(end[12..], (uint)directoryLength);
        BinaryPrimitives.WriteUInt32LittleEndian(end[16..], (uint)localLength);
        directory.Add(ZipSegment.FromBytes(directoryBlock.AsMemory(0, directoryUsed)));
        segments.AddRange(directory);
        cancellationToken.ThrowIfCancellationRequested();
        return ValueTask.FromResult(new CompositePackageStream(parent, segments.ToArray(),
            localLength + directoryLength + EndRecordSize, projected));

        (int Offset, int Length) ReserveRecord(int nameLength, long recordLength, long uncompressedBytes)
        {
            if (++entryCount >= ushort.MaxValue || uncompressedBytes is < 0 or >= uint.MaxValue)
                throw new InvalidDataException("The ZIP edit exceeds ZIP32 entry limits.");
            expanded += uncompressedBytes;
            if (expanded > maxDocumentBytes)
                throw new InvalidDataException("The ZIP edit exceeds the expanded size limit.");
            int centralLength = CentralHeaderSize + nameLength;
            CheckPackageSize(recordLength, packageLimit - localLength - directoryLength - centralLength - EndRecordSize);
            int offset = localLength;
            int length = checked((int)recordLength);
            localLength += length;
            directoryLength += centralLength;
            return (offset, length);
        }

        ReadOnlySpan<byte> WriteDirectoryRecord(string name, int nameLength, int offset,
            ushort flags, ushort method, uint crc, long packed, long unpacked)
        {
            var record = ReserveDirectorySpace(CentralHeaderSize + nameLength);
            BinaryPrimitives.WriteUInt32LittleEndian(record, 0x02014b50);
            BinaryPrimitives.WriteUInt16LittleEndian(record[4..], ZipVersion);
            WriteEntryFields(record[6..], flags, method, crc, packed, unpacked, nameLength);
            BinaryPrimitives.WriteUInt32LittleEndian(record[42..], (uint)offset);
            Utf8.GetBytes(name, record[CentralHeaderSize..]);
            return record[CentralHeaderSize..];
        }

        Span<byte> ReserveDirectorySpace(int length)
        {
            if (length > directoryBlock.Length - directoryUsed)
            {
                if (directoryUsed != 0)
                    directory.Add(ZipSegment.FromBytes(directoryBlock.AsMemory(0, directoryUsed)));
                int estimate = Math.Min(32 * 1024, (index.Entries.Length + changes.Count) * 96 + EndRecordSize);
                directoryBlock = new byte[Math.Max(estimate, length)];
                directoryUsed = 0;
            }
            var record = directoryBlock.AsSpan(directoryUsed, length);
            directoryUsed += length;
            return record;
        }
    }

    private static void WriteEntryFields(Span<byte> header, ushort flags, ushort method, uint crc,
        long packed, long unpacked, int nameLength)
    {
        BinaryPrimitives.WriteUInt16LittleEndian(header, ZipVersion);
        BinaryPrimitives.WriteUInt16LittleEndian(header[2..], flags);
        BinaryPrimitives.WriteUInt16LittleEndian(header[4..], method);
        BinaryPrimitives.WriteUInt16LittleEndian(header[8..], FirstDosDate);
        BinaryPrimitives.WriteUInt32LittleEndian(header[10..], crc);
        BinaryPrimitives.WriteUInt32LittleEndian(header[14..], (uint)packed);
        BinaryPrimitives.WriteUInt32LittleEndian(header[18..], (uint)unpacked);
        BinaryPrimitives.WriteUInt16LittleEndian(header[22..], (ushort)nameLength);
    }

    private static bool IsCanonicalPartName(string path)
    {
        if (string.IsNullOrEmpty(path) || path.Length > ushort.MaxValue || path.AsSpan().IndexOfAny('\\', '?', '#') >= 0 ||
            path.Contains("%2f", StringComparison.OrdinalIgnoreCase) ||
            path.Contains("%5c", StringComparison.OrdinalIgnoreCase) || path.Contains("%00", StringComparison.Ordinal) ||
            !Uri.TryCreate(PackageRoot, "./" + path, out var uri) || !uri.AbsolutePath.AsSpan(1).SequenceEqual(path))
            return false;
        foreach (var range in path.AsSpan().Split('/'))
        {
            var segment = path.AsSpan(range);
            if (segment.IsEmpty || segment[^1] == '.')
                return false;
        }
        return true;
    }

    private static int GetNameLength(string name)
    {
        int length = Utf8.GetByteCount(name);
        if (length is 0 or > ushort.MaxValue)
            throw new InvalidDataException("The ZIP part name exceeds the filename limit.");
        return length;
    }

    private static bool CanPackXml(ReadOnlySpan<byte> name, int recordLength) =>
        recordLength < ZipChunking.DefaultMinAlignedRecordSize && ZipChunking.IsXmlPart(name);

    private static long GetPackageLimit(long maxDocumentBytes) => Math.Min(maxDocumentBytes, Array.MaxLength);

    private static void CheckPackageSize(long size, long limit)
    {
        if (size < 0 || size > limit)
            throw new InvalidDataException("The ZIP edit exceeds the package size limit.");
    }
}
