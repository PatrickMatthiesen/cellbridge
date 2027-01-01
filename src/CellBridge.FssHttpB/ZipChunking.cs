using System.Buffers.Binary;
using System.Text;

namespace CellBridge.FssHttpB;

/// <summary>
/// Splits Office ZIP packages into FSSHTTPD chunks while aligning large local
/// ZIP records and the Central Directory onto clean chunk boundaries so edits
/// to small XML parts reuse untouched media chunks verbatim.
/// </summary>
internal static class ZipChunking
{
    internal const int DefaultMinAlignedRecordSize = 64 * 1024;

    internal static IReadOnlyList<(int Offset, int Length)> PlanChunks(
        ReadOnlySpan<byte> bytes,
        int maxChunkSize = FsshttpdChunker.DefaultChunkSize,
        int minAlignedRecordSize = DefaultMinAlignedRecordSize)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxChunkSize);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(minAlignedRecordSize);
        return PlanChunks(bytes.Length, FindBoundaries(bytes, minAlignedRecordSize), maxChunkSize);
    }

    internal static IReadOnlyList<(int Offset, int Length)> PlanChunks(int totalLength, IReadOnlyList<int> boundaries,
        int maxChunkSize = FsshttpdChunker.DefaultChunkSize)
    {
        var chunks = new List<(int Offset, int Length)>();
        int offset = 0;
        foreach (int count in ChunkLengths(totalLength, boundaries, maxChunkSize))
        {
            chunks.Add((offset, count));
            offset += count;
        }
        return chunks;
    }

    // A stream can span more than one array. Only an individual read needs an int size.
    internal static IEnumerable<int> ChunkLengths(long totalLength, IReadOnlyList<int> boundaries,
        int maxChunkSize = FsshttpdChunker.DefaultChunkSize)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxChunkSize);
        ArgumentOutOfRangeException.ThrowIfNegative(totalLength);
        if (totalLength == 0)
        {
            yield return 0;
            yield break;
        }
        long start = 0;
        for (int i = 0; i <= boundaries.Count; i++)
        {
            long end = i < boundaries.Count ? boundaries[i] : totalLength;
            if (end <= start || end > totalLength) throw new InvalidDataException("Invalid ZIP chunk boundary.");
            while (start < end)
            {
                int length = (int)Math.Min(maxChunkSize, end - start);
                yield return length;
                start += length;
            }
        }
    }

    internal static IReadOnlyList<int> FindBoundaries(ReadOnlySpan<byte> bytes, int minAlignedRecordSize = DefaultMinAlignedRecordSize)
    {
        const uint endSignature = 0x06054b50;
        const uint directorySignature = 0x02014b50;
        const uint localSignature = 0x04034b50;

        int end = -1;
        for (int i = bytes.Length - 22, min = Math.Max(0, bytes.Length - 22 - ushort.MaxValue); i >= min; i--)
        {
            if (BinaryPrimitives.ReadUInt32LittleEndian(bytes[i..]) == endSignature &&
                BinaryPrimitives.ReadUInt16LittleEndian(bytes[(i + 20)..]) == bytes.Length - i - 22)
            {
                end = i;
                break;
            }
        }
        if (end < 0 || BinaryPrimitives.ReadUInt32LittleEndian(bytes[(end + 4)..]) != 0)
            return [];

        uint directory = BinaryPrimitives.ReadUInt32LittleEndian(bytes[(end + 16)..]);
        uint directorySize = BinaryPrimitives.ReadUInt32LittleEndian(bytes[(end + 12)..]);
        int count = BinaryPrimitives.ReadUInt16LittleEndian(bytes[(end + 10)..]);
        if (count == ushort.MaxValue || count != BinaryPrimitives.ReadUInt16LittleEndian(bytes[(end + 8)..]) ||
            (long)directory + directorySize != end || count > directorySize / 46)
            return [];

        var offsets = new int[count + 1];
        int central = (int)directory;
        for (int i = 0; i < count; i++)
        {
            if (central > end - 46 || BinaryPrimitives.ReadUInt32LittleEndian(bytes[central..]) != directorySignature)
                return [];
            uint local = BinaryPrimitives.ReadUInt32LittleEndian(bytes[(central + 42)..]);
            if ((long)local + 30 > directory || BinaryPrimitives.ReadUInt32LittleEndian(bytes[(int)local..]) != localSignature)
                return [];
            offsets[i] = (int)local;
            int length = 46 + BinaryPrimitives.ReadUInt16LittleEndian(bytes[(central + 28)..])
                + BinaryPrimitives.ReadUInt16LittleEndian(bytes[(central + 30)..])
                + BinaryPrimitives.ReadUInt16LittleEndian(bytes[(central + 32)..]);
            if (length > end - central)
                return [];
            central += length;
        }
        if (central != end)
            return [];

        offsets[count] = (int)directory;
        Array.Sort(offsets);
        var boundaries = new RecordBoundaries(minAlignedRecordSize);
        for (int i = 0; i < count; i++)
        {
            int start = offsets[i];
            int next = offsets[i + 1];
            if (next - start < 30)
                return [];
            int nameLength = BinaryPrimitives.ReadUInt16LittleEndian(bytes[(start + 26)..]);
            if (nameLength > next - start - 30) return [];
            boundaries.Add(start, next, bytes.Slice(start + 30, nameLength));
        }
        return boundaries.Finish((int)directory, bytes.Length);
    }

    // Whole-file validation already checks the names and visits the local
    // records in offset order. Share the alignment rules without rereading them.
    internal sealed class RecordBoundaries(int minAlignedRecordSize = DefaultMinAlignedRecordSize)
    {
        private readonly List<int> _offsets = [];

        internal void Add(int start, int next, ReadOnlySpan<byte> name)
        {
            // Isolate even small pictures. Otherwise a directory or XML read
            // could force a media fetch and a text edit would rewrite the image.
            if (next - start < minAlignedRecordSize && IsXmlPart(name)) return;
            if (start != 0 && (_offsets.Count == 0 || _offsets[^1] != start)) _offsets.Add(start);
            _offsets.Add(next);
        }

        internal IReadOnlyList<int> Finish(int directory, int totalLength)
        {
            if (directory > 0 && (totalLength >= minAlignedRecordSize || _offsets.Count > 0) &&
                (_offsets.Count == 0 || _offsets[^1] != directory))
                _offsets.Add(directory);
            return _offsets;
        }
    }

    internal static bool IsXmlPart(ReadOnlySpan<byte> name)
    {
        // OPC allows a picture at a nonstandard path, including .bin parts.
        // Coalesce only recognized small XML records into a shared leaf.
        int dot = name.LastIndexOf((byte)'.');
        if (dot < 0 || name.IndexOf("media/"u8) >= 0) return false;
        var extension = name[dot..];
        return Ascii.EqualsIgnoreCase(extension, ".xml"u8) || Ascii.EqualsIgnoreCase(extension, ".rels"u8) ||
            Ascii.EqualsIgnoreCase(extension, ".vml"u8);
    }
}
