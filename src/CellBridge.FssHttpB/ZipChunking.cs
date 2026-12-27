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
        if (bytes.IsEmpty)
            return [(0, 0)];

        var boundaries = FindBoundaries(bytes, minAlignedRecordSize);
        var chunks = new List<(int Offset, int Length)>();
        int start = 0;
        for (int i = 0; i <= boundaries.Length; i++)
        {
            int end = i < boundaries.Length ? boundaries[i] : bytes.Length;
            while (start < end)
            {
                int length = Math.Min(maxChunkSize, end - start);
                chunks.Add((start, length));
                start += length;
            }
        }
        return chunks;
    }

    private static int[] FindBoundaries(ReadOnlySpan<byte> bytes, int minAlignedRecordSize)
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
        var boundaries = new List<int>();
        for (int i = 0; i < count; i++)
        {
            int start = offsets[i];
            int next = offsets[i + 1];
            if (next - start < 30)
                return [];
            // Isolate even small pictures. Otherwise a directory or XML read
            // could force a media fetch and a text edit would rewrite the image.
            int nameLength = BinaryPrimitives.ReadUInt16LittleEndian(bytes[(start + 26)..]);
            if (nameLength > next - start - 30) return [];
            var name = bytes.Slice(start + 30, nameLength);
            if (next - start < minAlignedRecordSize && IsXmlPart(name))
                continue;
            if (start != 0 && (boundaries.Count == 0 || boundaries[^1] != start))
                boundaries.Add(start);
            boundaries.Add(next);
        }
        if (directory > 0 && (bytes.Length >= minAlignedRecordSize || boundaries.Count > 0) &&
            (boundaries.Count == 0 || boundaries[^1] != (int)directory))
            boundaries.Add((int)directory);
        return boundaries.ToArray();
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
