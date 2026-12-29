using System.Buffers.Binary;

namespace CellBridge.FssHttpB.OfficeCollaboration;

/// <summary>Version 1 of Office's per-member ZIP attributes.</summary>
internal readonly record struct OcsZipAttributes(ushort Method, uint Crc32, uint UncompressedBytes, uint CompressedBytes)
{
    internal string Encode()
    {
        Span<byte> data = stackalloc byte[16];
        BinaryPrimitives.WriteUInt16LittleEndian(data, 1);
        BinaryPrimitives.WriteUInt16LittleEndian(data[2..], Method);
        BinaryPrimitives.WriteUInt32LittleEndian(data[4..], Crc32);
        BinaryPrimitives.WriteUInt32LittleEndian(data[8..], UncompressedBytes);
        BinaryPrimitives.WriteUInt32LittleEndian(data[12..], CompressedBytes);
        return Convert.ToBase64String(data);
    }

    internal static OcsZipAttributes Decode(string? value, bool allowMergeHash = false)
    {
        // PowerPoint may append an opaque 16-byte merge hash to the ZIP fields.
        Span<byte> data = stackalloc byte[32];
        Span<char> canonical = stackalloc char[44];
        if (value is null || value.Length != 24 && (!allowMergeHash || value.Length != 44) ||
            !Convert.TryFromBase64String(value, data, out int size) ||
            size != 16 && (!allowMergeHash || size != 32) ||
            !Convert.TryToBase64Chars(data[..size], canonical, out int written) ||
            !canonical[..written].SequenceEqual(value) || BinaryPrimitives.ReadUInt16LittleEndian(data) != 1)
            throw new InvalidDataException("Invalid OCS ZIP attributes.");
        var result = new OcsZipAttributes(BinaryPrimitives.ReadUInt16LittleEndian(data[2..]),
            BinaryPrimitives.ReadUInt32LittleEndian(data[4..]), BinaryPrimitives.ReadUInt32LittleEndian(data[8..]),
            BinaryPrimitives.ReadUInt32LittleEndian(data[12..]));
        if (result.Method is not (0 or 8) || result.Method == 0 && result.CompressedBytes != result.UncompressedBytes)
            throw new InvalidDataException("Unsupported OCS ZIP attributes.");
        return result;
    }
}
