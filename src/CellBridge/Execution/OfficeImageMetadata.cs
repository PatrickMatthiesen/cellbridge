using System.Buffers.Binary;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

// Document admission and browser edits must apply the same picture limits.
internal static class OfficeImageMetadata
{
    internal const int MaxBytes = 8 * 1024 * 1024;
    private const int MaxSide = 8192;
    private const int MaxPixels = 16 * 1024 * 1024;

    internal static ValidatedImageInfo? Inspect(ReadOnlySpan<byte> bytes)
    {
        if (ReadPngSize(bytes) is { } png)
            return new("image/png", png.Width, png.Height, CountBase64PlusSigns(bytes));
        if (ReadJpegSize(bytes) is { } jpeg)
            return new("image/jpeg", jpeg.Width, jpeg.Height, CountBase64PlusSigns(bytes));
        return null;
    }

    internal static (int Width, int Height)? ReadPngSize(ReadOnlySpan<byte> bytes)
    {
        ReadOnlySpan<byte> signature = [137, 80, 78, 71, 13, 10, 26, 10];
        if (bytes.Length < 33 || !bytes.StartsWith(signature) ||
            BinaryPrimitives.ReadUInt32BigEndian(bytes[8..]) != 13 || !bytes.Slice(12, 4).SequenceEqual("IHDR"u8))
            return null;
        var size = ImageSize(BinaryPrimitives.ReadUInt32BigEndian(bytes[16..]),
            BinaryPrimitives.ReadUInt32BigEndian(bytes[20..]));
        if (size is null)
            return null;

        var hasData = false;
        bytes = bytes[33..];
        while (bytes.Length >= 12)
        {
            var length = BinaryPrimitives.ReadUInt32BigEndian(bytes);
            if (length > bytes.Length - 12)
                return null;
            var type = bytes.Slice(4, 4);
            if (type.SequenceEqual("IEND"u8))
                return hasData && length == 0 && bytes.Length == 12 ? size : null;
            if (type.SequenceEqual("IHDR"u8) || type.SequenceEqual("acTL"u8))
                return null;
            hasData |= type.SequenceEqual("IDAT"u8) && length > 0;
            bytes = bytes[(12 + (int)length)..];
        }
        return null;
    }

    internal static (int Width, int Height)? ReadJpegSize(ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length < 4 || bytes[0] != 0xFF || bytes[1] != 0xD8 || bytes[^2] != 0xFF || bytes[^1] != 0xD9)
            return null;

        (int Width, int Height)? size = null;
        bytes = bytes[2..];
        while (bytes.Length >= 4 && bytes[0] == 0xFF)
        {
            bytes = bytes[1..];
            var marker = bytes[0];
            if (marker == 0xFF)
                continue;
            var length = BinaryPrimitives.ReadUInt16BigEndian(bytes[1..]);
            if (length < 2 || length >= bytes.Length)
                return null;
            if (marker == 0xDA)
                return length >= 8 && length + 3 < bytes.Length ? size : null;
            if (marker is 0xC0 or 0xC1 or 0xC2)
            {
                if (size is not null || length < 11 || bytes[3] != 8)
                    return null;
                size = ImageSize(BinaryPrimitives.ReadUInt16BigEndian(bytes[6..]),
                    BinaryPrimitives.ReadUInt16BigEndian(bytes[4..]));
                if (size is null)
                    return null;
            }
            bytes = bytes[(1 + length)..];
        }
        return null;
    }

    private static (int Width, int Height)? ImageSize(uint width, uint height) =>
        width is > 0 and <= MaxSide && height is > 0 and <= MaxSide &&
        width * height <= MaxPixels ? ((int)width, (int)height) : null;

    internal static int CountBase64PlusSigns(ReadOnlySpan<byte> bytes)
    {
        // '+' is alphabet index 62. The padded tail can produce it only in its first two sextets.
        const int plus = 62;
        var count = 0;
        while (bytes.Length >= 3)
        {
            var group = (bytes[0] << 16) | (bytes[1] << 8) | bytes[2];
            count += (group >> 18) == plus ? 1 : 0;
            count += ((group >> 12) & 63) == plus ? 1 : 0;
            count += ((group >> 6) & 63) == plus ? 1 : 0;
            count += (group & 63) == plus ? 1 : 0;
            bytes = bytes[3..];
        }
        if (!bytes.IsEmpty && (bytes[0] >> 2) == plus)
            count++;
        if (bytes.Length == 2 && (((bytes[0] & 3) << 4) | (bytes[1] >> 4)) == plus)
            count++;
        return count;
    }
}
