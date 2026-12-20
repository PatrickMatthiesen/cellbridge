using System.Buffers.Binary;

namespace CellBridge.Client;

internal static class BrowserImage
{
    private const int MaxSide = 8192;
    private const int MaxPixels = 16 * 1024 * 1024;
    private const string DataScheme = "data:";
    private const string Base64Marker = ";base64,";

    internal static (byte[] Bytes, string Extension, string ContentType, int Width, int Height)
        DecodeBase64(string? data, int maxBytes, PackageMemoryBudget budget, string error)
    {
        if (data is not { Length: > 0 } || data.Length > Base64Length(maxBytes) ||
            data.Length % 4 != 0 || data.Any(char.IsWhiteSpace))
            throw new InvalidDataException(error);

        var padding = data.EndsWith("==", StringComparison.Ordinal) ? 2 : data[^1] == '=' ? 1 : 0;
        var length = data.Length / 4 * 3 - padding;
        if (length > maxBytes)
            throw new InvalidDataException(error);

        budget.Charge(length);
        var bytes = new byte[length];
        if (!Convert.TryFromBase64String(data, bytes, out var written) || written != length)
            throw new InvalidDataException(error);
        if (ReadPngSize(bytes) is { } png)
            return (bytes, "png", "image/png", png.Width, png.Height);
        if (ReadJpegSize(bytes) is { } jpeg)
            return (bytes, "jpeg", "image/jpeg", jpeg.Width, jpeg.Height);
        throw new InvalidDataException(error);
    }

    internal static int Base64Length(int bytes) => (bytes + 2) / 3 * 4;

    internal static int DataUrlPrefixLength(string contentType) =>
        DataScheme.Length + contentType.Length + Base64Marker.Length;

    internal static string ToDataUrl(byte[] bytes, string contentType)
    {
        var prefixLength = DataUrlPrefixLength(contentType);
        return string.Create(prefixLength + Base64Length(bytes.Length), (bytes, contentType, prefixLength),
            static (destination, state) =>
            {
                DataScheme.AsSpan().CopyTo(destination);
                state.contentType.AsSpan().CopyTo(destination[DataScheme.Length..]);
                Base64Marker.AsSpan().CopyTo(destination[(state.prefixLength - Base64Marker.Length)..]);
                if (!Convert.TryToBase64Chars(state.bytes, destination[state.prefixLength..], out _))
                    throw new InvalidOperationException("The picture data URL buffer is too small.");
            });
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
}
