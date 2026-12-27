using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;

namespace CellBridge.Client;

internal sealed class BrowserImage(byte[] bytes, string contentType) : IEquatable<BrowserImage>
{
    internal byte[] Bytes => bytes;
    internal string ContentType => contentType;
    internal string Digest { get; } = ComputeDigest(bytes, contentType);

    private static string ComputeDigest(byte[] bytes, string contentType)
    {
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        hash.AppendData(Encoding.ASCII.GetBytes(contentType));
        hash.AppendData([0]);
        hash.AppendData(bytes);
        return Convert.ToHexString(hash.GetHashAndReset());
    }

    public bool Equals(BrowserImage? other) => Digest == other?.Digest;
    public override bool Equals(object? obj) => obj is BrowserImage image && Equals(image);
    public override int GetHashCode() => Digest.GetHashCode(StringComparison.Ordinal);

    internal const int MaxUploadBytes = 14 * 1024 * 1024 / 10;
    internal const string UploadError =
        "Choose a PNG or JPEG under 1.4 MiB, up to 8,192 pixels per side and 16,777,216 pixels in total.";
    private const int MaxSide = 8192;
    private const int MaxPixels = 16 * 1024 * 1024;

    internal static (byte[] Bytes, string Extension, string ContentType, int Width, int Height)
        DecodeBase64(string? data, PackageMemoryBudget budget)
    {
        if (data is not { Length: > 0 } || data.Length > Base64Length(MaxUploadBytes) ||
            data.Length % 4 != 0 || data.Any(char.IsWhiteSpace))
            throw new InvalidDataException(UploadError);

        var padding = data.EndsWith("==", StringComparison.Ordinal) ? 2 : data[^1] == '=' ? 1 : 0;
        var length = data.Length / 4 * 3 - padding;
        if (length > MaxUploadBytes)
            throw new InvalidDataException(UploadError);

        budget.Charge(length);
        var bytes = new byte[length];
        if (!Convert.TryFromBase64String(data, bytes, out var written) || written != length)
            throw new InvalidDataException(UploadError);
        if (ReadPngSize(bytes) is { } png)
            return (bytes, "png", "image/png", png.Width, png.Height);
        if (ReadJpegSize(bytes) is { } jpeg)
            return (bytes, "jpeg", "image/jpeg", jpeg.Width, jpeg.Height);
        throw new InvalidDataException(UploadError);
    }

    internal static int Base64Length(int bytes) => (bytes + 2) / 3 * 4;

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
