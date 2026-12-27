using System.Collections.Immutable;
using System.IO.Compression;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using System.Security.Cryptography;
using System.Text;

namespace CellBridge.Client;

internal sealed class BrowserImage : IEquatable<BrowserImage>
{
    private readonly byte[]? _bytes;

    internal BrowserImage(byte[] bytes, string contentType)
    {
        _bytes = bytes;
        ContentType = contentType;
        Digest = ComputeDigest(bytes, contentType);
    }

    private readonly ImageSource? _source;

    private sealed record ImageSource(ImmutableArray<FileChunkSlice> Slices, long Offset, long CompressedLength,
        int Length, ushort CompressionMethod);

    private BrowserImage(string contentType, string digest, ImageSource source)
    {
        ContentType = contentType;
        Digest = digest;
        _source = source;
    }

    internal static BrowserImage CreateLazy(string contentType, ValidatedZipEntry entry, FileChunkMap map)
    {
        // Retain only the handles covering this picture. The request stream and
        // its verified payload cache can be released at the end of the GET.
        long payload = entry.LocalHeaderOffset + entry.LocalHeaderLength;
        var first = map.FindSliceIndex(payload);
        var last = map.FindSliceIndex(payload + entry.CompressedSize - 1);
        if (first < 0 || last < first || entry.CompressedSize <= 0)
            throw new StorageCorruptionException("Picture range falls outside the verified ZIP package.");
        long start = map.Slices[first].StartOffset;
        var slices = ImmutableArray.CreateBuilder<FileChunkSlice>(last - first + 1);
        for (int i = first; i <= last; i++)
            slices.Add(map.Slices[i] with { StartOffset = map.Slices[i].StartOffset - start });
        return new(contentType, ComputeDigestFromSha256(contentType, entry.UncompressedSha256),
            new ImageSource(slices.MoveToImmutable(), payload - start, entry.CompressedSize,
                checked((int)entry.UncompressedBytes), entry.CompressionMethod));
    }

    internal async ValueTask<BrowserImage> LoadAsync(StorageProvider provider, CancellationToken ct)
    {
        if (_source is not { } source) return this;
        var last = source.Slices[^1];
        var map = new FileChunkMap(last.StartOffset + last.Length, source.Slices);
        await using var view = new ChunkMapStream(map, provider.Content, provider.Limits.MaxObjectBytes);
        using var payload = new OfficePackageValidation.BoundedSubStream(view, source.Offset, source.CompressedLength);
        using var inflate = source.CompressionMethod == 8 ? new DeflateStream(payload, CompressionMode.Decompress) : null;
        Stream reader = inflate ?? (Stream)payload;
        var bytes = GC.AllocateUninitializedArray<byte>(source.Length);
        await reader.ReadExactlyAsync(bytes, ct);
        if (await reader.ReadAsync(new byte[1], ct) != 0)
            throw new StorageCorruptionException("Image exceeds its validated ZIP size.");
        var loaded = new BrowserImage(bytes, ContentType);
        if (loaded.Digest != Digest)
            throw new StorageCorruptionException("Image disagrees with its validated ZIP digest.");
        return loaded;
    }

    internal byte[] Bytes => _bytes ?? throw new InvalidOperationException("The image has not been read.");
    internal bool HasBytes => _bytes is not null;
    internal long CacheSize => _bytes?.LongLength ?? Math.Max(_source!.Length, _source.Slices.Length * 512L);
    internal string ContentType { get; }
    internal string Digest { get; }

    internal static string ComputeDigest(ReadOnlySpan<byte> bytes, string contentType) =>
        ComputeDigestFromSha256(contentType, Convert.ToHexStringLower(SHA256.HashData(bytes)));

    internal static string ComputeDigestFromSha256(string contentType, string uncompressedSha256LowerHex)
    {
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        hash.AppendData(Encoding.ASCII.GetBytes(contentType));
        hash.AppendData([0]);
        hash.AppendData(Encoding.ASCII.GetBytes(uncompressedSha256LowerHex));
        return Convert.ToHexString(hash.GetHashAndReset());
    }

    public bool Equals(BrowserImage? other) => Digest == other?.Digest;
    public override bool Equals(object? obj) => obj is BrowserImage image && Equals(image);
    public override int GetHashCode() => Digest.GetHashCode(StringComparison.Ordinal);

    internal const int MaxUploadBytes = 14 * 1024 * 1024 / 10;
    internal const string UploadError =
        "Choose a PNG or JPEG under 1.4 MiB, up to 8,192 pixels per side and 16,777,216 pixels in total.";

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
        if (OfficeImageMetadata.ReadPngSize(bytes) is { } png)
            return (bytes, "png", "image/png", png.Width, png.Height);
        if (OfficeImageMetadata.ReadJpegSize(bytes) is { } jpeg)
            return (bytes, "jpeg", "image/jpeg", jpeg.Width, jpeg.Height);
        throw new InvalidDataException(UploadError);
    }

    internal static int Base64Length(int bytes) => (bytes + 2) / 3 * 4;
}
