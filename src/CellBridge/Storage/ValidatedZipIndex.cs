using System.Collections.Immutable;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace CellBridge.Storage.Abstractions;

/// <summary>One byte slice of a verified chunk contributing to a ZIP record.</summary>
public readonly record struct ValidatedChunkSlice(
    [property: JsonPropertyName("key")] string ChunkKey,
    [property: JsonPropertyName("at")] int OffsetInChunk,
    [property: JsonPropertyName("len")] int Length);

/// <summary>Header-validated PNG/JPEG metadata recorded once when an image entry is admitted.</summary>
public sealed record ValidatedImageInfo(string Format, int Width, int Height, int Base64PlusCount);

/// <summary>Format and edit restrictions derived from the macro-enabled package metadata.</summary>
public sealed record ValidatedMacroPackage(string Extension, string VbaEnvelopeSha256, bool ReadOnly);

/// <summary>Per-entry validation record bound to exact covering chunk slices.</summary>
public sealed record ValidatedZipEntry(
    [property: JsonPropertyName("name")] string FullName,
    [property: JsonPropertyName("method")] ushort CompressionMethod,
    [property: JsonPropertyName("flags")] ushort Flags,
    [property: JsonPropertyName("crc")] uint Crc32,
    [property: JsonPropertyName("packed")] long CompressedSize,
    [property: JsonPropertyName("size")] long UncompressedBytes,
    [property: JsonPropertyName("sha256")] string UncompressedSha256,
    [property: JsonPropertyName("start")] long LocalHeaderOffset,
    [property: JsonPropertyName("header")] int LocalHeaderLength,
    [property: JsonPropertyName("length")] int LocalRecordLength,
    [property: JsonPropertyName("slices")] ImmutableArray<ValidatedChunkSlice> LocalRecordSlices)
{
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public ValidatedImageInfo? Image { get; init; }
}

/// <summary>Compact per-package validated ZIP index persisted for O(changed bytes) delta validation and lazy reads.</summary>
public sealed record ValidatedZipIndex(
    int FormatVersion,
    string PackageDigest,
    long PackageLength,
    long TotalExpandedBytes,
    ImmutableArray<ValidatedZipEntry> Entries)
{
    public const int CurrentFormatVersion = 1;

    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public ValidatedMacroPackage? MacroPackage { get; init; }

    public string ComputeDigest()
    {
        // Hash canonical UTF-8 directly. A large directory can have thousands
        // of entries even when the changed part is small.
        using var sha256 = SHA256.Create();
        using var sink = new CryptoStream(Stream.Null, sha256, CryptoStreamMode.Write);
        JsonSerializer.Serialize(sink, this);
        sink.FlushFinalBlock();
        return Convert.ToHexStringLower(sha256.Hash!);
    }

    public void ValidateFor(DocumentPackage package, long maxDocumentBytes)
    {
        Validate(maxDocumentBytes);
        if (PackageDigest != package.PackageDigest || PackageLength != package.Length ||
            ComputeDigest() != package.ZipIndexSha256)
            throw new StorageCorruptionException("ZIP validation index disagrees with the immutable package.");
    }

    public void Validate(long maxDocumentBytes)
    {
        if (FormatVersion != CurrentFormatVersion || PackageLength < 22 || TotalExpandedBytes < 0 ||
            !DocumentPackage.IsValidSha256(PackageDigest) || Entries.IsDefaultOrEmpty ||
            MacroPackage is { } macro && (OfficeDocumentFormat.ForExtension(macro.Extension)?.MacroEnabled != true ||
                !DocumentPackage.IsValidSha256(macro.VbaEnvelopeSha256)))
            throw new StorageCorruptionException("Invalid persisted ZIP validation index.");
        StorageLimits.Check("document bytes", PackageLength, maxDocumentBytes);
        StorageLimits.Check("expanded package bytes", TotalExpandedBytes, maxDocumentBytes);
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        long sum = 0, previousEnd = 0;
        foreach (var entry in Entries)
        {
            if (entry is null || string.IsNullOrEmpty(entry.FullName) || !names.Add(entry.FullName) ||
                entry.CompressionMethod is not (0 or 8) || (entry.Flags & ~0x080E) != 0 ||
                entry.CompressedSize < 0 || entry.UncompressedBytes < 0 ||
                entry.LocalHeaderLength < 30 || entry.LocalRecordLength < entry.LocalHeaderLength ||
                entry.CompressedSize > entry.LocalRecordLength - entry.LocalHeaderLength ||
                entry.LocalHeaderOffset < previousEnd || entry.LocalRecordLength > PackageLength - entry.LocalHeaderOffset ||
                entry.UncompressedBytes > TotalExpandedBytes - sum ||
                !DocumentPackage.IsValidSha256(entry.UncompressedSha256) || entry.LocalRecordSlices.IsDefaultOrEmpty)
                throw new StorageCorruptionException("Invalid persisted ZIP validation entry.");
            int remaining = entry.LocalRecordLength;
            foreach (var slice in entry.LocalRecordSlices)
            {
                if (!DocumentPackage.IsValidSha256(slice.ChunkKey) || slice.OffsetInChunk < 0 ||
                    slice.Length <= 0 || slice.Length > remaining || slice.OffsetInChunk > int.MaxValue - slice.Length)
                    throw new StorageCorruptionException("Invalid persisted ZIP record slice.");
                remaining -= slice.Length;
            }
            if (remaining != 0)
                throw new StorageCorruptionException("ZIP record slices do not cover the complete record.");
            previousEnd = entry.LocalHeaderOffset + entry.LocalRecordLength;
            sum += entry.UncompressedBytes;
        }
        if (sum != TotalExpandedBytes)
            throw new StorageCorruptionException("Persisted ZIP validation index expanded byte total disagrees with its entries.");
    }
}
