using System.Buffers.Binary;
using System.Collections.Immutable;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.Json.Serialization.Metadata;
using CellBridge.AspNetCore;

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

public sealed record ValidatedMacroContentType(bool IsDefault, string Name, string Type);

public sealed record ValidatedMacroLink(string Id, string Type, string Target, string? Mode, string? Resolved);

public sealed record ValidatedMacroRelationships(bool ReadOnly, bool CanonicalVbaLinks, bool CanonicalOwnedXml,
    bool Owned, ImmutableArray<ValidatedMacroLink> Links)
{
    internal long RetainedSize => 64 + Links.Sum(link => 64L + link.Id.Length + link.Type.Length +
        link.Target.Length + (link.Resolved?.Length ?? 0));
}

public sealed record ValidatedMacroMain(string Extension, ImmutableArray<string>? NumericRelationshipIds);

public sealed record ValidatedPresentationAlias(
    [property: JsonPropertyName("part")] string PartName,
    [property: JsonPropertyName("alias")] string WireAlias);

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

    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public ImmutableArray<ValidatedMacroContentType>? MacroContentTypes { get; init; }

    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? MacroOfficeDocumentTarget { get; init; }

    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public ValidatedMacroRelationships? MacroRelationships { get; init; }

    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public ValidatedMacroMain? MacroMain { get; init; }

    internal bool HasMacroMetadata => MacroContentTypes is not null || MacroOfficeDocumentTarget is not null ||
        MacroRelationships is not null || MacroMain is not null;

    internal ValidatedZipEntry WithoutMacroMetadata() => HasMacroMetadata ? this with
    {
        MacroContentTypes = null,
        MacroOfficeDocumentTarget = null,
        MacroRelationships = null,
        MacroMain = null,
    } : this;

    [JsonInclude, JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull), JsonPropertyName("ocsId")]
    internal string? CollaborationBlobId { get; init; }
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

    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? MacroRelationshipScopeSha256 { get; init; }

    [JsonInclude, JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull), JsonPropertyName("ocsPpt")]
    internal ImmutableArray<ValidatedPresentationAlias>? PresentationAliases { get; init; }

    internal const int MacroContentTypeBudget = 16 * 1024;
    internal const int MacroRelationshipBudget = 64 * 1024;
    internal const int MacroRelationshipPartBudget = 8 * 1024;
    internal const int MacroMainIdBudget = 4 * 1024;
    internal const int MacroOfficeDocumentTargetLimit = 1024;

    // The optional OCS metadata has its own digests. Preserve the canonical ZIP index
    // digest for legacy indexes and for recovery from an immutable graph.
    private static readonly JsonSerializerOptions DigestJson = new()
    {
        TypeInfoResolver = new DefaultJsonTypeInfoResolver
        {
            Modifiers =
            {
                static type =>
                {
                    if (type.Type == typeof(ValidatedZipEntry))
                        type.Properties.Remove(type.Properties.Single(property => property.Name == "ocsId"));
                    else if (type.Type == typeof(ValidatedZipIndex))
                        type.Properties.Remove(type.Properties.Single(property => property.Name == "ocsPpt"));
                },
            },
        },
    };

    public string ComputeDigest()
    {
        // Hash canonical UTF-8 directly. A large directory can have thousands
        // of entries even when the changed part is small.
        using var sha256 = SHA256.Create();
        using var sink = new CryptoStream(Stream.Null, sha256, CryptoStreamMode.Write);
        JsonSerializer.Serialize(sink, this, DigestJson);
        sink.FlushFinalBlock();
        return Convert.ToHexStringLower(sha256.Hash!);
    }

    internal ValidatedZipIndex ForRecordedDigest(string expectedDigest)
    {
        if (ComputeDigest() == expectedDigest)
            return this;

        if (MacroRelationshipScopeSha256 is not null)
        {
            // Older revisions authenticated the same ZIP entries without these derived summaries.
            var legacy = this with
            {
                MacroRelationshipScopeSha256 = null,
                Entries = Entries.Select(entry => entry.WithoutMacroMetadata()).ToImmutableArray(),
            };
            if (legacy.ComputeDigest() == expectedDigest)
                return legacy;
        }
        throw new StorageCorruptionException("Rebuilt ZIP validation index disagrees with the immutable package.");
    }

    internal string? ComputeCollaborationIdsDigest(string zipIndexDigest)
    {
        if (!Entries.Any(static entry => entry.CollaborationBlobId is not null)) return null;

        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        hash.AppendData("CellBridge.OCS.SpookyHash.V2"u8);
        hash.AppendData(Convert.FromHexString(zipIndexDigest));
        Span<byte> idBytes = stackalloc byte[17];
        Span<char> encoded = stackalloc char[24];
        foreach (var entry in Entries)
        {
            string? id = entry.CollaborationBlobId;
            idBytes[0] = id is null ? (byte)0 : (byte)1;
            if (id is null)
                hash.AppendData(idBytes[..1]);
            else
            {
                if (!Convert.TryFromBase64String(id, idBytes[1..], out int length) || length != 16 ||
                    !Convert.TryToBase64Chars(idBytes[1..], encoded, out _) || !id.AsSpan().SequenceEqual(encoded))
                    return null;
                hash.AppendData(idBytes);
            }
        }
        return Convert.ToHexStringLower(hash.GetHashAndReset());
    }

    // Callers validate the canonical index against the immutable package before
    // looking at the optional IDs. An older or pruned row may omit those IDs.
    internal bool HasVerifiedCollaborationIds(DocumentPackage package) =>
        PackageDigest == package.PackageDigest && PackageLength == package.Length &&
        package.ZipCollaborationIdsSha256 is { } digest && package.ZipIndexSha256 is { } zipIndexDigest &&
        ComputeCollaborationIdsDigest(zipIndexDigest) == digest;

    internal string? ComputePresentationAliasesDigest(string zipIndexDigest)
    {
        if (PresentationAliases is not { IsDefault: false } aliases) return null;

        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        hash.AppendData("CellBridge.OCS.PptAliases.V1"u8);
        hash.AppendData(Convert.FromHexString(zipIndexDigest));
        // The builder sorts aliases by part name, and persisted indexes
        // validate that order before verification.
        Span<byte> bytes = stackalloc byte[sizeof(int) + 3 * OfficePackageValidation.MaxCollaborationPartName];
        foreach (var alias in aliases)
        {
            AppendName(alias.PartName, hash, bytes);
            AppendName(alias.WireAlias, hash, bytes);
        }
        return Convert.ToHexStringLower(hash.GetHashAndReset());

        static void AppendName(string name, IncrementalHash hash, Span<byte> bytes)
        {
            int length = Encoding.UTF8.GetBytes(name, bytes[sizeof(int)..]);
            BinaryPrimitives.WriteInt32LittleEndian(bytes, length);
            hash.AppendData(bytes[..(sizeof(int) + length)]);
        }
    }

    internal bool HasVerifiedPresentationAliases(DocumentPackage package) =>
        PackageDigest == package.PackageDigest && PackageLength == package.Length &&
        package.OcsPresentationSupported == true &&
        package.ZipPresentationAliasesSha256 is { } digest && package.ZipIndexSha256 is { } zipIndexDigest &&
        ComputePresentationAliasesDigest(zipIndexDigest) == digest;

    internal Dictionary<string, string> ToPresentationAliasDictionary() =>
        PresentationAliases is { IsDefault: false } aliases
            ? aliases.ToDictionary(alias => alias.PartName, alias => alias.WireAlias, StringComparer.Ordinal)
            : new(StringComparer.Ordinal);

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
            MacroRelationshipScopeSha256 is { } scope && (MacroPackage is null || !DocumentPackage.IsValidSha256(scope)) ||
            MacroPackage is { } macro && (OfficeDocumentFormat.ForExtension(macro.Extension)?.MacroEnabled != true ||
                !DocumentPackage.IsValidSha256(macro.VbaEnvelopeSha256)))
            throw new StorageCorruptionException("Invalid persisted ZIP validation index.");
        StorageLimits.Check("document bytes", PackageLength, maxDocumentBytes);
        StorageLimits.Check("expanded package bytes", TotalExpandedBytes, maxDocumentBytes);
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        long sum = 0, previousEnd = 0;
        long relationshipBudget = MacroRelationshipBudget;
        bool hasMain = false;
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
            ValidateMacroEntry(entry, ref relationshipBudget, ref hasMain);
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
        if (MacroRelationshipScopeSha256 is not null && !hasMain)
            throw new StorageCorruptionException("Missing main part validation in persisted macro metadata.");
        if (PresentationAliases is { } aliases)
        {
            if (aliases.IsDefault)
                throw new StorageCorruptionException("Invalid persisted PowerPoint alias metadata.");
            string? previous = null;
            foreach (var alias in aliases)
            {
                if (alias is null ||
                    alias.PartName is not { Length: > 0 and <= OfficePackageValidation.MaxCollaborationPartName } ||
                    alias.WireAlias is not { Length: > 0 and <= OfficePackageValidation.MaxCollaborationPartName } ||
                    StringComparer.Ordinal.Compare(previous, alias.PartName) >= 0)
                    throw new StorageCorruptionException("Invalid persisted PowerPoint alias metadata.");
                previous = alias.PartName;
            }
        }
    }

    private void ValidateMacroEntry(ValidatedZipEntry entry, ref long relationshipBudget, ref bool hasMain)
    {
        if (!entry.HasMacroMetadata) return;

        if (MacroRelationshipScopeSha256 is null ||
            entry.MacroContentTypes is { } types &&
                (!entry.FullName.Equals(ExcelWorkbookPart.ContentTypes, StringComparison.OrdinalIgnoreCase) || types.IsDefault ||
                 types.Any(type => type is null || string.IsNullOrEmpty(type.Name) || string.IsNullOrWhiteSpace(type.Type)) ||
                 types.Sum(type => 32L + type.Name.Length + type.Type.Length) > MacroContentTypeBudget) ||
            entry.MacroOfficeDocumentTarget is { } target &&
                (!entry.FullName.Equals(ExcelWorkbookPart.RootRelationships, StringComparison.OrdinalIgnoreCase) ||
                 target.Length is 0 or > MacroOfficeDocumentTargetLimit))
            throw new StorageCorruptionException("Invalid persisted macro package entry metadata.");

        if (entry.MacroRelationships is { } relationships)
        {
            if (!entry.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) || relationships.Links.IsDefault ||
                relationships.Links.Any(link => link is null || string.IsNullOrEmpty(link.Id) ||
                    string.IsNullOrEmpty(link.Type) || string.IsNullOrEmpty(link.Target) ||
                    link.Mode is not (null or "Internal" or "External")))
                throw new StorageCorruptionException("Invalid persisted macro relationship metadata.");
            long size = relationships.RetainedSize;
            if (size > MacroRelationshipPartBudget || (relationshipBudget -= size) < 0)
                throw new StorageCorruptionException("Invalid persisted macro relationship metadata.");
        }

        if (entry.MacroMain is { } main)
        {
            if (hasMain || main.Extension != MacroPackage!.Extension ||
                main.NumericRelationshipIds is { } ids && (ids.IsDefault ||
                    ids.Any(id => id is null || !AspNetCore.MacroPackageValidation.IsNumericRelationshipId(id)) ||
                    ids.Sum(id => 16L + id.Length) > MacroMainIdBudget))
                throw new StorageCorruptionException("Invalid persisted macro main part metadata.");
            hasMain = true;
        }
    }
}
