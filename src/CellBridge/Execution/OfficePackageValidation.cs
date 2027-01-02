using System.Buffers;
using System.Buffers.Binary;
using System.Collections.Immutable;
using System.IO.Compression;
using System.IO.Hashing;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using CellBridge.FssHttpB;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>
/// Central-directory-first, incremental ZIP package validator.
/// Reuses verified uncompressed sizes, digests, and image metadata for untouched entries
/// whose covering chunk slices match a previously validated revision, while enforcing
/// strict non-overlapping local records, file-type checks, CRC-32 integrity, and
/// cumulative expanded-byte limits across all entries.
/// </summary>
internal static class OfficePackageValidation
{
    private const uint EocdSignature = 0x06054b50;
    private const uint Zip64LocatorSignature = 0x07064b50;
    private const uint Zip64EocdSignature = 0x06064b50;
    private const uint CentralDirectorySignature = 0x02014b50;
    private const uint LocalHeaderSignature = 0x04034b50;
    private const uint DataDescriptorSignature = 0x08074b50;
    private const int MaxZipEntries = 100_000;
    internal const int MaxCollaborationEntries = 4094;
    internal const int MaxCollaborationPartName = 512;
    private const int StandardMetadataCacheSize = 512;
    private const string FormatMismatch = "The proposed package does not match the document's file type.";

    // The keys are digests of already-validated ZIP entries. A hit can reuse
    // the OPC metadata without fetching unchanged leaves on an incremental save.
    private static readonly object MetadataCacheLock = new();
    private static readonly Dictionary<MetadataKey, StandardMetadata> MetadataCache = [];
    private static readonly Queue<MetadataKey> MetadataCacheOrder = [];

    private readonly record struct MetadataKey(string ManifestDigest, string? RootRelationshipsDigest, string? ConventionalPath);
    private sealed record StandardMetadata(string MainPart, OfficeDocumentFormat Format, string MainDigest);

    internal static async ValueTask ValidateDocumentAsync(Stream content, string documentUrl,
        long maxExpandedBytes, CancellationToken cancellationToken)
    {
        _ = await ValidateCoreAsync(content, chunkMap: null, DocumentExtension(documentUrl), maxExpandedBytes,
            parentIndex: null, cancellationToken);
    }

    internal static async ValueTask<ValidatedZipIndex> ValidateChunkedDocumentAsync(
        ChunkMapStream content,
        string documentUrl,
        long maxExpandedBytes,
        ValidatedZipIndex? parentIndex,
        CancellationToken cancellationToken,
        bool collectCollaborationIds = false,
        DocumentPackage? parentPackage = null)
    {
        var result = await InspectChunkedDocumentAsync(content, documentUrl, maxExpandedBytes, parentIndex,
            cancellationToken, collectCollaborationIds, parentPackage);
        return result.ToIndex(content.ChunkMap);
    }

    internal static ValueTask<ValidatedDocumentResult> InspectChunkedDocumentAsync(
        ChunkMapStream content, string documentUrl, long maxExpandedBytes, ValidatedZipIndex? parentIndex,
        CancellationToken cancellationToken, bool collectCollaborationIds, DocumentPackage? parentPackage) =>
        ValidateCoreAsync(content, content.ChunkMap, DocumentExtension(documentUrl), maxExpandedBytes,
            parentIndex, cancellationToken, collectCollaborationIds, parentPackage);

    internal static async ValueTask<ValidatedZipIndex> ValidateRecoveryPackageAsync(
        ChunkMapStream content, long maxExpandedBytes, CancellationToken cancellationToken)
    {
        var result = await ValidateCoreAsync(content, content.ChunkMap, requiredExtension: null, maxExpandedBytes,
            parentIndex: null, cancellationToken);
        return result.ToIndex(content.ChunkMap);
    }

    internal static async ValueTask<ValidatedDocumentResult> ValidateWholeFileAsync(
        Stream content,
        string documentUrl,
        long maxExpandedBytes,
        CancellationToken cancellationToken,
        bool collectCollaborationIds = false)
    {
        return await ValidateCoreAsync(content, chunkMap: null, DocumentExtension(documentUrl), maxExpandedBytes,
            parentIndex: null, cancellationToken, collectCollaborationIds);
    }

    private static string DocumentExtension(string documentUrl) => Path.GetExtension(documentUrl);

    // Whole-file uploads are validated before the FSSHTTPD graph is built.
    // Bind new records to their final leaf slices only after resolving the graph.
    internal sealed class ValidatedDocumentResult(long totalExpandedBytes, List<ValidatedZipEntry> entries,
        IReadOnlyList<int> chunkBoundaries, ValidatedMacroPackage? macroPackage, string? macroRelationshipScope,
        bool collectsCollaborationIds)
    {
        internal IReadOnlyList<int> ChunkBoundaries => chunkBoundaries;
        internal ValidatedMacroPackage? MacroPackage => macroPackage;
        internal IReadOnlyList<ValidatedZipEntry> Entries => entries;
        internal string? MacroRelationshipScope => macroRelationshipScope;
        internal bool CollectsCollaborationIds => collectsCollaborationIds;
        internal bool? OcsPresentationSupported { get; init; }
        internal ImmutableArray<ValidatedPresentationAlias>? PresentationAliases { get; init; }

        internal ValidatedZipIndex ToIndex(FileChunkMap chunkMap)
        {
            var builder = ImmutableArray.CreateBuilder<ValidatedZipEntry>(entries.Count);
            foreach (var entry in entries)
            {
                builder.Add(entry.LocalRecordSlices.IsDefault
                    ? entry with { LocalRecordSlices = chunkMap.GetCoveringSlices(entry.LocalHeaderOffset, entry.LocalRecordLength) }
                    : entry);
            }
            return new ValidatedZipIndex(ValidatedZipIndex.CurrentFormatVersion, chunkMap.PackageDigest,
                chunkMap.TotalLength, totalExpandedBytes, builder.MoveToImmutable())
            {
                MacroPackage = macroPackage,
                MacroRelationshipScopeSha256 = macroRelationshipScope,
                PresentationAliases = PresentationAliases,
            };
        }
    }

    internal sealed record CdEntry(
        string FullName,
        byte[] RawName,
        ushort CompressionMethod,
        ushort Flags,
        uint Crc32,
        long CompressedSize,
        long UncompressedSize,
        long LocalHeaderOffset,
        bool UsesZip64,
        int CentralOffset = 0,
        int CentralLength = 0);

    private static async ValueTask<ValidatedDocumentResult> ValidateCoreAsync(
        Stream content,
        FileChunkMap? chunkMap,
        string? requiredExtension,
        long maxExpandedBytes,
        ValidatedZipIndex? parentIndex,
        CancellationToken cancellationToken,
        bool collectCollaborationIds = false,
        DocumentPackage? parentPackage = null)
    {
        try
        {
            return await InspectAsync(content, chunkMap, requiredExtension, maxExpandedBytes, parentIndex, cancellationToken,
                collectCollaborationIds, parentPackage);
        }
        catch (Exception error) when (error is OverflowException or DecoderFallbackException)
        {
            throw new InvalidDataException("Invalid ZIP size, offset or filename encoding.", error);
        }
    }

    private static async ValueTask<ValidatedDocumentResult> InspectAsync(Stream content, FileChunkMap? chunkMap,
        string? requiredExtension, long maxExpandedBytes, ValidatedZipIndex? parentIndex, CancellationToken cancellationToken,
        bool collectCollaborationIds, DocumentPackage? parentPackage)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (!content.CanSeek)
            throw new InvalidDataException("Package validation requires a seekable stream.");
        long totalLength = content.Length;
        StorageLimits.Check("document bytes", totalLength, maxExpandedBytes);
        if (totalLength < 22)
            throw new InvalidDataException("The proposed package is not a valid ZIP archive.");

        var requiredFormat = requiredExtension is null ? null : OfficeDocumentFormat.ForExtension(requiredExtension) ??
            throw new InvalidDataException("The proposed file type is not supported.");

        var (cdOffset, cdSize, entryCount, zip64) =
            await ReadCentralDirectoryBoundsAsync(content, totalLength, maxExpandedBytes, cancellationToken);
        if (entryCount > MaxZipEntries)
            throw new InvalidDataException("The proposed ZIP archive exceeds the maximum entry count.");

        var cdBytes = new byte[checked((int)cdSize)];
        await ReadExactAtAsync(content, cdOffset, cdBytes, cancellationToken);
        var cdEntries = ParseCentralDirectory(cdBytes, entryCount, cdOffset, maxExpandedBytes, out bool zip64Offsets);
        // Match the byte-array planner. ZIP64 directory records and offsets
        // use regular fixed-size chunks. Existing graphs keep their own leaves.
        var boundaries = chunkMap is null && totalLength <= int.MaxValue && !zip64 && !zip64Offsets
            ? new ZipChunking.RecordBoundaries() : null;

        if (!cdEntries.Any(entry => entry.FullName.Equals(ExcelWorkbookPart.ContentTypes, StringComparison.OrdinalIgnoreCase)))
            throw new InvalidDataException(FormatMismatch);

        var byLocal = cdEntries.OrderBy(e => e.LocalHeaderOffset).ToArray();
        for (int i = 1; i < byLocal.Length; i++)
        {
            if (byLocal[i].LocalHeaderOffset == byLocal[i - 1].LocalHeaderOffset)
                throw new InvalidDataException("The proposed ZIP archive contains overlapping local file headers.");
        }

        // Absolute offsets can change after editing an earlier record. Accept a
        // parent entry only when its entire local record still has the same slices.
        var parent = parentIndex?.Entries.ToDictionary(e => e.FullName, StringComparer.Ordinal);
        long totalExpanded = 0;
        var validated = new List<ValidatedZipEntry>(byLocal.Length);
        bool collectPresentationAliases = collectCollaborationIds && requiredFormat?.Extension == ".pptx";
        collectCollaborationIds = collectCollaborationIds && (requiredFormat?.Extension is ".xlsx" or ".pptx" or ".docx") &&
            byLocal.Length <= MaxCollaborationEntries && byLocal.All(e => e.FullName.Length <= MaxCollaborationPartName);
        bool reuseCollaborationIds = collectCollaborationIds && parentPackage is not null &&
            parentIndex?.HasVerifiedCollaborationIds(parentPackage) == true;
        var localHeaderFixed = new byte[30];
        var crc = new Crc32();
        var copyBuffer = ArrayPool<byte>.Shared.Rent(64 * 1024);
        try
        {
            for (int i = 0; i < byLocal.Length; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var entry = byLocal[i];
                long nextBoundary = i + 1 < byLocal.Length ? byLocal[i + 1].LocalHeaderOffset : cdOffset;
                long availableSpace = nextBoundary - entry.LocalHeaderOffset;
                if (availableSpace < 30)
                    throw new InvalidDataException("ZIP local record overlaps the next entry or central directory.");
                boundaries?.Add((int)entry.LocalHeaderOffset, (int)nextBoundary, entry.RawName);

                if (entry.UncompressedSize > maxExpandedBytes - totalExpanded)
                    throw new StorageQuotaExceededException("expanded package bytes",
                        checked(totalExpanded + entry.UncompressedSize), maxExpandedBytes);
                if (chunkMap is not null && parent is not null && parent.TryGetValue(entry.FullName, out var previous) &&
                    previous.CompressionMethod == entry.CompressionMethod && previous.Flags == entry.Flags &&
                    previous.Crc32 == entry.Crc32 && previous.CompressedSize == entry.CompressedSize &&
                    previous.UncompressedBytes == entry.UncompressedSize && previous.LocalRecordLength <= availableSpace &&
                    (!entry.UsesZip64 || (entry.Flags & 8) == 0 ||
                        previous.LocalRecordLength - previous.LocalHeaderLength - previous.CompressedSize >= 20) &&
                    chunkMap.MatchesCoveringSlices(entry.LocalHeaderOffset, previous.LocalRecordLength, previous.LocalRecordSlices))
                {
                    totalExpanded += previous.UncompressedBytes;
                    validated.Add(entry.LocalHeaderOffset == previous.LocalHeaderOffset &&
                        (reuseCollaborationIds || previous.CollaborationBlobId is null) ? previous : previous with
                        {
                            LocalHeaderOffset = entry.LocalHeaderOffset,
                            CollaborationBlobId = reuseCollaborationIds ? previous.CollaborationBlobId : null,
                        });
                    continue;
                }

                // Read and validate the local file header.
                await ReadExactAtAsync(content, entry.LocalHeaderOffset, localHeaderFixed, cancellationToken);
                if (BinaryPrimitives.ReadUInt32LittleEndian(localHeaderFixed) != LocalHeaderSignature)
                    throw new InvalidDataException("Invalid ZIP local file header signature.");
                ushort localFlags = BinaryPrimitives.ReadUInt16LittleEndian(localHeaderFixed.AsSpan(6));
                ushort localMethod = BinaryPrimitives.ReadUInt16LittleEndian(localHeaderFixed.AsSpan(8));
                uint localCrc = BinaryPrimitives.ReadUInt32LittleEndian(localHeaderFixed.AsSpan(14));
                uint localCompSize = BinaryPrimitives.ReadUInt32LittleEndian(localHeaderFixed.AsSpan(18));
                uint localUncompSize = BinaryPrimitives.ReadUInt32LittleEndian(localHeaderFixed.AsSpan(22));
                int localNameLen = BinaryPrimitives.ReadUInt16LittleEndian(localHeaderFixed.AsSpan(26));
                int localExtraLen = BinaryPrimitives.ReadUInt16LittleEndian(localHeaderFixed.AsSpan(28));

                int localHeaderLength = 30 + localNameLen + localExtraLen;
                if (localFlags != entry.Flags || localMethod != entry.CompressionMethod ||
                    localNameLen != entry.RawName.Length || localHeaderLength > availableSpace ||
                    entry.CompressedSize > availableSpace - localHeaderLength)
                    throw new InvalidDataException("ZIP local header disagrees with or overlaps another record.");
                long payloadOffset = entry.LocalHeaderOffset + localHeaderLength;
                long payloadEnd = payloadOffset + entry.CompressedSize;

                var nameAndExtra = new byte[localNameLen + localExtraLen];
                await ReadExactAtAsync(content, entry.LocalHeaderOffset + 30, nameAndExtra, cancellationToken);
                if (!nameAndExtra.AsSpan(0, localNameLen).SequenceEqual(entry.RawName))
                    throw new InvalidDataException("ZIP local header filename disagrees with the central directory.");

                long compressed = localCompSize, expanded = localUncompSize;
                if (compressed == uint.MaxValue || expanded == uint.MaxValue)
                {
                    long offset = 0;
                    int disk = 0;
                    ParseZip64Extra(nameAndExtra.AsSpan(localNameLen), ref expanded, ref compressed, ref offset, ref disk);
                }
                bool hasDescriptor = (localFlags & 8) != 0;
                if ((!hasDescriptor || localCrc != 0) && localCrc != entry.Crc32 ||
                    (!hasDescriptor || compressed != 0) && compressed != entry.CompressedSize ||
                    (!hasDescriptor || expanded != 0) && expanded != entry.UncompressedSize)
                    throw new InvalidDataException("ZIP local header sizes or CRC disagree with the central directory.");

                int descriptorLength = 0;
                if ((localFlags & 8) != 0)
                {
                    descriptorLength = await ValidateDataDescriptorAsync(content, payloadEnd, nextBoundary, entry, cancellationToken);
                }
                int localRecordLength = checked((int)(localHeaderLength + entry.CompressedSize + descriptorLength));

                var collaborationHash = collectCollaborationIds ? new OcsBlobHash() : null;
                var (uncompressedBytes, sha256, imageInfo) = await InflateAndVerifyEntryAsync(
                    content, payloadOffset, entry, maxExpandedBytes, totalExpanded, copyBuffer, crc,
                    collaborationHash, cancellationToken);
                totalExpanded = checked(totalExpanded + uncompressedBytes);

                validated.Add(new ValidatedZipEntry(
                    entry.FullName,
                    entry.CompressionMethod,
                    entry.Flags,
                    entry.Crc32,
                    entry.CompressedSize,
                    uncompressedBytes,
                    sha256,
                    entry.LocalHeaderOffset,
                    localHeaderLength,
                    localRecordLength,
                    LocalRecordSlices: default) { Image = imageInfo, CollaborationBlobId = collaborationHash?.Finish() });
            }
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(copyBuffer, clearArray: true);
        }

        var (macroPackage, macroScope) = await ValidateOfficeMetadataAsync(content, validated, requiredFormat,
            parent, parentIndex?.MacroRelationshipScopeSha256, maxExpandedBytes, cancellationToken);
        bool? presentationSupported = collectPresentationAliases ? false : null;
        ImmutableArray<ValidatedPresentationAlias>? presentationAliases = null;
        if (collectPresentationAliases && collectCollaborationIds)
            (presentationSupported, presentationAliases) = await ValidatePresentationAliasesAsync(
                content, validated, parent, parentIndex, parentPackage, cancellationToken);
        return new ValidatedDocumentResult(totalExpanded, validated,
            boundaries?.Finish((int)cdOffset, (int)totalLength) ?? [], macroPackage, macroScope, collectCollaborationIds)
        {
            OcsPresentationSupported = presentationSupported,
            PresentationAliases = presentationAliases,
        };
    }

    private static async ValueTask<(bool? Supported, ImmutableArray<ValidatedPresentationAlias>? Aliases)>
        ValidatePresentationAliasesAsync(
            Stream content, List<ValidatedZipEntry> entries, Dictionary<string, ValidatedZipEntry>? parent,
            ValidatedZipIndex? parentIndex, DocumentPackage? parentPackage, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (entries.Any(entry => OcsPresentationNames.IsPresentationMetadata(entry.FullName) &&
            entry.UncompressedBytes > OcsPresentationNames.PartUncompressedLimit))
            return (false, null);

        var mappingParts = entries.Where(entry => OcsPresentationNames.IsMappingPart(entry.FullName)).ToArray();
        if (mappingParts.Sum(entry => entry.CompressedSize) > OcsPresentationNames.MappingCompressedLimit ||
            mappingParts.Sum(entry => entry.UncompressedBytes) > OcsPresentationNames.MappingExpandedLimit)
            return (false, null);

        bool unchanged = parent is not null && parent.Count == entries.Count &&
            entries.All(entry => parent.ContainsKey(entry.FullName)) &&
            mappingParts.All(HasMatchingDigest);
        if (unchanged && parentPackage?.OcsPresentationSupported == false &&
            parent!.Values.All(entry => !OcsPresentationNames.IsPresentationMetadata(entry.FullName) ||
                entry.UncompressedBytes <= OcsPresentationNames.PartUncompressedLimit) &&
            parent.Values.Where(entry => OcsPresentationNames.IsMappingPart(entry.FullName))
                .Sum(entry => entry.CompressedSize) <= OcsPresentationNames.MappingCompressedLimit)
            return (false, null);

        var verifiedParent = parentIndex is not null && parentPackage is not null &&
            parentIndex.HasVerifiedPresentationAliases(parentPackage) ? parentIndex : null;
        if (unchanged && verifiedParent is not null)
            return (true, verifiedParent.PresentationAliases);
        if (parent is not null && verifiedParent is null)
            return (null, null);

        var names = entries.Select(entry => entry.FullName).ToHashSet(StringComparer.Ordinal);
        var partsToRead = mappingParts;
        Func<Func<string, Stream>, Dictionary<string, string>> build = open => OcsPresentationNames.Build(names, open, ct);
        if (parent is not null && verifiedParent is not null)
        {
            var parentNames = parent.Keys.ToHashSet(StringComparer.Ordinal);
            var parentAliases = verifiedParent.ToPresentationAliasDictionary();
            if (CanUseUnchangedStructureFastPath(parentNames))
            {
                partsToRead = mappingParts.Where(entry => OcsPresentationNames.IsSlideOrLayoutPart(entry.FullName) &&
                    !HasMatchingDigest(entry)).ToArray();
                var changedPaths = partsToRead.Select(entry => entry.FullName).ToHashSet(StringComparer.Ordinal);
                build = open => OcsPresentationNames.UpdateForUnchangedStructure(
                    names, parentNames, parentAliases, changedPaths, open, ct);
            }
            else
            {
                var verifiedCreationIds = new Dictionary<string, uint>(StringComparer.Ordinal);
                foreach (var entry in mappingParts)
                {
                    if (HasMatchingDigest(entry) &&
                        OcsPresentationNames.TryParseWireIds(entry.FullName, parentAliases, out _, out uint creationId))
                        verifiedCreationIds.Add(entry.FullName, creationId);
                }
                partsToRead = mappingParts.Where(entry => !verifiedCreationIds.ContainsKey(entry.FullName)).ToArray();
                build = open => OcsPresentationNames.Build(names, open, ct,
                    path => verifiedCreationIds.TryGetValue(path, out uint id) ? id : null);
            }
        }

        // The alias parser reads XML synchronously. Load only the bounded
        // mapping payloads asynchronously before giving it in-memory streams.
        if (partsToRead.Length != 0 && content is ChunkMapStream chunks)
            chunks.PlanBatchReads(partsToRead.Select(entry => (PayloadOffset(entry), entry.CompressedSize)).ToArray());
        var parts = new Dictionary<string, (byte[] Bytes, ushort Method)>(partsToRead.Length, StringComparer.Ordinal);
        foreach (var entry in partsToRead)
        {
            ct.ThrowIfCancellationRequested();
            var bytes = new byte[(int)entry.CompressedSize];
            await ReadExactAtAsync(content, PayloadOffset(entry), bytes, ct);
            parts.Add(entry.FullName, (bytes, entry.CompressionMethod));
        }

        try
        {
            var aliases = build(Open);
            if (aliases.Any(alias => alias.Key.Length > MaxCollaborationPartName ||
                alias.Value.Length > MaxCollaborationPartName))
                return (false, null);
            return (true, aliases.OrderBy(alias => alias.Key, StringComparer.Ordinal)
                .Select(alias => new ValidatedPresentationAlias(alias.Key, alias.Value)).ToImmutableArray());
        }
        catch (InvalidDataException)
        {
            // A valid Office file can lack the creation IDs needed for OCS.
            return (false, null);
        }

        bool HasMatchingDigest(ValidatedZipEntry entry) =>
            parent is not null && parent.TryGetValue(entry.FullName, out var previous) &&
            previous.UncompressedSha256 == entry.UncompressedSha256;

        bool CanUseUnchangedStructureFastPath(IReadOnlySet<string> parentNames) =>
            mappingParts.All(entry => !OcsPresentationNames.IsStructuralMappingPart(entry.FullName) ||
                HasMatchingDigest(entry)) &&
            parentNames.All(name => !(OcsPresentationNames.IsStructuralMappingPart(name) ||
                OcsPresentationNames.IsNamingPart(name)) || names.Contains(name)) &&
            names.All(name => (!OcsPresentationNames.IsNamingPart(name) || parentNames.Contains(name)) &&
                (!OcsPresentationNames.TryGetSource(name, out string source) ||
                    !OcsPresentationNames.IsNamingPart(source) || names.Contains(source)));

        Stream Open(string name)
        {
            if (!parts.TryGetValue(name, out var part))
                throw new InvalidDataException($"Missing or unsupported PowerPoint metadata '{name}'.");
            return ExpandZipPayload(new MemoryStream(part.Bytes, writable: false), part.Method);
        }

        static long PayloadOffset(ValidatedZipEntry entry) => entry.LocalHeaderOffset + entry.LocalHeaderLength;
    }

    internal static async ValueTask<(long CdOffset, long CdSize, int EntryCount, bool Zip64)> ReadCentralDirectoryBoundsAsync(
        Stream content, long totalLength, long maxExpandedBytes, CancellationToken ct)
    {
        // Most Office archives have no comment. A fixed 64 KiB probe would
        // fetch the last media chunk even when the directory is a separate leaf.
        int maxTail = (int)Math.Min(totalLength, ushort.MaxValue + 22);
        int tailLength = Math.Min(42, maxTail);
        long tailStart;
        byte[] tail;
        int eocdInTail;
        while (true)
        {
            tailStart = totalLength - tailLength;
            tail = new byte[tailLength];
            await ReadExactAtAsync(content, tailStart, tail, ct);
            eocdInTail = FindEnd(tail);
            if (eocdInTail >= 0) break;
            if (tailLength == maxTail)
                throw new InvalidDataException("End of Central Directory record could not be found.");
            // Search the rest of the tail leaf before crossing into earlier chunks.
            int lastLeaf = content is ChunkMapStream map ? map.ChunkMap.Slices[^1].Length : maxTail;
            tailLength = lastLeaf > tailLength ? Math.Min(lastLeaf, maxTail) : maxTail;
        }
        long eocdOffset = tailStart + eocdInTail;
        ushort diskNumber = BinaryPrimitives.ReadUInt16LittleEndian(tail.AsSpan(eocdInTail + 4));
        ushort cdDiskNumber = BinaryPrimitives.ReadUInt16LittleEndian(tail.AsSpan(eocdInTail + 6));
        ushort entriesOnDisk = BinaryPrimitives.ReadUInt16LittleEndian(tail.AsSpan(eocdInTail + 8));
        ushort totalEntries16 = BinaryPrimitives.ReadUInt16LittleEndian(tail.AsSpan(eocdInTail + 10));
        uint cdSize32 = BinaryPrimitives.ReadUInt32LittleEndian(tail.AsSpan(eocdInTail + 12));
        uint cdOffset32 = BinaryPrimitives.ReadUInt32LittleEndian(tail.AsSpan(eocdInTail + 16));

        bool hasZip64Locator = false;
        long zip64EocdOffset = -1;
        if (eocdOffset >= 20)
        {
            byte[] locatorBytes;
            int locatorIdx;
            if (eocdInTail >= 20)
            {
                locatorBytes = tail;
                locatorIdx = eocdInTail - 20;
            }
            else
            {
                locatorBytes = new byte[20];
                await ReadExactAtAsync(content, eocdOffset - 20, locatorBytes, ct);
                locatorIdx = 0;
            }
            if (BinaryPrimitives.ReadUInt32LittleEndian(locatorBytes.AsSpan(locatorIdx)) == Zip64LocatorSignature)
            {
                hasZip64Locator = true;
                uint zip64Disk = BinaryPrimitives.ReadUInt32LittleEndian(locatorBytes.AsSpan(locatorIdx + 4));
                zip64EocdOffset = checked((long)BinaryPrimitives.ReadUInt64LittleEndian(locatorBytes.AsSpan(locatorIdx + 8)));
                uint totalDisks = BinaryPrimitives.ReadUInt32LittleEndian(locatorBytes.AsSpan(locatorIdx + 16));
                if (zip64Disk != 0 || totalDisks != 1 || zip64EocdOffset < 0 || zip64EocdOffset > eocdOffset - 20 - 56)
                    throw new InvalidDataException("Invalid or multi-disk ZIP64 archive.");
            }
        }

        long entryCount = totalEntries16;
        long cdSize = cdSize32;
        long cdOffset = cdOffset32;
        long cdLimit = eocdOffset;

        if (hasZip64Locator)
        {
            var z64 = new byte[56];
            await ReadExactAtAsync(content, zip64EocdOffset, z64, ct);
            if (BinaryPrimitives.ReadUInt32LittleEndian(z64) != Zip64EocdSignature)
                throw new InvalidDataException("Invalid ZIP64 End of Central Directory signature.");
            ulong recordSize = BinaryPrimitives.ReadUInt64LittleEndian(z64.AsSpan(4));
            uint zDisk = BinaryPrimitives.ReadUInt32LittleEndian(z64.AsSpan(16));
            uint zCdDisk = BinaryPrimitives.ReadUInt32LittleEndian(z64.AsSpan(20));
            ulong zEntriesDisk = BinaryPrimitives.ReadUInt64LittleEndian(z64.AsSpan(24));
            ulong zEntriesTotal = BinaryPrimitives.ReadUInt64LittleEndian(z64.AsSpan(32));
            ulong zCdSize = BinaryPrimitives.ReadUInt64LittleEndian(z64.AsSpan(40));
            ulong zCdOffset = BinaryPrimitives.ReadUInt64LittleEndian(z64.AsSpan(48));
            if (recordSize < 44 || recordSize != (ulong)(eocdOffset - 20 - zip64EocdOffset - 12) ||
                diskNumber != 0 || cdDiskNumber != 0 || zDisk != 0 || zCdDisk != 0 ||
                zEntriesDisk != zEntriesTotal || zEntriesTotal > MaxZipEntries ||
                zCdSize > (ulong)totalLength || zCdOffset > (ulong)totalLength ||
                entriesOnDisk != ushort.MaxValue && entriesOnDisk != zEntriesDisk ||
                totalEntries16 != ushort.MaxValue && totalEntries16 != zEntriesTotal ||
                cdSize32 != uint.MaxValue && cdSize32 != zCdSize ||
                cdOffset32 != uint.MaxValue && cdOffset32 != zCdOffset)
                throw new InvalidDataException("Inconsistent ZIP64 archive layout.");
            entryCount = (long)zEntriesTotal;
            cdSize = (long)zCdSize;
            cdOffset = (long)zCdOffset;
            cdLimit = zip64EocdOffset;
        }
        else
        {
            if (diskNumber != 0 || cdDiskNumber != 0 || entriesOnDisk != totalEntries16 ||
                totalEntries16 == ushort.MaxValue || cdSize32 == uint.MaxValue || cdOffset32 == uint.MaxValue)
                throw new InvalidDataException("A single-disk ZIP archive is required.");
        }

        if (cdOffset < 0 || cdSize < 0 || cdSize > int.MaxValue || cdSize > maxExpandedBytes ||
            cdOffset > cdLimit || cdSize != cdLimit - cdOffset || entryCount > cdSize / 46)
            throw new InvalidDataException("ZIP Central Directory bounds are invalid.");

        return (cdOffset, cdSize, checked((int)entryCount), hasZip64Locator);
    }

    internal static List<CdEntry> ParseCentralDirectory(byte[] cd, int expectedCount, long cdOffset, long maxExpandedBytes,
        out bool zip64Offsets)
    {
        zip64Offsets = false;
        var entries = new List<CdEntry>(expectedCount);
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var encoding = new UTF8Encoding(false, throwOnInvalidBytes: true);
        int pos = 0;
        for (int i = 0; i < expectedCount; i++)
        {
            if (pos > cd.Length - 46 || BinaryPrimitives.ReadUInt32LittleEndian(cd.AsSpan(pos)) != CentralDirectorySignature)
                throw new InvalidDataException("Invalid ZIP Central Directory entry.");
            ushort flags = BinaryPrimitives.ReadUInt16LittleEndian(cd.AsSpan(pos + 8));
            ushort method = BinaryPrimitives.ReadUInt16LittleEndian(cd.AsSpan(pos + 10));
            uint crc32 = BinaryPrimitives.ReadUInt32LittleEndian(cd.AsSpan(pos + 16));
            long compSize = BinaryPrimitives.ReadUInt32LittleEndian(cd.AsSpan(pos + 20));
            long uncompSize = BinaryPrimitives.ReadUInt32LittleEndian(cd.AsSpan(pos + 24));
            int nameLen = BinaryPrimitives.ReadUInt16LittleEndian(cd.AsSpan(pos + 28));
            int extraLen = BinaryPrimitives.ReadUInt16LittleEndian(cd.AsSpan(pos + 30));
            int commentLen = BinaryPrimitives.ReadUInt16LittleEndian(cd.AsSpan(pos + 32));
            int diskStart = BinaryPrimitives.ReadUInt16LittleEndian(cd.AsSpan(pos + 34));
            long localOffset = BinaryPrimitives.ReadUInt32LittleEndian(cd.AsSpan(pos + 42));
            zip64Offsets |= localOffset == uint.MaxValue;

            if ((flags & ~0x080E) != 0)
                throw new InvalidDataException("Encrypted or unsupported ZIP entry flags.");
            if (method is not (0 or 8))
                throw new InvalidDataException($"Unsupported ZIP compression method {method}.");

            int recordLen = 46 + nameLen + extraLen + commentLen;
            if (recordLen > cd.Length - pos)
                throw new InvalidDataException("ZIP Central Directory entry extends past the directory.");

            var rawName = cd.AsSpan(pos + 46, nameLen).ToArray();
            var fullName = encoding.GetString(rawName);
            if (nameLen == 0 || fullName.Contains('\0') || !names.Add(fullName))
                throw new InvalidDataException("The ZIP archive contains an invalid or duplicate part name.");
            bool usesZip64 = uncompSize == uint.MaxValue || compSize == uint.MaxValue;
            if (uncompSize == uint.MaxValue || compSize == uint.MaxValue || localOffset == uint.MaxValue || diskStart == ushort.MaxValue)
            {
                ParseZip64Extra(cd.AsSpan(pos + 46 + nameLen, extraLen), ref uncompSize, ref compSize, ref localOffset, ref diskStart);
            }
            if (diskStart != 0 || compSize < 0 || compSize > cdOffset || uncompSize < 0 ||
                method == 0 && compSize != uncompSize || localOffset < 0 || localOffset >= cdOffset)
                throw new InvalidDataException("ZIP Central Directory entry has invalid offsets or sizes.");
            if (uncompSize > maxExpandedBytes)
                throw new StorageQuotaExceededException("expanded package bytes", uncompSize, maxExpandedBytes);

            entries.Add(new CdEntry(fullName, rawName, method, flags, crc32, compSize, uncompSize, localOffset, usesZip64, pos, recordLen));
            pos += recordLen;
        }
        if (pos != cd.Length)
            throw new InvalidDataException("ZIP Central Directory contains trailing data.");
        return entries;
    }

    internal static void ParseZip64Extra(ReadOnlySpan<byte> extra, ref long uncompSize, ref long compSize,
        ref long localOffset, ref int diskStart)
    {
        int pos = 0;
        while (pos <= extra.Length - 4)
        {
            ushort id = BinaryPrimitives.ReadUInt16LittleEndian(extra[pos..]);
            ushort size = BinaryPrimitives.ReadUInt16LittleEndian(extra[(pos + 2)..]);
            pos += 4;
            if (size > extra.Length - pos)
                throw new InvalidDataException("Malformed ZIP extra field.");
            if (id == 0x0001)
            {
                var field = extra.Slice(pos, size);
                int f = 0;
                if (uncompSize == uint.MaxValue)
                {
                    if (f + 8 > field.Length) throw new InvalidDataException("Truncated ZIP64 uncompressed size.");
                    uncompSize = checked((long)BinaryPrimitives.ReadUInt64LittleEndian(field[f..]));
                    f += 8;
                }
                if (compSize == uint.MaxValue)
                {
                    if (f + 8 > field.Length) throw new InvalidDataException("Truncated ZIP64 compressed size.");
                    compSize = checked((long)BinaryPrimitives.ReadUInt64LittleEndian(field[f..]));
                    f += 8;
                }
                if (localOffset == uint.MaxValue)
                {
                    if (f + 8 > field.Length) throw new InvalidDataException("Truncated ZIP64 local offset.");
                    localOffset = checked((long)BinaryPrimitives.ReadUInt64LittleEndian(field[f..]));
                    f += 8;
                }
                if (diskStart == ushort.MaxValue)
                {
                    if (f + 4 > field.Length) throw new InvalidDataException("Truncated ZIP64 disk start.");
                    diskStart = checked((int)BinaryPrimitives.ReadUInt32LittleEndian(field[f..]));
                }
                return;
            }
            pos += size;
        }
        throw new InvalidDataException("Missing ZIP64 extra field for sentinel entry values.");
    }

    internal static async ValueTask<int> ValidateDataDescriptorAsync(Stream content, long descriptorStart,
        long nextBoundary, CdEntry entry, CancellationToken ct)
    {
        long available = nextBoundary - descriptorStart;
        if (available < 12)
            throw new InvalidDataException("ZIP data descriptor is truncated or overlaps the next record.");
        int probeLen = (int)Math.Min(available, 24);
        var buf = new byte[probeLen];
        await ReadExactAtAsync(content, descriptorStart, buf, ct);

        // Descriptors may omit the signature. An unsigned descriptor's CRC
        // can itself equal the signature, so match the whole tuple.
        if (BinaryPrimitives.ReadUInt32LittleEndian(buf) == DataDescriptorSignature)
        {
            int signedLength = Match(buf.AsSpan(4));
            if (signedLength > 0) return 4 + signedLength;
        }
        int length = Match(buf);
        if (length > 0) return length;
        throw new InvalidDataException("ZIP data descriptor disagrees with the central directory.");

        int Match(ReadOnlySpan<byte> bytes)
        {
            if (bytes.Length < 12 || BinaryPrimitives.ReadUInt32LittleEndian(bytes) != entry.Crc32) return 0;
            if (!entry.UsesZip64 &&
                BinaryPrimitives.ReadUInt32LittleEndian(bytes[4..]) == entry.CompressedSize &&
                BinaryPrimitives.ReadUInt32LittleEndian(bytes[8..]) == entry.UncompressedSize) return 12;
            // Some writers use 64-bit descriptors even when sizes fit in 32 bits.
            if (bytes.Length >= 20 &&
                BinaryPrimitives.ReadUInt64LittleEndian(bytes[4..]) == (ulong)entry.CompressedSize &&
                BinaryPrimitives.ReadUInt64LittleEndian(bytes[12..]) == (ulong)entry.UncompressedSize) return 20;
            return 0;
        }
    }

    private static async ValueTask<(long UncompressedBytes, string Sha256, ValidatedImageInfo? Image)> InflateAndVerifyEntryAsync(
        Stream content, long payloadOffset, CdEntry entry, long maxExpandedBytes, long alreadyExpanded,
        byte[] buffer, Crc32 crc, OcsBlobHash? collaborationHash, CancellationToken ct)
    {
        using var subStream = new BoundedSubStream(content, payloadOffset, entry.CompressedSize,
            requireDeflateEnd: entry.CompressionMethod == 8, collaborationHash: collaborationHash);
        using Stream reader = entry.CompressionMethod == 8
            ? new DeflateStream(subStream, CompressionMode.Decompress, leaveOpen: true)
            : subStream;
        using var sha = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);

        byte[]? picture = null;
        crc.Reset();
        long inflated = 0;
        try
        {
            while (true)
            {
                int read = await reader.ReadAsync(buffer.AsMemory(), ct);
                if (read == 0) break;
                long next = checked(inflated + read);
                StorageLimits.Check("expanded package bytes", checked(alreadyExpanded + next), maxExpandedBytes);
                if (next > entry.UncompressedSize)
                    throw new InvalidDataException("ZIP entry expanded past its declared uncompressed size.");

                var span = buffer.AsSpan(0, read);
                crc.Append(span);
                sha.AppendData(span);
                // Inspect by signature. OPC picture parts need not have an image extension.
                if (inflated == 0 && span[0] is 0x89 or 0xFF && entry.UncompressedSize <= OfficeImageMetadata.MaxBytes)
                    picture = ArrayPool<byte>.Shared.Rent((int)entry.UncompressedSize);
                if (picture is not null)
                    span.CopyTo(picture.AsSpan((int)inflated));
                inflated = next;
            }

            // DeflateStream returns unused input to a seekable source. Desktop
            // Office pads some compressed document properties with zero bytes.
            subStream.SkipHashedPadding();
            while (subStream.Position < subStream.Length)
            {
                int read = await subStream.ReadAsync(buffer.AsMemory(), ct);
                if (read == 0 || buffer.AsSpan(0, read).ContainsAnyExcept((byte)0))
                    throw new InvalidDataException("Invalid padding after a compressed ZIP entry.");
            }
            if (inflated != entry.UncompressedSize)
                throw new InvalidDataException("ZIP entry expanded size disagrees with its header.");
            if (crc.GetCurrentHashAsUInt32() != entry.Crc32)
                throw new InvalidDataException("ZIP entry CRC-32 checksum is invalid.");

            var imageInfo = picture is null ? null : OfficeImageMetadata.Inspect(picture.AsSpan(0, (int)inflated));
            return (inflated, Convert.ToHexStringLower(sha.GetHashAndReset()), imageInfo);
        }
        finally
        {
            if (picture is not null)
                ArrayPool<byte>.Shared.Return(picture, clearArray: true);
        }
    }

    private static async ValueTask<(ValidatedMacroPackage? Package, string? Scope)> ValidateOfficeMetadataAsync(
        Stream content, List<ValidatedZipEntry> entries, OfficeDocumentFormat? requiredFormat,
        Dictionary<string, ValidatedZipEntry>? parent, string? previousMacroScope, long maxExpandedBytes,
        CancellationToken cancellationToken)
    {
        var byName = entries.ToDictionary(entry => entry.FullName, StringComparer.OrdinalIgnoreCase);
        var typesEntry = byName[ExcelWorkbookPart.ContentTypes];
        bool hasVbaPaths = byName.Keys.Any(MacroPackageValidation.IsVba);
        var rootEntry = byName.GetValueOrDefault(ExcelWorkbookPart.RootRelationships);
        var key = new MetadataKey(typesEntry.UncompressedSha256, rootEntry?.UncompressedSha256,
            rootEntry is null ? requiredFormat?.MainPart : null);
        bool cacheable = rootEntry is not null || requiredFormat is not null;
        StandardMetadata? cached = null;
        if (cacheable && !hasVbaPaths && requiredFormat?.MacroEnabled != true)
            lock (MetadataCacheLock) cached = MetadataCache.GetValueOrDefault(key);

        try
        {
            var reusableManifest = Reuse(typesEntry)?.MacroContentTypes;
            var contentTypes = reusableManifest is { } summary ? new MacroPackageValidation.ContentTypes(summary) : null;
            string part;
            OfficeDocumentFormat? format;
            if (cached is not null)
            {
                part = cached.MainPart;
                format = cached.Format;
            }
            else
            {
                if (rootEntry is not null)
                {
                    if (Reuse(rootEntry)?.MacroOfficeDocumentTarget is { } target)
                        part = target;
                    else
                    {
                        using var relationships = OpenPart(ExcelWorkbookPart.RootRelationships);
                        part = await ExcelWorkbookPart.ReadOfficeDocumentTargetAsync(relationships, cancellationToken);
                    }
                }
                else
                {
                    // Older standard packages can lack the package relationship.
                    var conventional = new[] { "word/document.xml", "xl/workbook.xml", "ppt/presentation.xml" };
                    var candidates = conventional.Where(byName.ContainsKey).ToArray();
                    part = requiredFormat?.MainPart ?? (candidates.Length == 1 ? candidates[0] :
                        throw new InvalidDataException("Missing or ambiguous Office main part."));
                }

                bool hasMacroMain;
                bool hasVba;
                string? type;
                if (contentTypes is null)
                {
                    using var manifest = OpenPart(ExcelWorkbookPart.ContentTypes);
                    (type, hasMacroMain, hasVba) = await ExcelWorkbookPart.ReadContentTypeAsync(manifest, part, cancellationToken);
                }
                else
                {
                    type = contentTypes.GetPartType(part);
                    hasMacroMain = reusableManifest!.Value.Any(declaration =>
                        OfficeDocumentFormat.ForMainContentType(declaration.Type)?.MacroEnabled == true);
                    hasVba = reusableManifest.Value.Any(declaration => MacroPackageValidation.IsVba(declaration.Type));
                }

                format = OfficeDocumentFormat.ForMainContentType(type);
                if (format?.MacroEnabled == false && (hasMacroMain || hasVba || hasVbaPaths))
                    throw new InvalidDataException("The macro-free package contains macro-enabled content.");
            }

            if (format is null || requiredFormat is not null && format != requiredFormat ||
                format.MacroEnabled && rootEntry is null || !byName.TryGetValue(part, out var mainEntry))
                throw new InvalidDataException(FormatMismatch);

            if (format.MacroEnabled)
            {
                contentTypes ??= await MacroPackageValidation.ReadContentTypesAsync(OpenPart, cancellationToken);
                var main = Reuse(mainEntry)?.MacroMain;
                if (main?.Extension != format.Extension)
                    main = new(format.Extension, await ValidateMainXmlAsync(part, format));
                var metadata = new MacroPackageValidation.RelationshipMetadata(previousMacroScope,
                    name => Reuse(byName[name])?.MacroRelationships, retain: true);
                var graph = await MacroPackageValidation.ReadGraphAsync(byName.Keys, OpenPart, cancellationToken,
                    contentTypes: contentTypes, metadata: metadata);
                var envelope = MacroPackageValidation.ComputeEnvelope(format, mainEntry.FullName, graph,
                    path => byName[path].UncompressedSha256);
                var retainedTypes = reusableManifest ?? contentTypes.Summarize();
                for (int i = 0; i < entries.Count; i++)
                {
                    var entry = entries[i];
                    var types = entry == typesEntry ? retainedTypes : null;
                    var target = entry == rootEntry && part.Length <= ValidatedZipIndex.MacroOfficeDocumentTargetLimit ? part : null;
                    var relationships = metadata.Parts.GetValueOrDefault(entry.FullName);
                    var mainMetadata = entry == mainEntry ? main : null;
                    if (types is not null || target is not null || relationships is not null ||
                        mainMetadata is not null || entry.HasMacroMetadata)
                    {
                        entries[i] = entry with
                        {
                            MacroContentTypes = types,
                            MacroOfficeDocumentTarget = target,
                            MacroRelationships = relationships,
                            MacroMain = mainMetadata,
                        };
                    }
                }
                return (envelope, metadata.Scope);
            }

            if (cached?.MainDigest != mainEntry.UncompressedSha256)
                await ValidateMainXmlAsync(part, format);

            // A reused ZIP record can come from a different package format.
            if (previousMacroScope is not null)
            {
                for (int i = 0; i < entries.Count; i++)
                    entries[i] = entries[i].WithoutMacroMetadata();
            }

            if (cacheable && cached?.MainDigest != mainEntry.UncompressedSha256)
            {
                lock (MetadataCacheLock)
                {
                    if (!MetadataCache.ContainsKey(key))
                    {
                        if (MetadataCache.Count == StandardMetadataCacheSize) MetadataCache.Remove(MetadataCacheOrder.Dequeue());
                        MetadataCacheOrder.Enqueue(key);
                    }
                    MetadataCache[key] = new(part, format, mainEntry.UncompressedSha256);
                }
            }
            return (null, null);
        }
        catch (XmlException error)
        {
            throw new InvalidDataException("The Office package contains invalid XML metadata.", error);
        }

        // Entries reach this point after their full record slices matched or
        // after their local header, payload, checksum and digest were verified.
        ValidatedZipEntry? Reuse(ValidatedZipEntry entry) =>
            previousMacroScope is not null && parent!.TryGetValue(entry.FullName, out var previous) &&
            previous.UncompressedSha256 == entry.UncompressedSha256 ? previous : null;

        async ValueTask<ImmutableArray<string>?> ValidateMainXmlAsync(string mainPartName, OfficeDocumentFormat docFormat)
        {
            using var main = OpenPart(mainPartName);
            if (await main.MoveToContentAsync() != XmlNodeType.Element || !docFormat.IsMainRoot(main.LocalName, main.NamespaceURI))
                throw new InvalidDataException("The Office main part has an unexpected XML root.");
            if (!docFormat.MacroEnabled && mainPartName == docFormat.MainPart) return null;

            HashSet<string>? ids = docFormat.MacroEnabled ? new(StringComparer.Ordinal) : null;
            int idBudget = ValidatedZipIndex.MacroMainIdBudget;
            do
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (main.Depth > 128) throw new InvalidDataException("The main part XML exceeds the nesting limit.");
                if (ids is null || main.NodeType != XmlNodeType.Element) continue;
                while (main.MoveToNextAttribute())
                {
                    var id = main.Value.AsSpan().Trim();
                    if (!MacroPackageValidation.IsNumericRelationshipId(id) ||
                        ids.GetAlternateLookup<ReadOnlySpan<char>>().Contains(id))
                        continue;
                    idBudget -= 16 + id.Length;
                    if (idBudget < 0)
                    {
                        ids = null;
                        break;
                    }
                    ids.Add(id.ToString());
                }
                main.MoveToElement();
            }
            while (await main.ReadAsync());
            return ids is null ? null : [.. ids.Order(StringComparer.Ordinal)];
        }

        XmlReader OpenPart(string name)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!byName.TryGetValue(name, out var match))
                throw new InvalidDataException($"The Office package is missing '{name}'.");

            Stream source = new BoundedSubStream(content, match.LocalHeaderOffset + match.LocalHeaderLength, match.CompressedSize);
            Stream stream = ExpandZipPayload(source, match.CompressionMethod);
            return XmlReader.Create(stream, new XmlReaderSettings
            {
                Async = true,
                CloseInput = true,
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = maxExpandedBytes,
            });
        }
    }

    private static Stream ExpandZipPayload(Stream source, ushort compressionMethod) =>
        compressionMethod == 8 ? new DeflateStream(source, CompressionMode.Decompress) : source;

    internal static int FindEnd(ReadOnlySpan<byte> tail)
    {
        int min = Math.Max(0, tail.Length - 22 - ushort.MaxValue);
        for (int i = tail.Length - 22; i >= min; i--)
            if (BinaryPrimitives.ReadUInt32LittleEndian(tail[i..]) == EocdSignature &&
                BinaryPrimitives.ReadUInt16LittleEndian(tail[(i + 20)..]) == tail.Length - i - 22)
                return i;
        return -1;
    }

    private static async ValueTask ReadExactAtAsync(Stream stream, long offset, byte[] buffer, CancellationToken ct)
    {
        stream.Position = offset;
        int total = 0;
        while (total < buffer.Length)
        {
            int read = await stream.ReadAsync(buffer.AsMemory(total), ct);
            if (read == 0)
                throw new InvalidDataException("Unexpected end of ZIP archive.");
            total += read;
        }
    }

    internal sealed class BoundedSubStream(Stream source, long start, long length, bool requireDeflateEnd = false,
        OcsBlobHash? collaborationHash = null) : Stream
    {
        private long _position;
        private long _hashedLength;
        private long _lastNonZeroEnd;
        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => length;
        public override long Position
        {
            get => _position;
            set
            {
                if (value < 0 || value > length) throw new ArgumentOutOfRangeException(nameof(value));
                _position = value;
            }
        }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => Position = origin switch
        {
            SeekOrigin.Begin => offset,
            SeekOrigin.Current => checked(_position + offset),
            SeekOrigin.End => checked(length + offset),
            _ => throw new ArgumentOutOfRangeException(nameof(origin)),
        };
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        private int ReadSize(int requested)
        {
            long remaining = length - _position;
            // Never signal a successful EOF to the inflater before it sees
            // a final block, even if it already produced every expected byte.
            if (requireDeflateEnd && remaining == 0 && requested > 0)
                throw new InvalidDataException("Truncated DEFLATE payload.");
            return (int)Math.Min(requested, remaining);
        }

        internal void SkipHashedPadding()
        {
            if (_position >= _hashedLength) return;
            // The inflater rewound into bytes already read. Validate that
            // portion of the padding from the observed bytes before advancing.
            if (_lastNonZeroEnd > _position)
                throw new InvalidDataException("Invalid padding after a compressed ZIP entry.");
            _position = _hashedLength;
        }

        private void HashRead(ReadOnlySpan<byte> bytes, OcsBlobHash hash)
        {
            if (_position <= _hashedLength) return;
            var unread = bytes[^(int)(_position - _hashedLength)..];
            hash.Append(unread);
            int lastNonZero = unread.LastIndexOfAnyExcept((byte)0);
            if (lastNonZero >= 0)
                _lastNonZeroEnd = _hashedLength + lastNonZero + 1;
            _hashedLength = _position;
        }

        public override int Read(byte[] buffer, int offset, int count)
        {
            ValidateBufferArguments(buffer, offset, count);
            int toRead = ReadSize(count);
            if (toRead == 0) return 0;
            source.Position = start + _position;
            int read = source.Read(buffer, offset, toRead);
            _position += read;
            if (collaborationHash is not null)
                HashRead(buffer.AsSpan(offset, read), collaborationHash);
            return read;
        }

        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
            ReadAsync(buffer.AsMemory(offset, count), cancellationToken).AsTask();

        public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int toRead = ReadSize(buffer.Length);
            if (toRead == 0) return 0;
            source.Position = start + _position;
            int read = await source.ReadAsync(buffer[..toRead], cancellationToken);
            _position += read;
            if (collaborationHash is not null)
                HashRead(buffer.Span[..read], collaborationHash);
            return read;
        }
    }
}
