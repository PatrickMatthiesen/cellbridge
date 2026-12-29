using System.Collections.Immutable;
using CellBridge.FssHttpB;

namespace CellBridge.Storage.Abstractions;

/// <summary>One contiguous leaf chunk of a resolved FSSHTTPD file graph.</summary>
public readonly record struct FileChunkSlice(
    long StartOffset,
    int Length,
    ContentHandle ElementHandle,
    int OffsetInElement,
    string DataSha256,
    ExtendedId DataObjectId,
    ExtendedId DataGroupElement,
    ExtendedId? LeafNodeObjectId = null,
    ExtendedId? LeafNodeGroupElement = null)
{
    // The resolved inline leaf and data are the only declarations in this group.
    internal bool CanReuseObjectGroup { get; init; }
}

/// <summary>
/// Ordered chunk offset table derived purely from resolved FSSHTTPD graph metadata
/// without reading leaf payloads from the content store.
/// </summary>
public sealed class FileChunkMap
{
    public FileChunkMap(long totalLength, ImmutableArray<FileChunkSlice> slices)
    {
        if (totalLength < 0) throw new ArgumentOutOfRangeException(nameof(totalLength));
        if (slices.IsDefault) throw new ArgumentException("Slices cannot be default.", nameof(slices));
        var handles = new Dictionary<string, ContentHandle>(StringComparer.Ordinal);
        long cursor = 0;
        foreach (var slice in slices)
        {
            if (slice.StartOffset != cursor || slice.Length <= 0 || slice.OffsetInElement < 0 ||
                slice.ElementHandle?.Key is null || !DocumentPackage.IsValidSha256(slice.DataSha256) ||
                !DocumentPackage.IsValidSha256(slice.ElementHandle.Sha256) || slice.OffsetInElement + (long)slice.Length > slice.ElementHandle.Length)
                throw new StorageCorruptionException("Invalid file chunk offset table.");
            if (handles.TryAdd(slice.ElementHandle.Key, slice.ElementHandle))
            {
                if (slice.ElementHandle.Length > long.MaxValue - PhysicalBytes)
                    throw new StorageCorruptionException("The selected physical content length exceeds the supported range.");
                PhysicalBytes += slice.ElementHandle.Length;
                LargestElementBytes = Math.Max(LargestElementBytes, slice.ElementHandle.Length);
            }
            else if (handles[slice.ElementHandle.Key] != slice.ElementHandle)
                throw new StorageCorruptionException("Conflicting content handles share the same key.");
            cursor = checked(cursor + slice.Length);
        }
        if (cursor != totalLength)
            throw new StorageCorruptionException("File chunk offset table disagrees with total length.");
        TotalLength = totalLength;
        Slices = slices;
        PackageDigest = ChunkTreeDigest.Compute(slices.Select(s => (s.Length, s.DataSha256)));
    }

    public long TotalLength { get; }
    public ImmutableArray<FileChunkSlice> Slices { get; }
    public string PackageDigest { get; }
    internal long PhysicalBytes { get; }
    internal long LargestElementBytes { get; }

    public int FindSliceIndex(long fileOffset)
    {
        if (fileOffset < 0 || fileOffset >= TotalLength || Slices.IsEmpty)
            return -1;
        int low = 0, high = Slices.Length - 1;
        while (low <= high)
        {
            int mid = low + ((high - low) >> 1);
            var slice = Slices[mid];
            if (fileOffset < slice.StartOffset) high = mid - 1;
            else if (fileOffset >= slice.StartOffset + slice.Length) low = mid + 1;
            else return mid;
        }
        return -1;
    }

    // Compare the entire record without allocating a new slice array for each
    // unchanged ZIP entry. A matching prefix, or different chunking, is insufficient.
    internal bool MatchesCoveringSlices(long offset, long length, ImmutableArray<ValidatedChunkSlice> expected)
    {
        int index = FindSliceIndex(offset);
        if (index < 0 || expected.IsDefaultOrEmpty || expected.Length > Slices.Length - index) return false;
        int local = checked((int)(offset - Slices[index].StartOffset));
        foreach (var previous in expected)
        {
            var slice = Slices[index++];
            long take = Math.Min(length, slice.Length - local);
            if (take <= 0 || previous.OffsetInChunk != local || previous.Length != take || previous.ChunkKey != slice.DataSha256)
                return false;
            length -= take;
            local = 0;
        }
        return length == 0;
    }

    /// <summary>Returns the exact ordered chunk slices covering [fileOffset, fileOffset + length).</summary>
    public ImmutableArray<ValidatedChunkSlice> GetCoveringSlices(long fileOffset, long length)
    {
        if (fileOffset < 0 || length < 0 || fileOffset > TotalLength || length > TotalLength - fileOffset)
            throw new ArgumentOutOfRangeException(nameof(length), "Requested slice range is outside the file bounds.");
        if (length == 0)
            return [];

        var builder = ImmutableArray.CreateBuilder<ValidatedChunkSlice>();
        int index = FindSliceIndex(fileOffset);
        long pos = fileOffset;
        long remaining = length;
        while (remaining > 0)
        {
            if (index < 0 || index >= Slices.Length)
                throw new StorageCorruptionException("Chunk offset table has a gap.");
            var slice = Slices[index];
            int offsetInChunk = checked((int)(pos - slice.StartOffset));
            int available = slice.Length - offsetInChunk;
            int take = (int)Math.Min(remaining, available);
            builder.Add(new ValidatedChunkSlice(slice.DataSha256, offsetInChunk, take));
            pos += take;
            remaining -= take;
            index++;
        }
        return builder.ToImmutable();
    }
}
