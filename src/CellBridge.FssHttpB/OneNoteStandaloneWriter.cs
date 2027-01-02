using System.Buffers;
using System.Buffers.Binary;
using System.Security.Cryptography;
using static CellBridge.FssHttpB.GenericPartitionGraphSnapshot.DeferredBlobInfo;

namespace CellBridge.FssHttpB;

/// <summary>Exports the current rooted content of a OneNote cell graph as a standalone revision store.</summary>
public static partial class OneNoteStandaloneWriter
{
    internal const int DeferredBlobProbeSize = 32;
    private static readonly ExGuid DefaultContext = new(1, new("84DEFAB9-AAA3-4A0D-A3A8-520C77AC7073"));
    private static readonly ExGuid HistoryContext = new(1, new("7111497F-1B6B-4209-9491-C98B04CF4C5A"));

    private const uint SectionNode = 0x00060007, SectionMetadata = 0x00020031, TocContainer = 0x00020001;
    private const uint PageManifest = 0x00060037, PageMetadata = 0x00020030, ConflictPageMetadata = 0x00020038;
    private const uint VersionMetadata = 0x00020044, HistoryContent = 0x0006003C, HistoryMetadata = 0x00020046;
    private const uint VersionProxy = 0x0006003D;
    private const uint IsFileData = 0x00080000, IsReadOnly = 0x00100000;

    /// <summary>Writes an unencrypted .one section or .onetoc2 table of contents, according to <paramref name="store"/>.</summary>
    /// <remarks>Only the selected revisions and the objects and contexts reachable from their roots are exported.</remarks>
    /// <exception cref="NotSupportedException">The rooted graph uses a representation this writer cannot export.</exception>
    /// <exception cref="InvalidDataException">The rooted graph is malformed or the output exceeds 128 MiB.</exception>
    public static byte[] Write(OneNoteOnlineStore store) => Write(store, Guid.NewGuid());

    /// <summary>Writes a standalone revision store with repeatable bytes for a fixed snapshot and seed.</summary>
    /// <remarks>Use a different seed for each snapshot to give it a distinct file version.</remarks>
    public static byte[] Write(OneNoteOnlineStore store, Guid versionSeed) => Build(store, versionSeed).ToArray();

    /// <summary>Builds a standalone revision store that supports byte-range streaming.</summary>
    public static OneNoteStandaloneDocument Build(OneNoteOnlineStore store) => Build(store, Guid.NewGuid());

    /// <summary>Builds a standalone revision store with repeatable bytes for a fixed snapshot and seed.</summary>
    /// <remarks>Use a different seed for each snapshot to give it a distinct file version.</remarks>
    public static OneNoteStandaloneDocument Build(OneNoteOnlineStore store, Guid versionSeed)
    {
        ValidateStore(store);
        using var output = new RevisionStoreOutput(store.Kind == OneNoteOnlineKind.TableOfContents, versionSeed);
        return BuildCore(store, output, null, default);
    }

    /// <summary>Builds a standalone revision store with byte ranges backed by the supplied BLOB source.</summary>
    /// <remarks>Keep the seekable source open and reserve its cursor for this build and each subsequent document read.</remarks>
    public static ValueTask<OneNoteStandaloneDocument> BuildAsync(OneNoteOnlineStore store, Stream? deferredBlobSource,
        Guid versionSeed, CancellationToken cancellationToken = default) =>
        BuildAsync(store, deferredBlobSource, versionSeed, null, null, cancellationToken);

    internal static async ValueTask<OneNoteStandaloneDocument> BuildAsync(OneNoteOnlineStore store, Stream? deferredBlobSource,
        Guid versionSeed, IReadOnlyDictionary<ExGuid, int>? knownFileDataOffsets, Dictionary<ExGuid, int>? probedFileDataOffsets,
        CancellationToken cancellationToken = default)
    {
        ValidateStore(store);
        cancellationToken.ThrowIfCancellationRequested();
        using var output = new RevisionStoreOutput(store.Kind == OneNoteOnlineKind.TableOfContents, versionSeed, deferredBlobSource);
        var deferred = store.Graph.DeferredBlobs;
        if (deferred.Count == 0) return BuildCore(store, output, null, cancellationToken);
        if (deferredBlobSource is null)
            throw new InvalidOperationException("Standalone OneNote export requires a source for deferred BLOBs.");

        var payloads = await ReadDeferredPayloadsAsync(deferred, deferredBlobSource, knownFileDataOffsets,
            probedFileDataOffsets, cancellationToken).ConfigureAwait(false);
        var document = BuildCore(store, output, payloads, cancellationToken);
        await output.VerifyFileDataAsync(cancellationToken).ConfigureAwait(false);
        return document;
    }

    private static void ValidateStore(OneNoteOnlineStore store)
    {
        ArgumentNullException.ThrowIfNull(store);
        if (store.PendingCells.Count != 0)
            throw new InvalidDataException("The OneNote section is waiting for referenced child cells.");
    }

    private static OneNoteStandaloneDocument BuildCore(OneNoteOnlineStore store, RevisionStoreOutput output,
        Dictionary<ExGuid, FileContent?>? deferredPayloads, CancellationToken cancellationToken)
    {
        var root = store.DataCell;
        bool isToc = store.Kind == OneNoteOnlineKind.TableOfContents;
        CheckHeaderProperties(store, root);

        int remainingProperties = store.Graph.Limits.MaxObjectVisits;
        var pending = new Queue<CellId>();
        var queued = new HashSet<CellId>();
        Enqueue(root);
        while (pending.TryDequeue(out var cell))
        {
            cancellationToken.ThrowIfCancellationRequested();
            // This pass walks the rooted closure to select contexts, including
            // the history container. Old revisions and unreferenced objects do
            // not participate in the MS-ONESTORE 2.1.7 snapshot.
            var revision = ReadRevision(store.Graph, cell, cell.ShortId.Equals(root.ShortId), isToc, deferredPayloads,
                ref remainingProperties);
            foreach (var obj in revision.Objects)
                foreach (var reference in obj.Data.CellReferences)
                    if (!reference.LongId.IsNull) Enqueue(reference);

            output.AddRevision(cell, revision);
        }

        return output.Finish(store.Header, root.ShortId);

        void Enqueue(CellId cell)
        {
            if (isToc && !cell.Equals(root))
                throw new NotSupportedException("Standalone OneNote TOC objects cannot reference cells.");
            if (queued.Add(cell)) pending.Enqueue(cell);
        }
    }

    // Follow the directory order so a storage stream can batch the probes.
    private static async ValueTask<Dictionary<ExGuid, FileContent?>> ReadDeferredPayloadsAsync(
        IReadOnlyDictionary<ExGuid, GenericPartitionGraphSnapshot.DeferredBlobInfo> deferred, Stream source,
        IReadOnlyDictionary<ExGuid, int>? knownFileDataOffsets, Dictionary<ExGuid, int>? probedFileDataOffsets,
        CancellationToken cancellationToken)
    {
        var payloads = new Dictionary<ExGuid, FileContent?>(deferred.Count);
        byte[]? buffer = null;
        try
        {
            foreach (var info in deferred.Values)
            {
                cancellationToken.ThrowIfCancellationRequested();
                int effectiveOffset = info.FileDataOffset;
                if (effectiveOffset == UnknownFileDataOffset && knownFileDataOffsets is not null &&
                    knownFileDataOffsets.TryGetValue(info.Id, out int known))
                    effectiveOffset = known;
                if (effectiveOffset >= 0)
                {
                    if (effectiveOffset > info.PayloadLength)
                        throw new InvalidDataException("OneNote BLOB file data offset exceeds the envelope length.");
                    payloads.Add(info.Id, new(default, info.PayloadLength - effectiveOffset,
                        info.PayloadOffset + effectiveOffset, info, OffsetVerified: false));
                    continue;
                }
                if (effectiveOffset == NotFileDataOffset)
                {
                    payloads.Add(info.Id, null);
                    continue;
                }

                buffer ??= ArrayPool<byte>.Shared.Rent(DeferredBlobProbeSize);
                var prefix = buffer.AsMemory(0, Math.Min(DeferredBlobProbeSize, info.PayloadLength));
                source.Position = info.PayloadOffset;
                await source.ReadExactlyAsync(prefix, cancellationToken).ConfigureAwait(false);
                int resolvedOffset = ParseDeferredBlobFileDataOffset(prefix, info.PayloadLength);
                probedFileDataOffsets?.Add(info.Id, resolvedOffset);
                payloads.Add(info.Id, resolvedOffset != NotFileDataOffset
                    ? new(default, info.PayloadLength - resolvedOffset, info.PayloadOffset + resolvedOffset, info)
                    : null);
            }
        }
        catch (EndOfStreamException ex)
        {
            throw new InvalidDataException("Incomplete OneNote BLOB envelope.", ex);
        }
        finally
        {
            if (buffer is not null) ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
        }
        return payloads;
    }

    internal static int ParseDeferredBlobFileDataOffset(ReadOnlyMemory<byte> prefix, int payloadLength)
    {
        var reader = new BinaryReaderEx(prefix);
        var header = StreamObjectHeaderStart.Read(reader, required: false);
        if (header is not { Type: StreamObjectTypeHeaderStart.ObjectDataBLOB, Compound: 0 } ||
            reader.Position + (long)header.Length != payloadLength)
            throw new InvalidDataException("Invalid OneNote BLOB envelope.");

        // Only rooted file data requires the BLOB body to be a Binary Item.
        return Compact64bitInt.TryDecode(reader.RemainingSpan, out ulong length, out int compactLength) &&
            length == (ulong)(header.Length - compactLength)
            ? checked(reader.Position + compactLength)
            : NotFileDataOffset;
    }

    internal static void VerifyDeferredBlobFileDataOffset(ReadOnlyMemory<byte> prefix,
        GenericPartitionGraphSnapshot.DeferredBlobInfo envelope, long streamOffset, long length)
    {
        int resolvedOffset = ParseDeferredBlobFileDataOffset(prefix, envelope.PayloadLength);
        if (resolvedOffset != streamOffset - envelope.PayloadOffset || envelope.PayloadLength - resolvedOffset != length)
            throw new InvalidDataException("OneNote BLOB file data offset disagrees with its directory entry.");
    }

    private static void CheckHeaderProperties(OneNoteOnlineStore store, CellId root)
    {
        if (store.Header.FileId == Guid.Empty)
            throw new InvalidDataException("A standalone OneNote file requires a nonempty file identity.");

        // The online header cell maps to the offline file header, not to an object space.
        var header = store.Graph.Roots.Single(reference => !reference.Cell.Equals(root)).Cell;
        var data = store.Graph.ReadCurrentObjects(header).Single(partition => partition.Declaration.PartitionId == 1);
        var properties = new Dictionary<uint, ReadOnlyMemory<byte>>();
        int budget = store.Graph.Limits.MaxObjectVisits;
        OneNotePropertySet.Validate(data, header, DefaultContext, ref budget, properties);
        if (properties.Keys.Any(id => id is not (0x1C001D94 or 0x1C001D95 or 0x14001D99 or 0x14001D93)))
            throw new NotSupportedException("The OneNote header contains properties without a standalone header field.");
    }

    private static Revision ReadRevision(GenericPartitionGraphSnapshot graph, CellId cell, bool isRoot, bool isToc,
        Dictionary<ExGuid, FileContent?>? deferredPayloads, ref int remainingProperties)
    {
        var head = graph.GetCurrentRevision(cell);
        var roots = new SortedDictionary<uint, ExGuid>();
        for (var id = head; !id.IsNull;)
        {
            var revision = graph.ReadRevisionMetadata(id);
            foreach (var root in revision.Roots)
                roots.TryAdd(root.Root.Value, root.Object);
            id = revision.BaseRevision;
        }

        var metadata = new Dictionary<ExGuid, uint>();
        var data = new Dictionary<ExGuid, ObjectGroupObject>();
        var files = new Dictionary<ExGuid, ExGuid>();
        foreach (var partition in graph.ReadCurrentObjects(cell))
        {
            switch (partition.Declaration.PartitionId)
            {
                case 4: metadata.Add(partition.ObjectGuid, BinaryPrimitives.ReadUInt32LittleEndian(partition.Content)); break;
                case 1: data.Add(partition.ObjectGuid, partition); break;
                case 2: files.Add(partition.ObjectGuid, partition.Declaration.BlobReference!); break;
            }
        }
        CheckRootTypes(roots, metadata, cell.LongId, isRoot, isToc);

        var objects = new List<SnapshotObject>();
        var counts = new Dictionary<ExGuid, uint>();
        var pending = new Queue<ExGuid>();
        foreach (var root in roots.Values) AddReference(root);
        while (pending.TryDequeue(out var id))
        {
            uint jcid = metadata[id];
            // Desktop OneNote can reopen a section with an empty history container.
            // A linked prior page is a different representation. Do not silently drop it
            // or emit an unverified standalone version graph.
            if (jcid == VersionProxy)
                throw new NotSupportedException("Standalone OneNote export does not support linked prior page versions.");
            if ((jcid & 0xFFE00000) != 0 || (isToc && jcid != TocContainer))
                throw new NotSupportedException("Standalone OneNote export does not support this object class.");

            var obj = data[id];
            var file = (jcid & IsFileData) == 0 ? null :
                ReadFileData(obj, cell, graph, files[id], deferredPayloads, ref remainingProperties);
            objects.Add(new(jcid, obj, file));
            // The reference count counts citing objects, even when an object uses
            // the same target in multiple property slots (MS-ONESTORE 2.1.5).
            foreach (var reference in obj.ObjectReferences.Distinct())
                if (!reference.IsNull) AddReference(reference);
        }
        return new(head, roots, objects, counts);

        void AddReference(ExGuid id)
        {
            if (counts.TryGetValue(id, out uint count)) counts[id] = checked(count + 1);
            else
            {
                counts.Add(id, 1);
                pending.Enqueue(id);
            }
        }
    }

    private static FileData ReadFileData(ObjectGroupObject obj, CellId cell, GenericPartitionGraphSnapshot graph,
        ExGuid blobId, Dictionary<ExGuid, FileContent?>? deferredPayloads,
        ref int remainingProperties)
    {
        const uint fileGuid = 0x1C00343E, extension = 0x1C003424, validData = 0x0800343D, invalidData = 0x8800343D;
        var properties = new Dictionary<uint, ReadOnlyMemory<byte>>();
        OneNotePropertySet.Validate(obj, cell, DefaultContext, ref remainingProperties, properties);
        if (properties.ContainsKey(invalidData))
            throw new NotSupportedException("Standalone OneNote export requires a valid file data reference.");
        if (properties.Keys.Any(id => id is not (fileGuid or extension or validData)))
            throw new NotSupportedException("OneNote file data has properties without a standalone declaration field.");

        FileContent content;
        if (graph.DeferredBlobs.ContainsKey(blobId))
        {
            if (deferredPayloads is null)
                throw new InvalidOperationException("Standalone OneNote export requires a source for deferred BLOBs.");
            content = deferredPayloads[blobId] ??
                throw new InvalidDataException("The OneNote file data BLOB length does not match its payload.");
        }
        else
        {
            // The OneNote file-data BLOB body is a Binary Item.
            var blob = graph.ReadBlobContent(blobId);
            if (!Compact64bitInt.TryDecode(blob.Span, out ulong length, out int prefix) || length != (ulong)(blob.Length - prefix))
                throw new InvalidDataException("The OneNote file data BLOB length does not match its payload.");
            content = new(blob[prefix..], checked((int)length));
        }
        return new(new Guid(properties[fileGuid].Span), properties[extension], content);
    }

    private static void CheckRootTypes(SortedDictionary<uint, ExGuid> roots, Dictionary<ExGuid, uint> objects,
        ExGuid context, bool isRoot, bool isToc)
    {
        uint Class(uint role) => roots.TryGetValue(role, out var id) ? objects[id] : 0;
        uint content = Class(1), metadata = Class(2), version = Class(4);
        bool valid = isRoot
            ? isToc ? content == TocContainer && roots.Count == 1
                : content == SectionNode && metadata == SectionMetadata && roots.Count == 2
            : content switch
            {
                PageManifest => context.Equals(DefaultContext) && metadata is PageMetadata or ConflictPageMetadata &&
                    version is 0 or VersionMetadata,
                HistoryContent => metadata == HistoryMetadata && version == 0 && context.Equals(HistoryContext),
                _ => false,
            };
        if (!valid)
            throw new NotSupportedException("Standalone OneNote export does not support these object-space root classes.");
    }

    private readonly record struct FileContent(ReadOnlyMemory<byte> Memory, int Length, long StreamOffset = -1,
        GenericPartitionGraphSnapshot.DeferredBlobInfo? Envelope = null, bool OffsetVerified = true);
    private sealed record FileData(Guid Id, ReadOnlyMemory<byte> Extension, FileContent Content);
    private sealed record SnapshotObject(uint Jcid, ObjectGroupObject Data, FileData? File);
    private sealed record Revision(ExGuid Id, SortedDictionary<uint, ExGuid> Roots, List<SnapshotObject> Objects,
        Dictionary<ExGuid, uint> ReferenceCounts);
}

/// <summary>A standalone OneNote revision store backed by ordered metadata and attachment segments.</summary>
public sealed class OneNoteStandaloneDocument
{
    private const int CopyBufferSize = 64 * 1024;
    private readonly Segment[] _segments;
    private readonly Stream? _deferredSource;
    private readonly bool[]? _verified;

    internal OneNoteStandaloneDocument(Segment[] segments, long length, Stream? deferredSource)
    {
        _segments = segments;
        Length = length;
        _deferredSource = deferredSource;
        if (segments.Any(static segment => !segment.OffsetVerified))
            _verified = Array.ConvertAll(segments, static segment => segment.OffsetVerified);
    }

    /// <summary>Gets the exact length of the standalone revision store in bytes.</summary>
    public long Length { get; }

    /// <summary>Copies the standalone revision store into a new array.</summary>
    public byte[] ToArray()
    {
        var result = GC.AllocateUninitializedArray<byte>(checked((int)Length));
        byte[]? buffer = null;
        try
        {
            for (int i = 0; i < _segments.Length; i++)
            {
                var segment = _segments[i];
                var payload = result.AsSpan((int)segment.Offset, (int)segment.Length);
                if (segment.Envelope is null && segment.DuplicateEnvelopes is null)
                {
                    segment.Memory.Span.CopyTo(payload);
                    continue;
                }

                buffer ??= ArrayPool<byte>.Shared.Rent(CopyBufferSize);
                using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
                if (segment.Envelope is { } envelope)
                {
                    VerifySegmentEnvelope(i);
                    int headerLength = checked((int)(segment.StreamOffset - envelope.PayloadOffset));
                    AppendEnvelopeBytes(hash, envelope.PayloadOffset, headerLength, buffer);
                    while (!payload.IsEmpty)
                    {
                        var slice = payload[..Math.Min(payload.Length, CopyBufferSize)];
                        _deferredSource!.ReadExactly(slice);
                        hash.AppendData(slice);
                        payload = payload[slice.Length..];
                    }
                    VerifyDigest(hash, envelope);
                }
                else segment.Memory.Span.CopyTo(payload);

                if (segment.DuplicateEnvelopes is { } duplicates)
                    foreach (var duplicate in duplicates)
                    {
                        AppendEnvelopeBytes(hash, duplicate.PayloadOffset, duplicate.PayloadLength, buffer);
                        VerifyDigest(hash, duplicate);
                    }
            }
            return result;
        }
        finally
        {
            if (buffer is not null) ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
        }
    }

    /// <summary>Writes the specified byte range directly to the destination stream.</summary>
    public async ValueTask WriteRangeAsync(long offset, long length, Stream destination,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(destination);
        ValidateRange(offset, length);
        cancellationToken.ThrowIfCancellationRequested();
        if (length == 0) return;

        byte[]? buffer = null;
        try
        {
            long end = offset + length;
            for (int i = FindFirstSegment(offset); offset < end; i++)
            {
                var segment = _segments[i];
                int start = (int)(offset - segment.Offset);
                int count = (int)(Math.Min(end, segment.End) - offset);
                if (segment.Envelope is null)
                {
                    if (start == 0 && count == segment.Length && segment.DuplicateEnvelopes is { } duplicates)
                    {
                        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
                        await VerifyDuplicatesAsync(hash, duplicates, cancellationToken).ConfigureAwait(false);
                    }
                    if (count != 0)
                        await destination.WriteAsync(segment.Memory.Slice(start, count), cancellationToken).ConfigureAwait(false);
                }
                else
                {
                    await VerifySegmentEnvelopeAsync(i, cancellationToken).ConfigureAwait(false);
                    buffer ??= ArrayPool<byte>.Shared.Rent(CopyBufferSize);
                    await WriteDeferredSegmentAsync(segment, start, count, buffer, destination, cancellationToken)
                        .ConfigureAwait(false);
                }
                offset += count;
            }
        }
        finally
        {
            if (buffer is not null) ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
        }
    }

    private async ValueTask WriteDeferredSegmentAsync(Segment segment, int start, int count,
        byte[] buffer, Stream destination, CancellationToken cancellationToken)
    {
        var envelope = start == 0 && count == segment.Length ? segment.Envelope : null;
        using var hash = envelope is null ? null : IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        if (envelope is not null)
        {
            int headerLength = checked((int)(segment.StreamOffset - envelope.PayloadOffset));
            await AppendEnvelopeBytesAsync(hash!, envelope.PayloadOffset, headerLength, buffer, cancellationToken)
                .ConfigureAwait(false);
        }
        else _deferredSource!.Position = segment.StreamOffset + start;

        do
        {
            var slice = buffer.AsMemory(0, Math.Min(count, CopyBufferSize));
            await _deferredSource!.ReadExactlyAsync(slice, cancellationToken).ConfigureAwait(false);
            count -= slice.Length;
            if (hash is not null)
            {
                hash.AppendData(slice.Span);
                if (count == 0)
                {
                    VerifyDigest(hash, envelope!);
                    // Keep the final payload bytes in buffer until every duplicate has been verified.
                    if (segment.DuplicateEnvelopes is { } duplicates)
                        await VerifyDuplicatesAsync(hash, duplicates, cancellationToken).ConfigureAwait(false);
                }
            }
            if (!slice.IsEmpty)
                await destination.WriteAsync(slice, cancellationToken).ConfigureAwait(false);
        }
        while (count != 0);
    }

    private async ValueTask VerifyDuplicatesAsync(IncrementalHash hash,
        GenericPartitionGraphSnapshot.DeferredBlobInfo[] duplicates, CancellationToken cancellationToken)
    {
        var buffer = ArrayPool<byte>.Shared.Rent(CopyBufferSize);
        try
        {
            foreach (var duplicate in duplicates)
            {
                await AppendEnvelopeBytesAsync(hash, duplicate.PayloadOffset, duplicate.PayloadLength, buffer, cancellationToken)
                    .ConfigureAwait(false);
                VerifyDigest(hash, duplicate);
            }
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
        }
    }

    private void AppendEnvelopeBytes(IncrementalHash hash, long offset, int length, byte[] buffer)
    {
        _deferredSource!.Position = offset;
        while (length > 0)
        {
            var slice = buffer.AsSpan(0, Math.Min(length, CopyBufferSize));
            _deferredSource.ReadExactly(slice);
            hash.AppendData(slice);
            length -= slice.Length;
        }
    }

    private async ValueTask AppendEnvelopeBytesAsync(IncrementalHash hash, long offset, int length, byte[] buffer,
        CancellationToken cancellationToken)
    {
        _deferredSource!.Position = offset;
        while (length > 0)
        {
            var slice = buffer.AsMemory(0, Math.Min(length, CopyBufferSize));
            await _deferredSource.ReadExactlyAsync(slice, cancellationToken).ConfigureAwait(false);
            hash.AppendData(slice.Span);
            length -= slice.Length;
        }
    }

    private static void VerifyDigest(IncrementalHash hash, GenericPartitionGraphSnapshot.DeferredBlobInfo envelope)
    {
        Span<byte> actual = stackalloc byte[SHA256.HashSizeInBytes];
        hash.GetHashAndReset(actual);
        if (!actual.SequenceEqual(envelope.Sha256))
            throw new InvalidDataException("OneNote BLOB payload disagrees with its directory digest.");
    }

    internal async ValueTask VerifyRangeAsync(long offset, long length, CancellationToken cancellationToken = default)
    {
        ValidateRange(offset, length);
        cancellationToken.ThrowIfCancellationRequested();
        if (_verified is null || length == 0) return;

        long end = offset + length;
        for (int i = FindFirstSegment(offset); i < _segments.Length && _segments[i].Offset < end; i++)
            await VerifySegmentEnvelopeAsync(i, cancellationToken).ConfigureAwait(false);
    }

    private void ValidateRange(long offset, long length)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(offset);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(offset, Length);
        ArgumentOutOfRangeException.ThrowIfNegative(length);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(length, Length - offset);
    }

    private int FindFirstSegment(long offset)
    {
        int first = 0, last = _segments.Length - 1;
        while (first < last)
        {
            int middle = first + (last - first) / 2;
            var segment = _segments[middle];
            // Include an attachment reported as empty when the range starts at its payload.
            if (segment.End < offset || (segment.End == offset && segment.Length != 0)) first = middle + 1;
            else last = middle;
        }
        return first;
    }

    private void VerifySegmentEnvelope(int index)
    {
        if (_verified is null || _verified[index]) return;

        var segment = _segments[index];
        var envelope = segment.Envelope!;
        var prefix = new byte[Math.Min(OneNoteStandaloneWriter.DeferredBlobProbeSize, envelope.PayloadLength)];
        _deferredSource!.Position = envelope.PayloadOffset;
        try { _deferredSource.ReadExactly(prefix); }
        catch (EndOfStreamException ex) { throw new InvalidDataException("Incomplete OneNote BLOB envelope.", ex); }
        OneNoteStandaloneWriter.VerifyDeferredBlobFileDataOffset(prefix, envelope, segment.StreamOffset, segment.Length);
        _verified[index] = true;
    }

    private async ValueTask VerifySegmentEnvelopeAsync(int index, CancellationToken cancellationToken)
    {
        if (_verified is null || _verified[index]) return;

        var segment = _segments[index];
        var envelope = segment.Envelope!;
        var prefix = new byte[Math.Min(OneNoteStandaloneWriter.DeferredBlobProbeSize, envelope.PayloadLength)];
        _deferredSource!.Position = envelope.PayloadOffset;
        try { await _deferredSource.ReadExactlyAsync(prefix, cancellationToken).ConfigureAwait(false); }
        catch (EndOfStreamException ex) { throw new InvalidDataException("Incomplete OneNote BLOB envelope.", ex); }
        OneNoteStandaloneWriter.VerifyDeferredBlobFileDataOffset(prefix, envelope, segment.StreamOffset, segment.Length);
        _verified[index] = true;
    }

    internal readonly record struct Segment(long Offset, long Length, ReadOnlyMemory<byte> Memory, long StreamOffset,
        GenericPartitionGraphSnapshot.DeferredBlobInfo? Envelope = null, bool OffsetVerified = true,
        GenericPartitionGraphSnapshot.DeferredBlobInfo[]? DuplicateEnvelopes = null)
    {
        internal Segment(long offset, ReadOnlyMemory<byte> memory) : this(offset, memory.Length, memory, -1) { }
        internal long End => Offset + Length;
    }
}
