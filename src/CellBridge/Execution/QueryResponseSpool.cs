using System.Buffers;
using System.IO.MemoryMappedFiles;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Request-owned storage for verified MTOM QueryChanges payloads.</summary>
internal sealed class QueryResponseSpool(long maximumBytes = 512L * 1024 * 1024,
    Func<FileStream>? openFile = null) : IAsyncDisposable
{
    internal const int BatchBytes = 1024 * 1024;
    // Providers that stream individual rows can group more keys without
    // allocating the corresponding payloads. Bound each database request too.
    private const int StreamedBatchBytes = 32 * 1024 * 1024;
    internal const int BatchElements = 64;
    internal const int MemoryBytes = 256 * 1024;
    private const int CopyBytes = 512 * 1024;

    internal const int OpenFileLimit = 32;

    // Keep verified files and immutable memory separate from temporary payloads.
    private sealed record Extent(long Offset, int Length, ReadOnlyMemory<byte> Borrowed = default, Stream? File = null,
        byte[]? Inline = null, byte[]? Prefix = null)
    {
        internal int WireLength => checked(Length + (Prefix?.Length ?? 0));
    }

    private sealed class InlineBufferComparer : IEqualityComparer<byte[]>
    {
        internal static readonly InlineBufferComparer Instance = new();

        public bool Equals(byte[]? left, byte[]? right) =>
            ReferenceEquals(left, right) || left.AsSpan().SequenceEqual(right);

        public int GetHashCode(byte[] bytes)
        {
            var hash = new HashCode();
            hash.AddBytes(bytes);
            return hash.ToHashCode();
        }
    }

    private readonly ConditionalWeakTable<DataElement, Extent> _elements = new();
    private readonly HashSet<byte[]> _inline = new(InlineBufferComparer.Instance);
    private long _inlineBytes;
    private readonly Dictionary<string, (ContentHandle Handle, Extent Extent)> _verified = new(StringComparer.Ordinal);
    private readonly List<string> _verifiedKeys = [];
    private readonly Dictionary<(string Digest, int Length), Extent> _attachments = [];
    private readonly List<(string Digest, int Length)> _attachmentKeys = [];
    private readonly Dictionary<Guid, DocumentHead> _observedQueries = new();
    private readonly QueryPayloadBuffer _stream = new(maximumBytes, openFile);
    private readonly List<Stream> _files = [];
    private byte[]? _copyBuffer;

    internal IReadOnlyDictionary<Guid, DocumentHead> ObservedQueries => _observedQueries;
    internal bool IsOnDisk => _stream.IsOnDisk;

    internal InlineBudget CreateInlineBudget() => new(this, maximumBytes);

    // Cells assemble serially. The request-wide set of retained buffers stays
    // fixed while this Cell tracks references in its own projected package.
    internal sealed class InlineBudget(QueryResponseSpool spool, long maximumBytes)
    {
        private readonly Dictionary<byte[], long> _references = new(InlineBufferComparer.Instance);
        private long _bytes;

        internal void TrackChange(DataElement? previous, DataElement current, ref Dictionary<byte[], long>? deltas)
        {
            if (ReferenceEquals(previous, current)) return;
            if (previous is not null) TrackElement(previous, -1, ref deltas);
            TrackElement(current, 1, ref deltas);
        }

        private void TrackElement(DataElement element, int delta, ref Dictionary<byte[], long>? deltas)
        {
            if (spool._elements.TryGetValue(element, out var extent))
            {
                TrackBuffer(extent.Inline, delta, ref deltas);
                TrackBuffer(extent.Prefix, delta, ref deltas);
            }
            else
                TrackBuffer(element.Data, delta, ref deltas);
        }

        private void TrackBuffer(byte[]? bytes, int delta, ref Dictionary<byte[], long>? deltas)
        {
            if (bytes is not { Length: > 0 } || spool._inline.Contains(bytes)) return;
            deltas ??= new(InlineBufferComparer.Instance);
            deltas[bytes] = deltas.GetValueOrDefault(bytes) + delta;
        }

        internal bool CanRetainInline(Dictionary<byte[], long> deltas, CancellationToken ct, out long bytes)
        {
            bytes = _bytes;
            foreach (var (buffer, delta) in deltas)
            {
                ct.ThrowIfCancellationRequested();
                if (delta == 0) continue;
                long previous = _references.GetValueOrDefault(buffer);
                if (previous == 0) bytes += buffer.Length;
                else if (previous + delta == 0) bytes -= buffer.Length;
            }
            return bytes <= maximumBytes - spool._inlineBytes;
        }

        internal void Commit(Dictionary<byte[], long> deltas, long bytes)
        {
            foreach (var (buffer, delta) in deltas)
            {
                if (delta == 0) continue;
                long count = _references.GetValueOrDefault(buffer) + delta;
                if (count == 0) _references.Remove(buffer);
                else _references[buffer] = count;
            }
            _bytes = bytes;
        }
    }

    internal void RetainInline(DataElementPackage package)
    {
        foreach (var element in package.DataElements)
        {
            if (_elements.TryGetValue(element, out var extent))
            {
                var inline = Share(extent.Inline);
                var prefix = Share(extent.Prefix);
                if (inline != extent.Inline || prefix != extent.Prefix)
                    _elements.AddOrUpdate(element, extent with { Inline = inline, Prefix = prefix });
            }
            else
                element.Data = Share(element.Data);
        }

        byte[]? Share(byte[]? bytes)
        {
            if (bytes is not { Length: > 0 }) return bytes;
            if (_inline.TryGetValue(bytes, out var existing)) return existing;
            _inline.Add(bytes);
            _inlineBytes += bytes.Length;
            return bytes;
        }
    }

    internal readonly record struct Checkpoint(long Length, int VerifiedCount, int FileCount, int AttachmentCount);

    internal Checkpoint Mark() => new(_stream.Length, _verifiedKeys.Count, _files.Count, _attachmentKeys.Count);

    // Discarded packages no longer own their element keys. Later queries can
    // only reuse handles still in the verified cache. Keep observed identities
    // even when a query failed after reading storage.
    internal void Rewind(Checkpoint mark)
    {
        for (int i = _verifiedKeys.Count - 1; i >= mark.VerifiedCount; i--)
        {
            _verified.Remove(_verifiedKeys[i]);
            _verifiedKeys.RemoveAt(i);
        }
        for (int i = _files.Count - 1; i >= mark.FileCount; i--)
        {
            _files[i].Dispose();
            _files.RemoveAt(i);
        }
        for (int i = _attachmentKeys.Count - 1; i >= mark.AttachmentCount; i--)
        {
            _attachments.Remove(_attachmentKeys[i]);
            _attachmentKeys.RemoveAt(i);
        }
        _stream.Rewind(mark.Length);
    }

    private void KeepVerified(ContentHandle handle, Extent extent)
    {
        _verified.Add(handle.Key, (handle, extent));
        _verifiedKeys.Add(handle.Key);
    }

    internal void Observe(DocumentHead state)
    {
        if (_observedQueries.TryAdd(state.ResourceId, state)) return;
        if (!CellBridgeDocumentService.SameReadIdentity(_observedQueries[state.ResourceId], state))
            throw new UnauthorizedAccessException("The document read identity changed.");
    }

    // A package can be selected more than once in one request. Charge each
    // verified BLOB once, independently of its element identity or serial.
    internal async ValueTask<DataElement> StageOneNoteBlobAsync(Stream input,
        GenericPartitionGraphSnapshot.DeferredBlobInfo info, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        var key = (Convert.ToHexStringLower(info.Sha256), info.PayloadLength);
        if (!_attachments.TryGetValue(key, out var extent))
        {
            var offset = _stream.PrepareAppend(info.PayloadLength);
            var blob = await OneNoteOnlinePackage.ReadBlobAsync(input, info, ct);
            await _stream.WriteAsync(blob.Data!, ct);
            extent = new(offset, info.PayloadLength);
            _attachments.Add(key, extent);
            _attachmentKeys.Add(key);
        }
        var element = new DataElement(DataElementType.ObjectDataBLOBDataElementData, info.Id, info.SerialNumber);
        _elements.Add(element, extent);
        return element;
    }

    internal async ValueTask StageAsync(IContentStore content, List<(DataElement Element, ContentHandle Handle)> elements,
        long maxObjectBytes, CancellationToken cancellationToken)
    {
        var handles = ContentStoreReader.UniqueHandles(elements.Select(entry => entry.Handle)).ToArray();
        foreach (var handle in handles)
        {
            cancellationToken.ThrowIfCancellationRequested();
            ContentStoreReader.ValidateLength(handle, maxObjectBytes);
            TryGetExtent(handle, out _);
        }

        var batch = new List<ContentHandle>(BatchElements);
        var stager = content as IContentBatchStager;
        int batchLimit = stager is null ? BatchBytes : StreamedBatchBytes;
        long bytes = 0;
        foreach (var handle in handles)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (TryGetExtent(handle, out _)) continue;
            if (content is IImmutableContentSource immutable)
            {
                Borrow(immutable, handle, cancellationToken);
                continue;
            }
            if (content is IImmutableFileContentSource files)
            {
                await VerifyFileAsync(files, handle, cancellationToken);
                continue;
            }
            if (batch.Count == BatchElements || handle.Length > batchLimit - bytes)
            {
                await StageBatchAsync();
                batch.Clear();
                bytes = 0;
            }
            if (stager is null && handle.Length > BatchBytes)
                await ReadAndStageAsync(content, handle, cancellationToken);
            else
            {
                batch.Add(handle);
                bytes += handle.Length;
            }
        }
        await StageBatchAsync();
        foreach (var (element, handle) in elements)
        {
            cancellationToken.ThrowIfCancellationRequested();
            _elements.Add(element, _verified[handle.Key].Extent);
        }

        async ValueTask StageBatchAsync()
        {
            if (batch.Count == 0) return;
            _stream.CheckAppend(bytes);
            if (stager is not null)
            {
                var start = _stream.PrepareAppend(bytes);
                await using var staging = new ContentBatchStaging(_stream, IsOnDisk ? CopyBuffer : default);
                await stager.StageAsync(batch, staging, cancellationToken);
                await staging.CompleteAsync(cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                if (_stream.Position - start != bytes)
                    throw new StorageCorruptionException("Staged content batch length disagrees with its handles.");
                foreach (var handle in batch)
                    KeepVerified(handle, new(staging.OffsetOf(handle), (int)handle.Length));
                return;
            }
            var payloads = await content.ReadManyVerifiedAsync(batch, maxObjectBytes, cancellationToken);
            foreach (var handle in batch)
                await AppendVerifiedAsync(handle, payloads[handle.Key], cancellationToken);
        }
    }

    private Extent Borrow(IImmutableContentSource content, ContentHandle handle, CancellationToken ct)
    {
        var bytes = content.BorrowForVerification(handle, ct);
        ContentStoreReader.Verify(handle, bytes.Span);
        var extent = new Extent(-1, bytes.Length, bytes);
        KeepVerified(handle, extent);
        return extent;
    }

    private async ValueTask<Extent> VerifyFileAsync(IImmutableFileContentSource source, ContentHandle handle,
        CancellationToken ct)
    {
        var file = await source.OpenVerifiedFileAsync(handle, ct);
        Stream? replay = file;
        if (handle.Length == 0 || _files.Count >= OpenFileLimit)
        {
            // A read-only view stays bound to the verified file even if its
            // path is replaced after the descriptor closes.
            await using (file)
                replay = handle.Length == 0 ? null : MapFile(file, handle.Length);
        }
        if (replay is not null) _files.Add(replay);
        var extent = new Extent(0, (int)handle.Length, File: replay);
        KeepVerified(handle, extent);
        return extent;

        static Stream MapFile(FileStream verified, long length)
        {
            using var mapping = MemoryMappedFile.CreateFromFile(verified, null, 0, MemoryMappedFileAccess.Read,
                HandleInheritability.None, leaveOpen: true);
            return mapping.CreateViewStream(0, length, MemoryMappedFileAccess.Read);
        }
    }

    private async ValueTask<Extent> AppendVerifiedAsync(ContentHandle handle, byte[] payload, CancellationToken ct)
    {
        long offset = _stream.PrepareAppend(handle.Length);
        await _stream.WriteAsync(payload, ct);
        var extent = new Extent(offset, payload.Length);
        KeepVerified(handle, extent);
        return extent;
    }

    internal async ValueTask<DataElement> ReadWrapperAsync(IContentStore content, DataElement element, ContentHandle handle,
        long maxObjectBytes, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        ContentStoreReader.ValidateLength(handle, maxObjectBytes);
        if (!TryGetExtent(handle, out var extent))
        {
            if (content is IImmutableContentSource immutable)
                extent = Borrow(immutable, handle, cancellationToken);
            else if (content is IImmutableFileContentSource files)
                extent = await VerifyFileAsync(files, handle, cancellationToken);
        }
        if (extent is not null)
        {
            _elements.Add(element, extent);
            if (extent.File is { } file)
            {
                var wrapper = GC.AllocateUninitializedArray<byte>(extent.Length);
                file.Position = 0;
                await file.ReadExactlyAsync(wrapper, cancellationToken);
                return new(element.DataElementType, element.DataElementExtendedGuid, element.SerialNumber) { Data = wrapper };
            }
            return Materialize(element);
        }
        // Graph traversal needs this wrapper immediately. Keep its verified
        // bytes for the parser and stage a copy for later wire output.
        _stream.CheckAppend(handle.Length);
        var bytes = await content.ReadVerifiedAsync(handle, maxObjectBytes, cancellationToken);
        _elements.Add(element, await AppendVerifiedAsync(handle, bytes, cancellationToken));
        return new(element.DataElementType, element.DataElementExtendedGuid, element.SerialNumber) { Data = bytes };
    }

    internal DataElement Materialize(DataElement element)
    {
        if (!_elements.TryGetValue(element, out var extent)) return element;
        var bytes = GC.AllocateUninitializedArray<byte>(extent.WireLength);
        Read(extent, 0, bytes);
        return new(element.DataElementType, element.DataElementExtendedGuid, element.SerialNumber) { Data = bytes };
    }

    internal DataElement ReadForHash(DataElement element)
    {
        if (!_elements.TryGetValue(element, out var extent)) return element;
        return BorrowForHash(element, extent) ?? Materialize(element);
    }

    internal async ValueTask<DataElement> ReadForHashAsync(DataElement element, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (!_elements.TryGetValue(element, out var extent)) return element;
        if (BorrowForHash(element, extent) is { } borrowed) return borrowed;
        var payload = GC.AllocateUninitializedArray<byte>(extent.WireLength);
        await ReadAsync(extent, 0, payload, cancellationToken);
        return new(element.DataElementType, element.DataElementExtendedGuid, element.SerialNumber) { Data = payload };
    }

    private static DataElement? BorrowForHash(DataElement element, Extent extent)
    {
        if (extent.Prefix is null &&
            MemoryMarshal.TryGetArray(extent.Borrowed, out var bytes) &&
            bytes.Array is { } array && bytes.Count == array.Length && bytes.Count == extent.Length)
            return new(element.DataElementType, element.DataElementExtendedGuid, element.SerialNumber) { Data = array };
        return null;
    }

    internal void PrependPayload(DataElement element, DataElement projected, byte[] prefix)
    {
        if (!_elements.TryGetValue(element, out var extent))
            extent = new(-1, element.Data!.Length, Inline: element.Data);
        _elements.Add(projected, extent with { Prefix = prefix });
    }

    internal long PayloadLength(DataElement element) =>
        _elements.TryGetValue(element, out var extent) ? extent.WireLength : element.Data?.LongLength ?? 0;

    internal bool PayloadEquals(DataElement left, DataElement right, CancellationToken cancellationToken)
    {
        _elements.TryGetValue(left, out var leftExtent);
        _elements.TryGetValue(right, out var rightExtent);
        if (leftExtent is null && rightExtent is null) return left.Data.AsSpan().SequenceEqual(right.Data);
        if (leftExtent == rightExtent) return true;
        long length = PayloadLength(left);
        if (length != PayloadLength(right)) return false;
        const int block = 4096;
        Span<byte> leftBuffer = stackalloc byte[block], rightBuffer = stackalloc byte[block];
        for (int position = 0; position < length;)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int count = (int)Math.Min(block, length - position);
            var leftBytes = leftBuffer[..count];
            var rightBytes = rightBuffer[..count];
            ReadBlock(left, leftExtent, position, leftBytes);
            ReadBlock(right, rightExtent, position, rightBytes);
            if (!leftBytes.SequenceEqual(rightBytes)) return false;
            position += count;
        }
        return true;

        void ReadBlock(DataElement element, Extent? extent, int position, Span<byte> buffer)
        {
            if (extent is null) element.Data.AsSpan(position, buffer.Length).CopyTo(buffer);
            else Read(extent, position, buffer);
        }
    }

    internal MtomResponseMessage.Part? PrepareAttachment(FsshttpbResponse response, CancellationToken cancellationToken)
    {
        // Even an index-only response must borrow the request's shared payload.
        // The segmented serializer copies small values into each Cell's framing.
        if (response.Status || response.DataElementPackage is not { DataElements.Count: > 0 })
            return null;

        var (length, write) = response.PrepareStreamedPackage(FsshttpbSerializationProfile.SharePoint13_11,
            PayloadLength, WritePayloadAsync, cancellationToken);
        return new(length, write);
    }

    private async ValueTask WritePayloadAsync(DataElement element, Stream destination, CancellationToken token)
    {
        if (!_elements.TryGetValue(element, out var extent))
        {
            await destination.WriteAsync(element.Data!, token);
            return;
        }
        for (int position = 0; position < extent.WireLength;)
        {
            token.ThrowIfCancellationRequested();
            var block = NextBlock(extent, position, extent.WireLength - position);
            if (block.Source is null)
                await destination.WriteAsync(block.Memory, token);
            else if (destination is MtomPipeStream pipe && block.Source is FileStream file)
                await pipe.WriteFileRangeAsync(file, block.Offset, block.Length, token);
            else
                await CopyRangeAsync(block.Source, block.Offset, block.Length, destination, token);
            position += block.Length;
        }
    }

    private async ValueTask CopyRangeAsync(Stream source, long offset, int length, Stream destination, CancellationToken token)
    {
        var buffer = CopyBuffer;
        source.Position = offset;
        while (length > 0)
        {
            token.ThrowIfCancellationRequested();
            var block = buffer[..Math.Min(CopyBytes, length)];
            await source.ReadExactlyAsync(block, token);
            await destination.WriteAsync(block, token);
            length -= block.Length;
        }
    }

    private QueryPayloadBuffer.Block NextBlock(Extent extent, int position, int remaining)
    {
        if (extent.Prefix is { } prefix)
        {
            if (position < prefix.Length)
                return new(prefix.AsMemory(position, Math.Min(remaining, prefix.Length - position)));
            position -= prefix.Length;
        }
        if (extent.Inline is { } inline) return new(inline.AsMemory(position, remaining));
        if (extent.Offset < 0) return new(extent.Borrowed.Slice(position, remaining));
        if (extent.File is not null) return new(extent.File, position, remaining);
        return _stream.NextBlock(extent.Offset + position, remaining);
    }

    private bool TryGetExtent(ContentHandle handle, out Extent? extent)
    {
        if (_verified.TryGetValue(handle.Key, out var stored))
        {
            if (stored.Handle != handle) throw new StorageCorruptionException("Conflicting content handles share the same key.");
            extent = stored.Extent;
            return true;
        }
        extent = null;
        return false;
    }

    private async ValueTask ReadAndStageAsync(IContentStore content, ContentHandle handle, CancellationToken cancellationToken)
    {
        _stream.PrepareAppend(handle.Length);
        await using var staging = new ContentBatchStaging(_stream, CopyBuffer);
        await content.StageVerifiedAsync(handle, staging, cancellationToken);
        await staging.CompleteAsync(cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        KeepVerified(handle, new(staging.OffsetOf(handle), (int)handle.Length));
    }

    private Memory<byte> CopyBuffer => (_copyBuffer ??= ArrayPool<byte>.Shared.Rent(2 * CopyBytes)).AsMemory(0, 2 * CopyBytes);

    private void Read(Extent extent, int position, Span<byte> bytes)
    {
        while (!bytes.IsEmpty)
        {
            var block = NextBlock(extent, position, bytes.Length);
            if (block.Source is null)
                block.Memory.Span.CopyTo(bytes);
            else
            {
                block.Source.Position = block.Offset;
                block.Source.ReadExactly(bytes[..block.Length]);
            }
            position += block.Length;
            bytes = bytes[block.Length..];
        }
    }

    private async ValueTask ReadAsync(Extent extent, int position, Memory<byte> bytes, CancellationToken cancellationToken)
    {
        while (!bytes.IsEmpty)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var block = NextBlock(extent, position, bytes.Length);
            if (block.Source is null)
                block.Memory.CopyTo(bytes);
            else
            {
                block.Source.Position = block.Offset;
                await block.Source.ReadExactlyAsync(bytes[..block.Length], cancellationToken);
            }
            position += block.Length;
            bytes = bytes[block.Length..];
        }
    }

    internal Task FlushAsync(CancellationToken cancellationToken) => _stream.FlushAsync(cancellationToken);

    public ValueTask DisposeAsync()
    {
        if (_copyBuffer is { } buffer)
        {
            ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
            _copyBuffer = null;
        }
        foreach (var file in _files) file.Dispose();
        _files.Clear();
        _inline.Clear();
        return _stream.DisposeAsync();
    }
}
