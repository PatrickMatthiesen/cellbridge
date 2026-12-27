using System.Buffers;
using System.Runtime.CompilerServices;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Request-owned storage for verified MTOM QueryChanges payloads.</summary>
internal sealed class QueryResponseSpool : IAsyncDisposable
{
    internal const int BatchBytes = 1024 * 1024;
    // Providers that stream individual rows can group more keys without
    // allocating the corresponding payloads. Bound each database request too.
    private const int StreamedBatchBytes = 32 * 1024 * 1024;
    internal const int BatchElements = 64;
    internal const int MemoryBytes = 256 * 1024;
    private const int CopyBytes = 256 * 1024;

    // A negative offset borrows a verified immutable array already owned by
    // the in-memory store. All other offsets refer to request-owned storage.
    private sealed record Extent(long Offset, int Length, ReadOnlyMemory<byte> Borrowed = default);
    private readonly ConditionalWeakTable<DataElement, Extent> _elements = new();
    private readonly Dictionary<string, (ContentHandle Handle, Extent Extent)> _verified = new(StringComparer.Ordinal);
    private readonly Dictionary<Guid, DocumentHead> _observedQueries = new();
    private Stream _stream = new MemoryStream();
    private byte[]? _copyBuffer;

    internal IReadOnlyDictionary<Guid, DocumentHead> ObservedQueries => _observedQueries;
    internal bool IsOnDisk => _stream is FileStream;

    internal void Observe(DocumentHead state)
    {
        if (_observedQueries.TryAdd(state.ResourceId, state)) return;
        if (!CellBridgeDocumentService.SameReadIdentity(_observedQueries[state.ResourceId], state))
            throw new UnauthorizedAccessException("The document read identity changed.");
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
        var immutable = content as IImmutableContentSource;
        var stager = content as IContentBatchStager;
        int batchLimit = stager is null ? BatchBytes : StreamedBatchBytes;
        long bytes = 0;
        foreach (var handle in handles)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (TryGetExtent(handle, out _)) continue;
            if (immutable is not null)
            {
                var payload = immutable.BorrowForVerification(handle, cancellationToken);
                ContentStoreReader.Verify(handle, payload.Span);
                _verified.Add(handle.Key, (handle, new(-1, payload.Length, payload)));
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
            if (stager is not null)
            {
                var start = await PrepareAppendAsync(bytes, cancellationToken, streamChunks: true);
                await using var staging = new ContentBatchStaging(_stream, IsOnDisk ? CopyBuffer : default);
                await stager.StageAsync(batch, staging, cancellationToken);
                await staging.CompleteAsync(cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                if (_stream.Position - start != bytes)
                    throw new StorageCorruptionException("Staged content batch length disagrees with its handles.");
                foreach (var handle in batch)
                    _verified.Add(handle.Key, (handle, new(staging.OffsetOf(handle), (int)handle.Length)));
                return;
            }
            var payloads = await content.ReadManyVerifiedAsync(batch, maxObjectBytes, cancellationToken);
            foreach (var handle in batch)
                await AppendVerifiedAsync(handle, payloads[handle.Key], cancellationToken);
        }
    }

    private async ValueTask<Extent> AppendVerifiedAsync(ContentHandle handle, byte[] payload, CancellationToken ct)
    {
        long offset = await PrepareAppendAsync(handle.Length, ct);
        await _stream.WriteAsync(payload, ct);
        var extent = new Extent(offset, payload.Length);
        _verified.Add(handle.Key, (handle, extent));
        return extent;
    }

    internal async ValueTask<DataElement> ReadWrapperAsync(IContentStore content, DataElement element, ContentHandle handle,
        long maxObjectBytes, CancellationToken cancellationToken)
    {
        ContentStoreReader.ValidateLength(handle, maxObjectBytes);
        if (TryGetExtent(handle, out var extent))
        {
            _elements.Add(element, extent!);
            return Materialize(element);
        }
        // Graph traversal needs this wrapper immediately. Keep its verified
        // bytes for the parser and stage a copy for later wire output.
        var bytes = await content.ReadVerifiedAsync(handle, maxObjectBytes, cancellationToken);
        _elements.Add(element, await AppendVerifiedAsync(handle, bytes, cancellationToken));
        return new(element.DataElementType, element.DataElementExtendedGuid, element.SerialNumber) { Data = bytes };
    }

    internal DataElement Materialize(DataElement element)
    {
        if (!_elements.TryGetValue(element, out var extent)) return element;
        var bytes = GC.AllocateUninitializedArray<byte>(extent.Length);
        Read(extent, 0, bytes);
        return new(element.DataElementType, element.DataElementExtendedGuid, element.SerialNumber) { Data = bytes };
    }

    internal void StageInline(DataElement element, CancellationToken cancellationToken)
    {
        if (element.Data is not { } payload) return;
        long offset = PrepareAppend(payload.LongLength, cancellationToken);
        _stream.Write(payload);
        _elements.Add(element, new(offset, payload.Length));
        element.Data = null;
    }

    internal long PayloadLength(DataElement element) =>
        _elements.TryGetValue(element, out var extent) ? extent.Length : element.Data?.LongLength ?? 0;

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
        if (response.Status || response.DataElementPackage is not { } package ||
            !package.DataElements.Any(element => _elements.TryGetValue(element, out _)))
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
        if (extent.Offset < 0)
        {
            await destination.WriteAsync(extent.Borrowed, token);
            return;
        }
        if (_stream is MemoryStream memory)
        {
            await destination.WriteAsync(memory.GetBuffer().AsMemory((int)extent.Offset, extent.Length), token);
            return;
        }
        if (destination is MtomPipeStream pipe && _stream is FileStream file)
        {
            await pipe.WriteFileRangeAsync(file, extent.Offset, extent.Length, token);
            return;
        }
        var buffer = CopyBuffer;
        Seek(extent.Offset);
        for (int remaining = extent.Length; remaining > 0;)
        {
            token.ThrowIfCancellationRequested();
            var block = buffer[..Math.Min(CopyBytes, remaining)];
            await _stream.ReadExactlyAsync(block, token);
            await destination.WriteAsync(block, token);
            remaining -= block.Length;
        }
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
        await PrepareAppendAsync(handle.Length, cancellationToken, streamChunks: true);
        await using var staging = new ContentBatchStaging(_stream, CopyBuffer);
        await content.StageVerifiedAsync(handle, staging, cancellationToken);
        await staging.CompleteAsync(cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        _verified.Add(handle.Key, (handle, new(staging.OffsetOf(handle), (int)handle.Length)));
    }

    private Memory<byte> CopyBuffer => (_copyBuffer ??= ArrayPool<byte>.Shared.Rent(2 * CopyBytes)).AsMemory(0, 2 * CopyBytes);

    private async ValueTask<long> PrepareAppendAsync(long length, CancellationToken cancellationToken, bool streamChunks = false)
    {
        long offset = _stream.Length;
        if (_stream is MemoryStream memory && length > MemoryBytes - offset)
        {
            var file = CreateFile(streamChunks ? 1 : CopyBytes);
            try { await file.WriteAsync(memory.GetBuffer().AsMemory(0, (int)offset), cancellationToken); }
            catch { await file.DisposeAsync(); throw; }
            memory.Dispose();
            _stream = file;
        }
        Seek(offset);
        return offset;
    }

    private long PrepareAppend(long length, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        long offset = _stream.Length;
        if (_stream is MemoryStream memory && length > MemoryBytes - offset)
        {
            var file = CreateFile();
            try { file.Write(memory.GetBuffer().AsSpan(0, (int)offset)); }
            catch { file.Dispose(); throw; }
            memory.Dispose();
            _stream = file;
        }
        Seek(offset);
        return offset;
    }

    private static FileStream CreateFile(int bufferSize = CopyBytes) => ConfidentialFileSystem.CreateFile(
        Path.Combine(Path.GetTempPath(), "cellbridge-query-" + Guid.NewGuid().ToString("N") + ".tmp"),
        options: FileOptions.Asynchronous | FileOptions.DeleteOnClose, bufferSize: bufferSize);

    private void Read(Extent extent, int position, Span<byte> bytes)
    {
        if (extent.Offset < 0)
        {
            extent.Borrowed.Span.Slice(position, bytes.Length).CopyTo(bytes);
            return;
        }
        Seek(extent.Offset + position);
        _stream.ReadExactly(bytes);
    }

    private void Seek(long offset)
    {
        if (_stream.Position != offset) _stream.Position = offset;
    }

    internal Task FlushAsync(CancellationToken cancellationToken) => _stream.FlushAsync(cancellationToken);

    public ValueTask DisposeAsync()
    {
        if (_copyBuffer is { } buffer)
        {
            ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
            _copyBuffer = null;
        }
        return _stream.DisposeAsync();
    }
}
