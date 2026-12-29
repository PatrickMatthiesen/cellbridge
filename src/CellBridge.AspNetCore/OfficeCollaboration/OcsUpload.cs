using System.Buffers;
using System.Runtime.InteropServices;
using System.Text.Json;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

/// <summary>Accounts for pooled pages across active requests, staged uploads and room revisions.</summary>
internal sealed class OcsBlobBudget
{
    internal const int MaxRoomBytes = 16 * 1024 * 1024;
    internal const int MaxExpandedBytes = 64 * 1024 * 1024;
    internal const int MaxBlobCount = 1024;
    private const int MaxHostBytes = 128 * 1024 * 1024;
    private long used;

    internal byte[] Rent(int size)
    {
        byte[] buffer = ArrayPool<byte>.Shared.Rent(size);
        if (Interlocked.Add(ref used, buffer.Length) <= MaxHostBytes) return buffer;
        Return(buffer);
        throw new OcsCapacityException();
    }

    internal void Return(byte[] buffer)
    {
        Interlocked.Add(ref used, -buffer.Length);
        ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
    }
}

internal sealed class OcsCapacityException : Exception;

/// <summary>Owns compressed part bytes. Pages stay private until the complete message is validated.</summary>
internal sealed class OcsBlob(string id, int length, OcsBlobBudget budget, int pageBytes = 16 * 1024) : IDisposable
{
    private readonly List<ReadOnlyMemory<byte>> blocks = [];
    private int written;
    private int references = 1;

    private readonly int pageSize = pageBytes;
    internal string Id => id;
    internal int Length => length;
    internal int ReservedBytes { get; private set; }
    internal IReadOnlyList<ReadOnlyMemory<byte>> Blocks => blocks;
    internal bool Complete => written == length;

    internal async ValueTask ReadFromAsync(Stream source, CancellationToken ct)
    {
        if (written != 0) throw new InvalidOperationException();
        while (written < length)
        {
            var page = NextPage();
            await source.ReadExactlyAsync(page, ct);
            written += page.Length;
        }
    }

    private Memory<byte> NextPage()
    {
        int size = Math.Min(pageSize, length - written);
        var buffer = budget.Rent(size);
        ReservedBytes += buffer.Length;
        var page = buffer.AsMemory(0, size);
        blocks.Add(page);
        return page;
    }

    internal void Append(ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length > length - written) throw new InvalidDataException("Invalid OCS blob size.");
        while (!bytes.IsEmpty)
        {
            int offset = written % pageSize;
            var destination = offset == 0 ? NextPage().Span : MemoryMarshal.AsMemory(blocks[^1]).Span[offset..];
            int count = Math.Min(bytes.Length, destination.Length);
            bytes[..count].CopyTo(destination);
            written += count;
            bytes = bytes[count..];
        }
    }

    internal void CompleteGenerated(string reference)
    {
        if (id.Length != 0 || written == 0) throw new InvalidOperationException();
        id = reference;
        length = written;
        int last = written % pageSize;
        if (last != 0) blocks[^1] = blocks[^1][..last];
    }

    internal OcsBlob Retain()
    {
        Interlocked.Increment(ref references);
        return this;
    }

    internal bool SameBytes(OcsBlob other) =>
        length == other.Length && blocks.Count == other.blocks.Count &&
        blocks.Zip(other.blocks).All(pair => pair.First.Span.SequenceEqual(pair.Second.Span));

    internal Stream OpenRead() => new Reader(this);

    private sealed class Reader(OcsBlob blob) : Stream
    {
        private int position;
        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => blob.Length;
        public override long Position
        {
            get => position;
            set => position = value >= 0 && value <= Length ? (int)value : throw new ArgumentOutOfRangeException(nameof(value));
        }

        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));
        public override int Read(Span<byte> buffer)
        {
            if (position == Length) return 0;
            var source = blob.blocks[position / blob.pageSize].Span[(position % blob.pageSize)..];
            int count = Math.Min(source.Length, buffer.Length);
            source[..count].CopyTo(buffer);
            position += count;
            return count;
        }

        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            return ValueTask.FromResult(Read(buffer.Span));
        }
        public override long Seek(long offset, SeekOrigin origin) => Position = origin switch
        {
            SeekOrigin.Begin => offset,
            SeekOrigin.Current => checked(Position + offset),
            SeekOrigin.End => checked(Length + offset),
            _ => throw new ArgumentOutOfRangeException(nameof(origin))
        };
        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    public void Dispose()
    {
        if (Interlocked.Decrement(ref references) != 0) return;
        foreach (var block in blocks)
        {
            if (MemoryMarshal.TryGetArray(block, out var segment)) budget.Return(segment.Array!);
        }
        blocks.Clear();
    }
}

internal sealed class OcsUpload(OcsBlobBudget budget) : IDisposable
{
    private OcsBlob? current;
    private OcsBlobHash? hash;
    private HashSet<OcsBlob>? borrowed;
    private int size;
    internal Dictionary<string, OcsBlob> Blobs { get; } = new(StringComparer.Ordinal);

    internal void Borrow(OcsBlob blob)
    {
        // A dictionary can delete the old key before adding the new one. Keep
        // its pages alive until the request has finished, including any retry.
        if ((borrowed ??= []).Add(blob)) blob.Retain();
    }

    internal ValueTask ReceiveAsync(string name, int length, ReadOnlyMemory<byte> chunk, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (current is null)
        {
            if (length > OcsBlobBudget.MaxRoomBytes - size || Blobs.Count >= OcsBlobBudget.MaxBlobCount)
                throw new OcsCapacityException();
            var id = OcsFrameCodec.FrameNameToBlobReference(name);
            if (Blobs.ContainsKey(id)) throw new InvalidDataException("Duplicate OCS blob.");
            size += length;
            current = new(id, length, budget);
            Blobs.Add(id, current);
            hash = new OcsBlobHash();
        }
        current.Append(chunk.Span);
        hash!.Append(chunk.Span);
        if (current.Complete)
        {
            if (hash.Finish() != current.Id) throw new InvalidDataException("Invalid OCS blob checksum.");
            current = null;
            hash = null;
        }
        return ValueTask.CompletedTask;
    }

    internal bool Matches(JsonElement control)
    {
        if (current is not null || !OcsControl.TryReadBlobIds(control, out var ids) ||
            ids.ValueKind != JsonValueKind.Array || ids.GetArrayLength() == 0 || ids.GetArrayLength() != Blobs.Count)
            return false;
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (var id in ids.EnumerateArray())
            if (id.ValueKind != JsonValueKind.String || id.GetString() is not { } key ||
                !Blobs.ContainsKey(key) || !seen.Add(key)) return false;
        return true;
    }

    public void Dispose()
    {
        foreach (var blob in Blobs.Values) blob.Dispose();
        Blobs.Clear();
        if (borrowed is null) return;
        foreach (var blob in borrowed) blob.Dispose();
        borrowed.Clear();
    }
}
