using System.Buffers;
using System.Runtime.InteropServices;
using System.Text.Json;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

/// <summary>Accounts for the actual lengths of rented blob pages.</summary>
internal sealed class OcsBlobBudget(OcsRoomRegistry? rooms = null, int capacity = OcsBlobBudget.MaxRoomPoolBytes)
{
    internal const int MaxRoomBytes = 16 * 1024 * 1024;
    internal const int MaxExpandedBytes = 64 * 1024 * 1024;
    internal const int MaxBlobCount = 1024;
    internal const int MaxRoomPoolBytes = 96 * 1024 * 1024;
    private long used;
    internal long ReservedBytes => Interlocked.Read(ref used);

    internal byte[] Rent(int size)
    {
        if (size > capacity) throw new OcsCapacityException();
        byte[] buffer = ArrayPool<byte>.Shared.Rent(size);
        if (TryReserve(buffer.Length) ||
            buffer.Length <= capacity && rooms?.TryReserveUnderPressure(this, buffer.Length) == true)
            return buffer;

        ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
        throw new OcsCapacityException();
    }

    internal bool TryReserve(int size)
    {
        while (true)
        {
            long current = Interlocked.Read(ref used);
            if (size > capacity - current) return false;
            if (Interlocked.CompareExchange(ref used, current + size, current) == current) return true;
        }
    }

    internal void Return(byte[] buffer)
    {
        ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
        Interlocked.Add(ref used, -buffer.Length);
    }
}

internal sealed class OcsCapacityException : Exception;

/// <summary>Owns compressed part bytes. Pages stay private until the complete message is validated.</summary>
internal sealed class OcsBlob(string id, int length, OcsBlobBudget budget, bool generated = false) : IDisposable
{
    private const int PageBytes = 16 * 1024;
    private const int FirstGeneratedPage = 256;
    private readonly List<ReadOnlyMemory<byte>> blocks = [];
    private int written;
    private int lastPageStart;
    private int references = 1;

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
        // Start with two small pages, then double page sizes to 16 KiB.
        // This keeps the prefix aligned with fixed-size pages after 16 KiB.
        int pageSize = generated ? Math.Clamp(written, FirstGeneratedPage, PageBytes) : PageBytes;
        int size = Math.Min(pageSize, length - written);
        var buffer = budget.Rent(size);
        ReservedBytes += buffer.Length;
        var page = buffer.AsMemory(0, size);
        blocks.Add(page);
        lastPageStart = written;
        return page;
    }

    internal void Append(ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length > length - written) throw new InvalidDataException("Invalid OCS blob size.");
        while (!bytes.IsEmpty)
        {
            int offset = written - lastPageStart;
            var destination = blocks.Count == 0 || offset == blocks[^1].Length
                ? NextPage().Span : MemoryMarshal.AsMemory(blocks[^1]).Span[offset..];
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
        blocks[^1] = blocks[^1][..(written - lastPageStart)];
    }

    internal OcsBlob Retain()
    {
        Interlocked.Increment(ref references);
        return this;
    }

    internal bool SameBytes(OcsBlob other)
    {
        if (length != other.Length) return false;
        int index = 0, offset = 0;
        foreach (var block in blocks)
        {
            var source = block.Span;
            while (!source.IsEmpty)
            {
                var target = other.blocks[index].Span[offset..];
                int count = Math.Min(source.Length, target.Length);
                if (!source[..count].SequenceEqual(target[..count])) return false;
                source = source[count..];
                offset += count;
                if (offset == other.blocks[index].Length)
                {
                    index++;
                    offset = 0;
                }
            }
        }
        return true;
    }

    internal Stream OpenRead() => new Reader(this);

    private ReadOnlySpan<byte> PageAt(int position)
    {
        int index = 0;
        if (generated)
        {
            if (position < FirstGeneratedPage) return blocks[0].Span[position..];
            position -= FirstGeneratedPage;
            index++;
            for (int size = FirstGeneratedPage; size < PageBytes; size *= 2)
            {
                if (position < size) return blocks[index].Span[position..];
                position -= size;
                index++;
            }
        }
        return blocks[index + position / PageBytes].Span[(position % PageBytes)..];
    }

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
            var source = blob.PageAt(position);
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
