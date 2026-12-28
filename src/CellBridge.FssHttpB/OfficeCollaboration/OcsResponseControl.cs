using System.Buffers;
using System.Text.Json;

namespace CellBridge.FssHttpB.OfficeCollaboration;

/// <summary>Owns the serialized pages for a trusted OCS response object.</summary>
internal sealed class OcsResponseControl : IDisposable
{
    private Buffer? _buffer;

    private OcsResponseControl(Buffer buffer)
    {
        _buffer = buffer;
        Length = buffer.Length;
    }

    public int Length { get; }

    internal ReadOnlySequence<byte> Bytes =>
        (_buffer ?? throw new ObjectDisposedException(nameof(OcsResponseControl))).WrittenBytes;

    public static OcsResponseControl Serialize(object value, int maxJsonBytes)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(maxJsonBytes);
        var buffer = new Buffer(maxJsonBytes);
        try
        {
            // Dispose flushes pending bytes. On failure, return the pages without flushing again.
            var writer = new Utf8JsonWriter(buffer);
            JsonSerializer.Serialize(writer, value);
            writer.Dispose();

            var reader = new SequenceReader<byte>(buffer.WrittenBytes);
            if (!reader.TryPeek(out byte first) || first != (byte)'{')
                throw new InvalidDataException("OCS control JSON must be an object.");

            return new OcsResponseControl(buffer);
        }
        catch
        {
            buffer.Dispose();
            throw;
        }
    }

    public void Dispose() => Interlocked.Exchange(ref _buffer, null)?.Dispose();

    private sealed class Buffer(int maxJsonBytes) : IBufferWriter<byte>, IDisposable
    {
        private const int PageBytes = 16 * 1024;
        private Page? _first;
        private Page? _last;

        public int Length { get; private set; }

        public ReadOnlySequence<byte> WrittenBytes => _first is null
            ? ReadOnlySequence<byte>.Empty
            : new(_first, 0, _last!, _last!.Memory.Length);

        public void Advance(int count)
        {
            if (count == 0)
                return;

            if ((uint)count > (uint)(_last?.FreeMemory.Length ?? 0))
                throw new ArgumentOutOfRangeException(nameof(count));
            if (count > maxJsonBytes - Length)
                throw new InvalidDataException("OCS control JSON exceeds the configured byte limit.");

            _last!.Advance(count);
            Length += count;
        }

        public Memory<byte> GetMemory(int sizeHint)
        {
            ArgumentOutOfRangeException.ThrowIfNegative(sizeHint);
            sizeHint = Math.Max(sizeHint, 1);
            if (Length == maxJsonBytes)
                throw new InvalidDataException("OCS control JSON exceeds the configured byte limit.");
            if (sizeHint > PageBytes)
                throw new InvalidDataException("An OCS control JSON token exceeds the response page limit.");

            if (_last is null || _last.FreeMemory.Length < sizeHint)
            {
                // Utf8JsonWriter can ask for more space than it uses. Charge only committed bytes.
                int preferredSize = _last is null ? 256 : PageBytes;
                int size = Math.Max(sizeHint, Math.Min(preferredSize, maxJsonBytes - Length));
                var page = new Page(size, Length);
                if (_last is null)
                    _first = page;
                else
                    _last.Append(page);
                _last = page;
            }

            return _last.FreeMemory;
        }

        public Span<byte> GetSpan(int sizeHint) => GetMemory(sizeHint).Span;

        public void Dispose()
        {
            for (Page? page = _first; page is not null; page = page.NextPage)
            {
                page.Bytes.AsSpan().Clear();
                ArrayPool<byte>.Shared.Return(page.Bytes);
            }

            _first = _last = null;
        }
    }

    private sealed class Page : ReadOnlySequenceSegment<byte>
    {
        public Page(int size, int offset)
        {
            Bytes = ArrayPool<byte>.Shared.Rent(size);
            RunningIndex = offset;
        }

        public byte[] Bytes { get; }
        public Memory<byte> FreeMemory => Bytes.AsMemory(Memory.Length);
        public Page? NextPage => (Page?)Next;

        public void Advance(int count) => Memory = Bytes.AsMemory(0, Memory.Length + count);

        public void Append(Page next) => Next = next;
    }
}
