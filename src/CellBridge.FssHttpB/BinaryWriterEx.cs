using System.Buffers;
using System.Buffers.Binary;
using System.Runtime.InteropServices;

namespace CellBridge.FssHttpB;

/// <summary>
/// A binary writer that appends primitive types in little-endian order as
/// required by MS-FSSHTTPB.
/// </summary>
public sealed class BinaryWriterEx
{
    private ArrayBufferWriter<byte> _buffer;

    public BinaryWriterEx() : this(0) { }

    internal BinaryWriterEx(int initialCapacity)
    {
        _buffer = initialCapacity > 0
            ? new ArrayBufferWriter<byte>(initialCapacity)
            : new ArrayBufferWriter<byte>();
    }

    public int Length => _buffer.WrittenCount;
    internal int Capacity => _buffer.Capacity;

    internal ReadOnlyMemory<byte> WrittenMemory => _buffer.WrittenMemory;
    internal ReadOnlySpan<byte> WrittenSpan => _buffer.WrittenSpan;

    public void WriteByte(byte value)
    {
        _buffer.GetSpan(1)[0] = value;
        _buffer.Advance(1);
    }

    public void WriteSByte(sbyte value) => WriteByte(unchecked((byte)value));

    public void WriteUInt16(ushort value)
    {
        BinaryPrimitives.WriteUInt16LittleEndian(_buffer.GetSpan(2), value);
        _buffer.Advance(2);
    }

    public void WriteInt16(short value) => WriteUInt16(unchecked((ushort)value));

    public void WriteUInt32(uint value)
    {
        BinaryPrimitives.WriteUInt32LittleEndian(_buffer.GetSpan(4), value);
        _buffer.Advance(4);
    }

    public void WriteInt32(int value) => WriteUInt32(unchecked((uint)value));

    public void WriteUInt64(ulong value)
    {
        BinaryPrimitives.WriteUInt64LittleEndian(_buffer.GetSpan(8), value);
        _buffer.Advance(8);
    }

    public void WriteInt64(long value) => WriteUInt64(unchecked((ulong)value));

    public void WriteBytes(ReadOnlySpan<byte> bytes)
    {
        if (bytes.IsEmpty) return;
        bytes.CopyTo(_buffer.GetSpan(bytes.Length));
        _buffer.Advance(bytes.Length);
    }

    internal Span<byte> GetSpan(int sizeHint) => _buffer.GetSpan(sizeHint);

    internal void Advance(int count) => _buffer.Advance(count);

    internal void WriteGuid(Guid guid)
    {
        guid.TryWriteBytes(_buffer.GetSpan(16));
        _buffer.Advance(16);
    }

    public byte[] ToArray() => _buffer.WrittenSpan.ToArray();

    /// <summary>Empties the writer and transfers its backing array when it is full.</summary>
    internal byte[] MoveToArray()
    {
        ReadOnlyMemory<byte> written = _buffer.WrittenMemory;
        _buffer = new ArrayBufferWriter<byte>();
        return MemoryMarshal.TryGetArray(written, out var segment)
            && segment.Offset == 0 && segment.Array is { } array && segment.Count == array.Length
            ? array
            : written.ToArray();
    }

    /// <summary>Copies completed nested bytes into another writer's owned buffer.</summary>
    internal void CopyTo(BinaryWriterEx destination) => destination.WriteBytes(_buffer.WrittenSpan);
}
