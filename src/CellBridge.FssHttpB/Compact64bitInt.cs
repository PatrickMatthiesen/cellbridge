using System.Buffers.Binary;
using System.Numerics;

namespace CellBridge.FssHttpB;

/// <summary>
/// A variable-length compact encoding of unsigned 64-bit integers.
/// [MS-FSSHTTPB] section 2.2.1.2.
/// The number of leading zero bits determines the encoded width:
/// 0 leading zeros = 7-bit value (1 byte), 1 = 14-bit (2 bytes), ... 7 = 64-bit (9 bytes).
/// A value of 0 is encoded as a single zero byte.
/// </summary>
public sealed class Compact64bitInt
{
    /// <summary>Creates a compact integer wrapping the given value.</summary>
    public Compact64bitInt(ulong value)
    {
        Value = value;
    }

    /// <summary>The decoded value.</summary>
    public ulong Value { get; set; }

    /// <summary>Implicitly converts an ulong to a Compact64bitInt.</summary>
    public static implicit operator Compact64bitInt(ulong value) => new(value);

    /// <summary>Implicitly converts a Compact64bitInt to an ulong.</summary>
    public static implicit operator ulong(Compact64bitInt c) => c.Value;

    /// <summary>Returns the encoded wire byte length of <paramref name="v"/>.</summary>
    internal static int GetSerializedLength(ulong v) => v switch
    {
        <= 0x7FUL => 1,
        <= 0x3FFFUL => 2,
        <= 0x1FFFFFUL => 3,
        <= 0xFFFFFFFUL => 4,
        <= 0x7FFFFFFFFUL => 5,
        <= 0x3FFFFFFFFFFUL => 6,
        <= 0x1FFFFFFFFFFFFUL => 7,
        _ => 9,
    };

    /// <summary>
    /// Serializes the compact integer to the writer.
    /// The type prefix is k zero bits followed by a 1 bit (i.e. the type value
    /// 2^k written in k+1 bits), followed by the value in 7*(k+1) bits
    /// (64 bits for k=7). A value of 0 is encoded as 8 zero bits.
    /// </summary>
    public void Serialize(BinaryWriterEx writer) => Write(writer, Value);

    internal static void Write(BinaryWriterEx writer, ulong v)
    {
        if (v <= 0x7F)
        {
            writer.WriteByte(v == 0 ? (byte)0 : (byte)((v << 1) | 1));
            return;
        }

        int width = GetSerializedLength(v);
        if (width == 9)
        {
            writer.WriteByte(0x80);
            writer.WriteUInt64(v);
            return;
        }

        // For widths 2..7 the low bit of the prefix is at width - 1.
        // Store only the indicated little-endian bytes of the packed value.
        Span<byte> encoded = stackalloc byte[sizeof(ulong)];
        BinaryPrimitives.WriteUInt64LittleEndian(encoded, (v << width) | (1UL << (width - 1)));
        writer.WriteBytes(encoded[..width]);
    }

    /// <summary>
    /// Deserializes a compact integer from the reader.
    /// </summary>
    public static Compact64bitInt Deserialize(BinaryReaderEx reader) => new(ReadValue(reader));

    internal static ulong ReadValue(BinaryReaderEx reader)
    {
        if (!TryDecode(reader.RemainingSpan, out ulong value, out int size))
            throw new EndOfStreamException($"Truncated compact integer at position {reader.Position}.");
        reader.Skip(size);
        return value;
    }

    internal static bool TryDecode(ReadOnlySpan<byte> bytes, out ulong value, out int size)
    {
        value = 0;
        size = 0;
        if (bytes.IsEmpty) return false;

        byte first = bytes[0];
        if (first == 0 || (first & 1) != 0)
        {
            value = (uint)first >> 1;
            size = 1;
            return true;
        }

        int width = BitOperations.TrailingZeroCount((uint)first) + 1;
        size = width == 8 ? 9 : width;
        if (bytes.Length < size) return false;
        if (width == 8)
        {
            value = BinaryPrimitives.ReadUInt64LittleEndian(bytes[1..]);
            return true;
        }

        ulong packed = first;
        for (int i = 1; i < width; i++)
            packed |= (ulong)bytes[i] << (8 * i);
        value = packed >> width;
        return true;
    }

    /// <inheritdoc />
    public override string ToString() => Value.ToString();
}
