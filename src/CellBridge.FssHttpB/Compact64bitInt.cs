using System.Buffers.Binary;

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
    public static Compact64bitInt Deserialize(BinaryReaderEx reader)
    {
        var bits = new BitReader(reader);

        // Count leading zeros; the terminating 1 bit completes the type prefix.
        int leadingZeros = 0;
        while (leadingZeros < 8 && bits.ReadBit() == 0)
        {
            leadingZeros++;
        }

        // leadingZeros == 8 means the whole byte was zeros: value 0.
        // Otherwise leadingZeros == k means type value 2^k and 7*(k+1) value bits follow.
        ulong value = leadingZeros switch
        {
            8 => 0,
            0 => bits.ReadBits(7),
            1 => bits.ReadBits(14),
            2 => bits.ReadBits(21),
            3 => bits.ReadBits(28),
            4 => bits.ReadBits64(35),
            5 => bits.ReadBits64(42),
            6 => bits.ReadBits64(49),
            _ => bits.ReadBits64(64),
        };

        return new Compact64bitInt(value);
    }

    /// <inheritdoc />
    public override string ToString() => Value.ToString();
}
