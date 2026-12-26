namespace CellBridge.FssHttpB;

/// <summary>
/// An Extended GUID: a variable-length encoded (index value, GUID) pair.
/// [MS-FSSHTTPB] section 2.2.1.4.
/// The number of leading zero bits determines the encoded width of the index value:
/// 3 leading zeros = 5-bit value, 6 = 10-bit, 7 = 17-bit, 8 = 32-bit.
/// A null GUID (Guid.Empty) is encoded as a single zero byte.
/// </summary>
public sealed class ExGuid
{
    /// <summary>Creates an ExGuid with the given index value and GUID.</summary>
    public ExGuid(uint value, Guid guid)
    {
        Value = value;
        Guid = guid;
    }

    /// <summary>The index value.</summary>
    public uint Value { get; set; }

    /// <summary>The GUID. Must not be Guid.Empty on the wire (encoded as null).</summary>
    public Guid Guid { get; set; }

    /// <summary>Creates a null ExGuid (Guid.Empty).</summary>
    public static ExGuid Null => new(0, System.Guid.Empty);

    /// <summary>Whether this ExGuid represents the null encoding.</summary>
    public bool IsNull => Guid == System.Guid.Empty;

    internal int GetSerializedLength() =>
        Guid == System.Guid.Empty ? 1 : Value switch
        {
            <= 0x1Fu => 17,
            <= 0x3FFu => 18,
            <= 0x1FFFFu => 19,
            _ => 21,
        };

    /// <summary>Serializes the ExGuid to the writer.</summary>
    public void Serialize(BinaryWriterEx writer)
    {
        if (Guid == System.Guid.Empty)
        {
            writer.WriteByte(0);
            return;
        }

        // The three compact forms use the low 3, 6 or 7 bits for the
        // prefix. The full form has a separate prefix byte.
        if (Value <= 0x1F)
            writer.WriteByte((byte)(0x04 | (Value << 3)));
        else if (Value <= 0x3FF)
            writer.WriteUInt16((ushort)(0x20 | (Value << 6)));
        else if (Value <= 0x1FFFF)
        {
            uint encoded = 0x40 | (Value << 7);
            writer.WriteUInt16((ushort)encoded);
            writer.WriteByte((byte)(encoded >> 16));
        }
        else
        {
            writer.WriteByte(0x80);
            writer.WriteUInt32(Value);
        }
        writer.WriteGuid(Guid);
    }

    /// <summary>Deserializes an ExGuid from the reader.</summary>
    public static ExGuid Deserialize(BinaryReaderEx reader)
    {
        var bits = new BitReader(reader);

        int leadingZeros = 0;
        while (leadingZeros < 8 && bits.ReadBit() == 0)
        {
            leadingZeros++;
        }

        switch (leadingZeros)
        {
            case 8:
                // Null encoding: 8 zero bits.
                return Null;
            case 2:
                // Type value 8 (3 bits): 5-bit index value.
                return new ExGuid(bits.ReadBits(5), ReadGuid(reader));
            case 5:
                // Type value 32 (6 bits): 10-bit index value.
                return new ExGuid(bits.ReadBits(10), ReadGuid(reader));
            case 6:
                // Type value 64 (7 bits): 17-bit index value.
                return new ExGuid(bits.ReadBits(17), ReadGuid(reader));
            case 7:
                // Type value 128 (8 bits): 32-bit index value.
                return new ExGuid(bits.ReadBits(32), ReadGuid(reader));
            default:
                throw new InvalidDataException(
                    $"Invalid ExGuid type encoding: {leadingZeros} leading zero bits.");
        }
    }

    /// <summary>Writes a GUID in the MS-FSSHTTPB wire order (mixed-endian).</summary>
    internal static void WriteGuid(BinaryWriterEx writer, Guid guid) => writer.WriteGuid(guid);

    /// <summary>Reads a GUID in the MS-FSSHTTPB wire order.</summary>
    internal static Guid ReadGuid(BinaryReaderEx reader)
    {
        byte[] bytes = reader.ReadBytes(16);
        return new Guid(bytes);
    }

    /// <inheritdoc />
    public override bool Equals(object? obj) =>
        obj is ExGuid other && other.Value == Value && other.Guid == Guid;

    /// <inheritdoc />
    public override int GetHashCode() => HashCode.Combine(Value, Guid);

    /// <inheritdoc />
    public override string ToString() => IsNull ? "null" : $"{Value}:{Guid}";
}
