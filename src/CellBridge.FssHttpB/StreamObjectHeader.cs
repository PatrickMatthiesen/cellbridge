namespace CellBridge.FssHttpB;

// Stream object type enums (StreamObjectTypeHeaderStart / StreamObjectTypeHeaderEnd)
// are defined in Enums.cs. This file contains the header framing classes.

/// <summary>
/// Base class for stream object header starts (16-bit or 32-bit).
/// [MS-FSSHTTPB] section 2.2.1.5.2.
/// </summary>
public abstract class StreamObjectHeaderStart
{
    /// <summary>Header type value for a 16-bit header start.</summary>
    public const int HeaderType16Bit = 0x0;

    /// <summary>Header type value for a 32-bit header start.</summary>
    public const int HeaderType32Bit = 0x2;

    /// <summary>Maximum payload length representable by a 16-bit header.</summary>
    public const int Max16BitLength = 127;

    /// <summary>Length sentinel in a 32-bit header indicating a Compact64bitInt LargeLength follows.</summary>
    public const int LargeLengthSentinel = 32767;

    /// <summary>2-bit header type discriminator (0 = 16-bit, 2 = 32-bit).</summary>
    public int HeaderType { get; set; }

    /// <summary>1 = compound object (terminated by a header end), 0 = single object.</summary>
    public int Compound { get; set; }

    /// <summary>The stream object type.</summary>
    public StreamObjectTypeHeaderStart Type { get; set; }

    /// <summary>Length in bytes of the additional data following the header.</summary>
    public int Length { get; set; }

    /// <summary>
    /// The size in bytes of this header itself (2 for 16-bit, 4 for 32-bit,
    /// plus the size of the LargeLength compact integer when present).
    /// </summary>
    public abstract int HeaderSize { get; }

    /// <summary>Returns the encoded byte size of a compact 64-bit integer value.</summary>
    protected static int Compact64bitIntEncodedSize(ulong v) => Compact64bitInt.GetSerializedLength(v);

    internal static int Get32BitHeaderSize(int length)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(length);
        return length >= LargeLengthSentinel
            ? 4 + Compact64bitInt.GetSerializedLength((ulong)length)
            : 4;
    }

    internal static ushort Encode16Bit(int compound, StreamObjectTypeHeaderStart type, int length) =>
        (ushort)(((uint)HeaderType16Bit & 0x3u)
            | (((uint)compound & 0x1u) << 2)
            | (((uint)type & 0x3Fu) << 3)
            | (((uint)length & 0x7Fu) << 9));

    internal static uint Encode32Bit(int compound, StreamObjectTypeHeaderStart type, int length) =>
        (uint)HeaderType32Bit
            | (((uint)compound & 0x1u) << 2)
            | (((uint)type & 0x3FFFu) << 3)
            | (((uint)length & 0x7FFFu) << 17);

    internal static void WriteStart16Bit(BinaryWriterEx writer, StreamObjectTypeHeaderStart type, int length)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(length);
        if (length > Max16BitLength)
        {
            throw new ArgumentOutOfRangeException(nameof(length),
                "16-bit headers support lengths up to 127 bytes; use a 32-bit header.");
        }

        int compound = CompoundTypes.Contains(type) ? 1 : 0;
        writer.WriteUInt16(Encode16Bit(compound, type, length));
    }

    internal static void WriteStart32Bit(BinaryWriterEx writer, StreamObjectTypeHeaderStart type, int length)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(length);
        int compound = CompoundTypes.Contains(type) ? 1 : 0;
        if (length >= LargeLengthSentinel)
        {
            writer.WriteUInt32(Encode32Bit(compound, type, LargeLengthSentinel));
            Compact64bitInt.Write(writer, (ulong)length);
        }
        else
        {
            writer.WriteUInt32(Encode32Bit(compound, type, length));
        }
    }

    /// <summary>
    /// Set of stream object types that are compound (must have Compound = 1).
    /// </summary>
    public static readonly HashSet<StreamObjectTypeHeaderStart> CompoundTypes = new()
    {
        StreamObjectTypeHeaderStart.CellKnowledge,
        StreamObjectTypeHeaderStart.ContentTagKnowledge,
        StreamObjectTypeHeaderStart.DataElement,
        StreamObjectTypeHeaderStart.DataElementPackage,
        StreamObjectTypeHeaderStart.FragmentKnowledge,
        StreamObjectTypeHeaderStart.FsshttpbResponse,
        StreamObjectTypeHeaderStart.FsshttpbSubResponse,
        StreamObjectTypeHeaderStart.IntermediateNodeObject,
        StreamObjectTypeHeaderStart.Knowledge,
        StreamObjectTypeHeaderStart.LeafNodeObject,
        StreamObjectTypeHeaderStart.ObjectGroupData,
        StreamObjectTypeHeaderStart.ObjectGroupDeclarations,
        StreamObjectTypeHeaderStart.ObjectGroupMetadataDeclarations,
        StreamObjectTypeHeaderStart.QueryChangesFilter,
        StreamObjectTypeHeaderStart.ReadAccessResponse,
        StreamObjectTypeHeaderStart.Request,
        StreamObjectTypeHeaderStart.ResponseError,
        StreamObjectTypeHeaderStart.SpecializedKnowledge,
        StreamObjectTypeHeaderStart.SubRequest,
        StreamObjectTypeHeaderStart.UserAgent,
        StreamObjectTypeHeaderStart.WaterlineKnowledge,
        StreamObjectTypeHeaderStart.WriteAccessResponse,
    };

    /// <summary>
    /// Parses a stream object header start at the current reader position.
    /// Returns the parsed header; the reader is positioned after the header
    /// (including any LargeLength compact integer).
    /// </summary>
    public static StreamObjectHeaderStart Parse(BinaryReaderEx reader)
    {
        // Peek the 2-bit header type without consuming.
        int pos = reader.Position;
        int headerType = reader.ReadByte() & 0x03;
        reader.Position = pos;

        StreamObjectHeaderStart header = headerType switch
        {
            HeaderType16Bit => new StreamObjectHeaderStart16Bit(),
            HeaderType32Bit => new StreamObjectHeaderStart32Bit(),
            _ => throw new InvalidDataException(
                $"Invalid stream object header start type {headerType} at position {pos}."),
        };
        header.Deserialize(reader);
        return header;
    }

    internal static byte[] ReadFramedObject(BinaryReaderEx reader, StreamObjectTypeHeaderStart expectedType)
    {
        int start = reader.Position;
        SkipFramedObject(reader, expectedType);
        int length = reader.Position - start;
        reader.Position = start;
        return reader.ReadBytes(length);
    }

    internal static void SkipFramedObject(BinaryReaderEx reader, StreamObjectTypeHeaderStart expectedType)
    {
        var header = Parse(reader);
        if (header.Type != expectedType)
            throw new InvalidDataException($"Expected {expectedType}, got {header.Type}.");
        SkipFramedObject(reader, header, 0);
    }

    private static void SkipFramedObject(BinaryReaderEx reader, StreamObjectHeaderStart header, int depth)
    {
        if (depth > 32)
            throw new InvalidDataException("Response object nesting limit exceeded.");
        reader.Skip(header.Length);
        if (header.Compound == 0)
            return;

        while (true)
        {
            int position = reader.Position;
            int discriminator = reader.ReadByte() & 3;
            reader.Position = position;
            if (discriminator is 1 or 3)
            {
                var end = StreamObjectHeaderEnd.Parse(reader);
                if ((int)end.Type != (int)header.Type)
                    throw new InvalidDataException($"Expected {header.Type} end header, got {end.Type}.");
                return;
            }
            SkipFramedObject(reader, Parse(reader), depth + 1);
        }
    }

    /// <summary>Deserializes this header from the reader.</summary>
    public abstract void Deserialize(BinaryReaderEx reader);
}

/// <summary>
/// A 16-bit Stream Object Header Start. [MS-FSSHTTPB] section 2.2.1.5.2.1.
/// Bit layout (LSB-first): HeaderType (2), Compound (1), Type (6), Length (7).
/// </summary>
public sealed class StreamObjectHeaderStart16Bit : StreamObjectHeaderStart
{
    /// <summary>Creates a 16-bit header start for the given type and payload length.</summary>
    public StreamObjectHeaderStart16Bit(StreamObjectTypeHeaderStart type, int length)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(length);
        if (length > Max16BitLength)
        {
            throw new ArgumentOutOfRangeException(nameof(length),
                "16-bit headers support lengths up to 127 bytes; use a 32-bit header.");
        }

        HeaderType = HeaderType16Bit;
        Type = type;
        Compound = CompoundTypes.Contains(type) ? 1 : 0;
        Length = length;
    }

    /// <summary>Creates a 16-bit header start with zero payload length.</summary>
    public StreamObjectHeaderStart16Bit(StreamObjectTypeHeaderStart type)
        : this(type, 0)
    {
    }

    /// <summary>Default constructor for deserialization.</summary>
    public StreamObjectHeaderStart16Bit()
    {
    }

    /// <inheritdoc />
    public override int HeaderSize => 2;

    /// <inheritdoc />
    public override void Deserialize(BinaryReaderEx reader)
    {
        var bits = new BitReader(reader);
        HeaderType = (int)bits.ReadBits(2);
        if (HeaderType != HeaderType16Bit)
        {
            throw new InvalidDataException($"Expected 16-bit header start type {HeaderType16Bit}, got {HeaderType}.");
        }

        Compound = (int)bits.ReadBits(1);
        int typeValue = (int)bits.ReadBits(6);
        Type = (StreamObjectTypeHeaderStart)typeValue;
        Length = (int)bits.ReadBits(7);

        if (CompoundTypes.Contains(Type) && Compound != 1)
        {
            throw new InvalidDataException(
                $"Stream object type {Type} is compound but the header Compound bit is 0.");
        }
    }

    /// <summary>Serializes this header to the writer.</summary>
    public void Serialize(BinaryWriterEx writer) =>
        writer.WriteUInt16(Encode16Bit(Compound, Type, Length));

    /// <summary>Returns the header as a 2-byte little-endian ushort.</summary>
    public ushort ToUInt16() => Encode16Bit(Compound, Type, Length);
}

/// <summary>
/// A 32-bit Stream Object Header Start. [MS-FSSHTTPB] section 2.2.1.5.2.2.
/// Bit layout (LSB-first): HeaderType (2), Compound (1), Type (14), Length (15),
/// optionally followed by a Compact64bitInt LargeLength when Length == 32767.
/// </summary>
public sealed class StreamObjectHeaderStart32Bit : StreamObjectHeaderStart
{
    /// <summary>Optional large length present when <see cref="StreamObjectHeaderStart.Length"/> is 32767.</summary>
    public Compact64bitInt? LargeLength { get; set; }

    /// <summary>Creates a 32-bit header start for the given type and payload length.</summary>
    public StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart type, int length)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(length);
        HeaderType = HeaderType32Bit;
        Type = type;
        Compound = CompoundTypes.Contains(type) ? 1 : 0;

        if (length >= LargeLengthSentinel)
        {
            Length = LargeLengthSentinel;
            LargeLength = new Compact64bitInt((ulong)length);
        }
        else
        {
            Length = length;
            LargeLength = null;
        }
    }

    /// <summary>Creates a 32-bit header start with zero payload length.</summary>
    public StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart type)
        : this(type, 0)
    {
    }

    /// <summary>Default constructor for deserialization.</summary>
    public StreamObjectHeaderStart32Bit()
    {
    }

    /// <inheritdoc />
    public override int HeaderSize =>
        LargeLength is not null ? 4 + Compact64bitIntEncodedSize(LargeLength.Value) : 4;

    /// <inheritdoc />
    public override void Deserialize(BinaryReaderEx reader)
    {
        var bits = new BitReader(reader);
        HeaderType = (int)bits.ReadBits(2);
        if (HeaderType != HeaderType32Bit)
        {
            throw new InvalidDataException($"Expected 32-bit header start type {HeaderType32Bit}, got {HeaderType}.");
        }

        Compound = (int)bits.ReadBits(1);
        int typeValue = (int)bits.ReadBits(14);
        Type = (StreamObjectTypeHeaderStart)typeValue;
        Length = (int)bits.ReadBits(15);

        if (Length == LargeLengthSentinel)
        {
            LargeLength = Compact64bitInt.Deserialize(reader);
            if (LargeLength.Value > int.MaxValue)
                throw new InvalidDataException($"Stream object length {LargeLength.Value} exceeds the supported buffer size.");
            Length = (int)LargeLength.Value;
        }
        else
        {
            LargeLength = null;
        }

        if (CompoundTypes.Contains(Type) && Compound != 1)
        {
            throw new InvalidDataException(
                $"Stream object type {Type} is compound but the header Compound bit is 0.");
        }
    }

    /// <summary>Serializes this header to the writer.</summary>
    public void Serialize(BinaryWriterEx writer)
    {
        writer.WriteUInt32(Encode32Bit(Compound, Type, Length));

        if (Length == LargeLengthSentinel && LargeLength is not null)
        {
            Compact64bitInt.Write(writer, LargeLength.Value);
        }
    }
}

/// <summary>
/// Base class for stream object header ends (8-bit or 16-bit).
/// [MS-FSSHTTPB] section 2.2.1.5.3.
/// </summary>
public abstract class StreamObjectHeaderEnd
{
    /// <summary>The stream object end type.</summary>
    public StreamObjectTypeHeaderEnd Type { get; set; }

    /// <summary>Parses a header end at the current reader position.</summary>
    public static StreamObjectHeaderEnd Parse(BinaryReaderEx reader)
    {
        int pos = reader.Position;
        int headerType = reader.ReadByte() & 0x03;
        reader.Position = pos;

        StreamObjectHeaderEnd end = headerType switch
        {
            0x1 => new StreamObjectHeaderEnd8Bit(),
            0x3 => new StreamObjectHeaderEnd16Bit(),
            _ => throw new InvalidDataException(
                $"Invalid stream object header end type {headerType} at position {pos}."),
        };
        end.Deserialize(reader);
        return end;
    }

    internal static void WriteEnd8Bit(BinaryWriterEx writer, StreamObjectTypeHeaderEnd type) =>
        writer.WriteByte((byte)(0x1u | (((uint)type & 0x3Fu) << 2)));

    internal static void WriteEnd16Bit(BinaryWriterEx writer, StreamObjectTypeHeaderEnd type) =>
        writer.WriteUInt16((ushort)(0x3u | (((uint)type & 0x3FFFu) << 2)));

    /// <summary>Deserializes this header end from the reader.</summary>
    public abstract void Deserialize(BinaryReaderEx reader);
}

/// <summary>
/// An 8-bit Stream Object Header End.
/// Bit layout (LSB-first): HeaderType (2, value 0x1), Type (6).
/// </summary>
public sealed class StreamObjectHeaderEnd8Bit : StreamObjectHeaderEnd
{
    /// <summary>Creates an 8-bit header end for the given type.</summary>
    public StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd type)
    {
        Type = type;
    }

    /// <summary>Default constructor for deserialization.</summary>
    public StreamObjectHeaderEnd8Bit()
    {
    }

    /// <inheritdoc />
    public override void Deserialize(BinaryReaderEx reader)
    {
        var bits = new BitReader(reader);
        int headerType = (int)bits.ReadBits(2);
        if (headerType != 0x1)
        {
            throw new InvalidDataException($"Expected 8-bit header end type 0x1, got {headerType}.");
        }

        Type = (StreamObjectTypeHeaderEnd)bits.ReadBits(6);
    }

    /// <summary>Serializes this header end to the writer.</summary>
    public void Serialize(BinaryWriterEx writer) => WriteEnd8Bit(writer, Type);
}

/// <summary>
/// A 16-bit Stream Object Header End.
/// Bit layout (LSB-first): HeaderType (2, value 0x3), Type (14).
/// </summary>
public sealed class StreamObjectHeaderEnd16Bit : StreamObjectHeaderEnd
{
    /// <summary>Creates a 16-bit header end for the given type.</summary>
    public StreamObjectHeaderEnd16Bit(StreamObjectTypeHeaderEnd type)
    {
        Type = type;
    }

    /// <summary>Default constructor for deserialization.</summary>
    public StreamObjectHeaderEnd16Bit()
    {
    }

    /// <inheritdoc />
    public override void Deserialize(BinaryReaderEx reader)
    {
        var bits = new BitReader(reader);
        int headerType = (int)bits.ReadBits(2);
        if (headerType != 0x3)
        {
            throw new InvalidDataException($"Expected 16-bit header end type 0x3, got {headerType}.");
        }

        Type = (StreamObjectTypeHeaderEnd)bits.ReadBits(14);
    }

    /// <summary>Serializes this header end to the writer.</summary>
    public void Serialize(BinaryWriterEx writer) => WriteEnd16Bit(writer, Type);
}
