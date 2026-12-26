namespace CellBridge.FssHttpB;

/// <summary>
/// A Data Element Package: a reserved byte followed by data elements.
/// [MS-FSSHTTPB] section 2.2.2.1.5.
/// </summary>
public sealed class DataElementPackage
{
    internal const int LargePackageThreshold = 128 * 1024;

    /// <summary>Creates an empty data element package.</summary>
    public DataElementPackage()
    {
        DataElements = new List<DataElement>();
    }

    /// <summary>The data elements in the package.</summary>
    public List<DataElement> DataElements { get; set; }

    // A conservative buffer hint, independent of wire length calculation.
    // Count payload bytes once, allowing 64 bytes per element for headers,
    // type, identity and serial. No payload or metadata is serialized here.
    internal long EstimateCapacity()
    {
        long bytes = 7L + 64L * DataElements.Count;
        foreach (var element in DataElements) bytes += element.Data?.Length ?? 0;
        return bytes;
    }

    internal long GetSerializedLength(FsshttpbSerializationProfile profile)
    {
        long length = profile.UsesSharePointLegacyDataElementFraming() ? 2 + 1 + 1 : 4 + 1 + 2;
        foreach (var element in DataElements)
        {
            length += element.GetSerializedLength(profile);
        }
        return length;
    }

    /// <summary>Serializes the package to the writer.</summary>
    public void Serialize(BinaryWriterEx writer) => Serialize(writer, FsshttpbSerializationProfile.Current);

    /// <summary>Serializes the package using the selected wire profile.</summary>
    public void Serialize(BinaryWriterEx writer, FsshttpbSerializationProfile profile)
    {
        bool legacy = profile.UsesSharePointLegacyDataElementFraming();

        if (writer.Capacity == 0)
        {
            long estimate = EstimateCapacity();
            if (estimate <= Array.MaxLength) writer.GetSpan((int)estimate);
        }

        // Length covers this compound object's immediate preamble only. Its
        // nested DataElements follow the reserved byte and precede the end
        // header; they are not part of the declared length.
        if (legacy)
            StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.DataElementPackage, 1);
        else
            StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.DataElementPackage, 1);
        writer.WriteByte(0); // Reserved
        foreach (var dataElement in DataElements)
        {
            dataElement.Serialize(writer, profile);
        }

        if (legacy)
            StreamObjectHeaderEnd.WriteEnd8Bit(writer, StreamObjectTypeHeaderEnd.DataElementPackage);
        else
            StreamObjectHeaderEnd.WriteEnd16Bit(writer, StreamObjectTypeHeaderEnd.DataElementPackage);
    }

    /// <summary>Deserializes a data element package from the reader.</summary>
    public static DataElementPackage Deserialize(BinaryReaderEx reader)
    {
        var start = StreamObjectHeaderStart.Parse(reader);
        if (start.Type != StreamObjectTypeHeaderStart.DataElementPackage)
        {
            throw new InvalidDataException($"Expected DataElementPackage header, got {start.Type}.");
        }

        var package = new DataElementPackage();
        if (start.Length < 1)
        {
            throw new InvalidDataException("DataElementPackage is missing its reserved byte.");
        }

        reader.ReadByte(); // Reserved
        reader.Skip(start.Length - 1);

        while (!IsHeaderEnd(reader))
        {
            int pos = reader.Position;
            var header = StreamObjectHeaderStart.Parse(reader);
            reader.Position = pos;

            if (header.Type == StreamObjectTypeHeaderStart.DataElement)
            {
                if (package.DataElements.Count >= 100_000) throw new InvalidDataException("Data element count limit exceeded.");
                package.DataElements.Add(DataElement.Deserialize(reader));
            }
            else
            {
                throw new InvalidDataException($"Unexpected {header.Type} in DataElementPackage.");
            }
        }

        var end = StreamObjectHeaderEnd.Parse(reader);
        if (end.Type != StreamObjectTypeHeaderEnd.DataElementPackage)
        {
            throw new InvalidDataException($"Expected DataElementPackage end header, got {end.Type}.");
        }

        return package;
    }

    private static bool IsHeaderEnd(BinaryReaderEx reader)
    {
        int position = reader.Position;
        int discriminator = reader.ReadByte() & 0x03;
        reader.Position = position;
        return discriminator is 0x1 or 0x3;
    }
}

/// <summary>
/// A Data Element: an extended GUID, serial number, type, and type-specific data.
/// [MS-FSSHTTPB] section 2.2.2.1.5.1.
/// Wire layout: DataElement header, DataElementExtendedGUID, SerialNumber,
/// DataElementType compact uint, DataElementData, DataElement end header.
/// </summary>
public sealed class DataElement
{
    /// <summary>Creates a data element of the given type.</summary>
    public DataElement(DataElementType type, ExGuid dataElementGuid, SerialNumber serialNumber)
    {
        DataElementType = type;
        DataElementExtendedGuid = dataElementGuid;
        SerialNumber = serialNumber;
    }

    /// <summary>The data element extended GUID.</summary>
    public ExGuid DataElementExtendedGuid { get; set; }

    /// <summary>The data element serial number.</summary>
    public SerialNumber SerialNumber { get; set; }

    /// <summary>The data element type.</summary>
    public DataElementType DataElementType { get; set; }

    /// <summary>The raw type-specific data (parsed lazily by consumers).</summary>
    public byte[]? Data { get; set; }

    /// <summary>Serializes the data element to the writer.</summary>
    public void Serialize(BinaryWriterEx writer) => Serialize(writer, FsshttpbSerializationProfile.Current);

    /// <summary>Serializes the data element using the selected wire profile.</summary>
    public void Serialize(BinaryWriterEx writer, FsshttpbSerializationProfile profile)
    {
        bool legacy = profile.UsesSharePointLegacyDataElementFraming();
        WritePrefix(writer, legacy);
        if (Data is not null) writer.WriteBytes(Data);
        WriteEnd(writer, legacy);
    }

    /// <summary>Measures the wire length without copying the type-specific payload.</summary>
    public long GetSerializedLength() => GetSerializedLength(FsshttpbSerializationProfile.Current);

    /// <summary>Measures the wire length for the selected framing profile.</summary>
    public long GetSerializedLength(FsshttpbSerializationProfile profile)
    {
        bool legacy = profile.UsesSharePointLegacyDataElementFraming();
        int metadataLength = GetMetadataLength();
        int startHeaderSize = legacy && metadataLength <= StreamObjectHeaderStart.Max16BitLength
            ? 2
            : StreamObjectHeaderStart.Get32BitHeaderSize(metadataLength);
        int endHeaderSize = legacy ? 1 : 2;
        return checked((long)startHeaderSize + metadataLength + (Data?.LongLength ?? 0) + endHeaderSize);
    }

    private int GetMetadataLength() =>
        DataElementExtendedGuid.GetSerializedLength() +
        SerialNumber.GetSerializedLength() +
        Compact64bitInt.GetSerializedLength((ulong)DataElementType);

    private void WritePrefix(BinaryWriterEx writer, bool legacy)
    {
        int metadataLength = GetMetadataLength();

        // The DataElement start length covers only the immediate metadata
        // fields. DataElementData follows that region and the compound end
        // header terminates the complete element. This is the framing used by
        // the Microsoft Interop-TestSuites parser.
        if (legacy && metadataLength <= StreamObjectHeaderStart.Max16BitLength)
            StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.DataElement, metadataLength);
        else
            StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.DataElement, metadataLength);
        DataElementExtendedGuid.Serialize(writer);
        SerialNumber.Serialize(writer);
        Compact64bitInt.Write(writer, (ulong)DataElementType);
    }

    private static void WriteEnd(BinaryWriterEx writer, bool legacy)
    {
        if (legacy)
            StreamObjectHeaderEnd.WriteEnd8Bit(writer, StreamObjectTypeHeaderEnd.DataElement);
        else
            StreamObjectHeaderEnd.WriteEnd16Bit(writer, StreamObjectTypeHeaderEnd.DataElement);
    }

    /// <summary>Deserializes a data element from the reader (data kept raw).</summary>
    public static DataElement Deserialize(BinaryReaderEx reader)
    {
        var start = StreamObjectHeaderStart.Parse(reader);
        if (start.Type != StreamObjectTypeHeaderStart.DataElement)
        {
            throw new InvalidDataException($"Expected DataElement header, got {start.Type}.");
        }

        if (start.Length > reader.Remaining)
            throw new InvalidDataException("Data element metadata length exceeds the remaining payload.");
        int metadataEnd = reader.Position + start.Length;

        var element = new DataElement(
            DataElementType.None,
            ExGuid.Deserialize(reader),
            SerialNumber.Deserialize(reader))
        {
            DataElementType = (DataElementType)Compact64bitInt.Deserialize(reader).Value,
        };

        if (reader.Position != metadataEnd)
        {
            throw new InvalidDataException(
                $"DataElement header length {start.Length} does not match its metadata fields.");
        }

        int dataStart = reader.Position;
        SkipDataElementPayload(reader);
        int dataEnd = reader.Position;
        if (dataEnd > dataStart)
        {
            reader.Position = dataStart;
            element.Data = reader.ReadBytes(dataEnd - dataStart);
            reader.Position = dataEnd;
        }

        var end = StreamObjectHeaderEnd.Parse(reader);
        if (end.Type != StreamObjectTypeHeaderEnd.DataElement)
        {
            throw new InvalidDataException($"Expected DataElement end header, got {end.Type}.");
        }

        return element;
    }

    /// <summary>
    /// Advances over the stream objects that make up DataElementData. Each
    /// data element type defines its own object graph, but all of the graphs
    /// use the same stream-object framing. Walking the declared immediate
    /// lengths and compound end headers preserves the raw payload while
    /// handling both the older embedded-child and current sibling-child forms.
    /// </summary>
    private static void SkipDataElementPayload(BinaryReaderEx reader)
    {
        while (reader.Remaining > 0 && !IsHeaderEnd(reader))
        {
            SkipStreamObject(reader);
        }
    }

    private static bool IsHeaderEnd(BinaryReaderEx reader)
    {
        int position = reader.Position;
        bool result = (reader.ReadByte() & 0x03) is 0x1 or 0x3;
        reader.Position = position;
        return result;
    }

    private static void SkipStreamObject(BinaryReaderEx reader, int depth = 0)
    {
        if (depth > 32)
            throw new InvalidDataException("Data element object nesting limit exceeded.");
        var header = StreamObjectHeaderStart.Parse(reader);
        if (header.Length > reader.Remaining)
            throw new InvalidDataException("Data element object length exceeds the remaining payload.");
        int immediateEnd = checked(reader.Position + header.Length);
        reader.Position = immediateEnd;

        if (header.Compound != 1)
        {
            return;
        }

        // A compound object's children may be inside its declared immediate
        // region (legacy captures) or after a zero-length immediate region
        // (the Interop-TestSuites representation). In either case, a header
        // end marks the boundary.
        while (reader.Remaining > 0 && !IsHeaderEnd(reader))
        {
            SkipStreamObject(reader, depth + 1);
        }

        var end = StreamObjectHeaderEnd.Parse(reader);
        if ((int)end.Type != (int)header.Type)
        {
            throw new InvalidDataException(
                $"Expected end header for {header.Type}, got {end.Type}.");
        }
    }
}
