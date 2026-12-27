namespace CellBridge.FssHttpB;

/// <summary>Builds the typed Knowledge object used by Query Changes and Put Changes.</summary>
public static class BinaryKnowledgeBuilder
{
    private static readonly Guid CellKnowledgeGuid = new("327A35F6-0761-4414-9686-51E900667A4D");
    private static readonly Guid WaterlineKnowledgeGuid = new("3A76E90E-8032-4D0C-B9DD-F3C65029433E");
    private static readonly Guid VersionTokenKnowledgeGuid = new("BF12E2C1-E64F-4959-8282-73B9A24A7C44");

    /// <summary>
    /// Creates a complete Knowledge stream object from data-element serials.
    /// Null serials are omitted; ranges contain serial values, not element counts.
    /// </summary>
    public static byte[] FromElements(IEnumerable<DataElement> elements, ExGuid cellStorageId,
        ulong waterline, byte[]? versionToken = null, IEnumerable<SerialNumber>? mappingSerials = null)
    {
        ArgumentNullException.ThrowIfNull(elements);
        ArgumentNullException.ThrowIfNull(cellStorageId);

        var metadata = elements.ToArray();
        var serials = metadata.Select(e => e.SerialNumber).Concat(mappingSerials ??
            metadata.Where(e => e.DataElementType == DataElementType.StorageIndexDataElementData && e.Data is not null)
                .SelectMany(e => StorageIndexMappingSerials.Read(e.Data!)));
        var ranges = serials.Where(serial => !serial.IsNull)
            .GroupBy(serial => serial.Guid)
            .Select(group =>
            {
                var values = group.Select(serial => serial.Value).Distinct().OrderBy(value => value).ToArray();
                var runs = new List<(Guid Guid, ulong From, ulong To)>();
                ulong from = values[0];
                ulong previous = from;
                foreach (ulong value in values.Skip(1))
                {
                    if (value == 0 || previous == ulong.MaxValue || value - 1 != previous)
                    {
                        runs.Add((group.Key, from, previous));
                        from = value;
                    }
                    previous = value;
                }
                runs.Add((group.Key, from, previous));
                return runs;
            })
            .SelectMany(runs => runs)
            .OrderBy(range => range.Guid)
            .ThenBy(range => range.From)
            .ToArray();

        return FromRanges(ranges, cellStorageId, waterline, versionToken);
    }

    /// <summary>Encodes already compressed serial ranges without expanding them into every known serial.</summary>
    public static byte[] FromRanges(IEnumerable<(Guid Guid, ulong From, ulong To)> ranges, ExGuid cellStorageId,
        ulong waterline, byte[]? versionToken = null)
    {
        ArgumentNullException.ThrowIfNull(ranges);
        ArgumentNullException.ThrowIfNull(cellStorageId);

        var writer = new BinaryWriterEx();
        StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.Knowledge, 0);

        StartSpecialized(writer, CellKnowledgeGuid);
        StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.CellKnowledge, 0);
        foreach (var range in ranges)
        {
            if (range.From > range.To) throw new InvalidDataException("Invalid cell knowledge range.");
            int length = 16 + Compact64bitInt.GetSerializedLength(range.From) + Compact64bitInt.GetSerializedLength(range.To);
            StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.CellKnowledgeRange, length);
            writer.WriteGuid(range.Guid);
            Compact64bitInt.Write(writer, range.From);
            Compact64bitInt.Write(writer, range.To);
        }
        StreamObjectHeaderEnd.WriteEnd8Bit(writer, StreamObjectTypeHeaderEnd.CellKnowledge);
        StreamObjectHeaderEnd.WriteEnd16Bit(writer, StreamObjectTypeHeaderEnd.SpecializedKnowledge);

        StartSpecialized(writer, WaterlineKnowledgeGuid);
        StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.WaterlineKnowledge, 0);
        int entryLength = cellStorageId.GetSerializedLength() + Compact64bitInt.GetSerializedLength(waterline) + 1;
        StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.WaterlineKnowledgeEntry, entryLength);
        cellStorageId.Serialize(writer);
        Compact64bitInt.Write(writer, waterline);
        Compact64bitInt.Write(writer, 0); // Reserved
        StreamObjectHeaderEnd.WriteEnd8Bit(writer, StreamObjectTypeHeaderEnd.WaterlineKnowledge);
        StreamObjectHeaderEnd.WriteEnd16Bit(writer, StreamObjectTypeHeaderEnd.SpecializedKnowledge);

        if (versionToken is { Length: > 0 })
        {
            StartSpecialized(writer, VersionTokenKnowledgeGuid);
            int length = checked(Compact64bitInt.GetSerializedLength((ulong)versionToken.Length) + versionToken.Length);
            StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.VersionTokenKnowledge, length);
            Compact64bitInt.Write(writer, (ulong)versionToken.Length);
            writer.WriteBytes(versionToken);
            StreamObjectHeaderEnd.WriteEnd16Bit(writer, StreamObjectTypeHeaderEnd.SpecializedKnowledge);
        }

        StreamObjectHeaderEnd.WriteEnd8Bit(writer, StreamObjectTypeHeaderEnd.Knowledge);
        return writer.ToArray();
    }

    private static void StartSpecialized(BinaryWriterEx writer, Guid guid)
    {
        StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.SpecializedKnowledge, 16);
        writer.WriteGuid(guid);
    }
}
