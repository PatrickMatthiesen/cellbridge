using System.Buffers.Binary;

namespace CellBridge.FssHttpB;

/// <summary>Projects complete inline object groups for QueryChanges. Stored elements remain unchanged.</summary>
public static class ObjectGroupWireHash
{
    public static DataElement Project(DataElement element, RequestHashOptions? negotiation, ProtocolHashingOptions configuration)
    {
        var payload = ProjectPayload(element, negotiation, configuration);
        if (payload is null) return element;
        if (!negotiation!.HashesInsteadOfData)
        {
            int prefixLength = payload.Length;
            Array.Resize(ref payload, checked(prefixLength + element.Data!.Length));
            element.Data.CopyTo(payload, prefixLength);
        }
        return new(element.DataElementType, new ExGuid(element.DataElementExtendedGuid.Value, element.DataElementExtendedGuid.Guid),
            new SerialNumber(element.SerialNumber.Guid, element.SerialNumber.Value)) { Data = payload };
    }

    // IncludeHashes needs only this prefix when the response writer can replay
    // the original payload. HashesInsteadOfData returns the full replacement.
    internal static byte[]? ProjectPayload(DataElement element, RequestHashOptions? negotiation, ProtocolHashingOptions configuration)
    {
        if (negotiation is { Schema: not 1 }) throw new InvalidDataException("Unsupported request hashing schema.");
        if (!configuration.Enabled || negotiation?.Requested != true ||
            element.DataElementType != DataElementType.ObjectGroupDataElementData)
            return null;
        var objects = ObjectGroupDataElement.ParseOpaqueViews(element);
        // BLOB/cache-injection forms have no inline Object Data binary item to hash.
        // A zero-length concatenation cannot represent an MS-PCCRC content range.
        if (objects.Any(o => o.Declaration.BlobReference is not null) ||
            objects.All(o => o.Content.Length == 0)) return null;
        if (objects.Any(o => o.Declaration.ObjectGuid.IsNull || o.Declaration.DataSize != (ulong)o.Content.Length) ||
            objects.Select(o => (o.Declaration.ObjectGuid, o.Declaration.PartitionId)).Distinct().Count() != objects.Count)
            throw new InvalidDataException("Hashing requires unique object/partition identities and exact declared sizes.");
        var ordered = objects.OrderBy(o => o, ObjectOrder.Instance).Select(o => o.Content).ToArray();
        var hash = PccrcContentInformation.Create(ordered, configuration.ServerSecret);
        var writer = new BinaryWriterEx();
        new DataElementWireHash(1, hash).Serialize(writer);
        if (negotiation.HashesInsteadOfData)
        {
            // Preserve the declaration and optional metadata bytes exactly. Only data records change.
            var reader = new BinaryReaderEx(element.Data!);
            SkipCompound(reader, StreamObjectTypeHeaderStart.ObjectGroupDeclarations, StreamObjectTypeHeaderEnd.ObjectGroupDeclarations);
            var position = reader.Position;
            var header = StreamObjectHeaderStart.Parse(reader);
            if (header.Type == StreamObjectTypeHeaderStart.ObjectGroupMetadataDeclarations)
            {
                reader.Position = position;
                SkipCompound(reader, StreamObjectTypeHeaderStart.ObjectGroupMetadataDeclarations, StreamObjectTypeHeaderEnd.ObjectGroupMetadataDeclarations);
                header = StreamObjectHeaderStart.Parse(reader);
            }
            if (header.Type != StreamObjectTypeHeaderStart.ObjectGroupData || header.Compound != 1 || header.Length != 0)
                throw new InvalidDataException("Invalid object-group data header.");
            writer.WriteBytes(element.Data!.AsSpan(0, reader.Position));
            foreach (var obj in objects)
                new ObjectGroupExcludedData(obj.ObjectReferences, obj.CellReferences, (ulong)obj.Content.Length).Serialize(writer);
            new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.ObjectGroupData).Serialize(writer);
        }
        return writer.ToArray();
    }

    private static void SkipCompound(BinaryReaderEx reader, StreamObjectTypeHeaderStart type, StreamObjectTypeHeaderEnd endType)
    {
        var start = StreamObjectHeaderStart.Parse(reader);
        if (start.Type != type || start.Compound != 1 || start.Length != 0) throw new InvalidDataException("Invalid group header.");
        while (!StreamObjectHeaderEnd.IsNext(reader))
        {
            var child = StreamObjectHeaderStart.Parse(reader);
            if (child.Compound != 0) throw new InvalidDataException("Unexpected compound group child.");
            reader.Skip(child.Length);
        }
        if (StreamObjectHeaderEnd.Parse(reader).Type != endType) throw new InvalidDataException("Invalid group end.");
    }

    private sealed class ObjectOrder : IComparer<ObjectGroupObjectView>
    {
        public static ObjectOrder Instance { get; } = new();
        public int Compare(ObjectGroupObjectView a, ObjectGroupObjectView b)
        {
            var leftId = a.Declaration.ObjectGuid;
            var rightId = b.Declaration.ObjectGuid;
            int compare = leftId.Value.CompareTo(rightId.Value);
            if (compare != 0) return compare;
            Span<byte> left = stackalloc byte[16], right = stackalloc byte[16];
            leftId.Guid.TryWriteBytes(left); rightId.Guid.TryWriteBytes(right);
            compare = BinaryPrimitives.ReadUInt32LittleEndian(left).CompareTo(BinaryPrimitives.ReadUInt32LittleEndian(right));
            if (compare != 0) return compare;
            compare = BinaryPrimitives.ReadUInt16LittleEndian(left[4..]).CompareTo(BinaryPrimitives.ReadUInt16LittleEndian(right[4..]));
            if (compare != 0) return compare;
            compare = BinaryPrimitives.ReadUInt16LittleEndian(left[6..]).CompareTo(BinaryPrimitives.ReadUInt16LittleEndian(right[6..]));
            if (compare != 0) return compare;
            compare = left[8..].SequenceCompareTo(right[8..]);
            return compare != 0 ? compare : a.Declaration.PartitionId.CompareTo(b.Declaration.PartitionId);
        }
    }
}

/// <summary>Typed schema-1 hash prefix, MS-FSSHTTPB 2.2.1.12.6.6.</summary>
public sealed record DataElementWireHash(ulong Schema, byte[] ContentInformation)
{
    public void Serialize(BinaryWriterEx writer)
    {
        if (Schema != 1) throw new InvalidDataException("Data-element hashing schema must be 1.");
        ReadOnlySpan<byte> content = ContentInformation;
        int bodyLength = checked(Compact64bitInt.GetSerializedLength(Schema)
            + Compact64bitInt.GetSerializedLength((ulong)content.Length) + content.Length);
        StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.DataElementHash, bodyLength);
        Compact64bitInt.Write(writer, Schema);
        Compact64bitInt.Write(writer, (ulong)content.Length);
        writer.WriteBytes(content);
    }

    public static DataElementWireHash Deserialize(BinaryReaderEx reader)
    {
        var header = StreamObjectHeaderStart.Parse(reader);
        if (header.Type != StreamObjectTypeHeaderStart.DataElementHash || header.Compound != 0)
            throw new InvalidDataException("Invalid data-element hash header.");
        var body = new BinaryReaderEx(reader.ReadMemory(header.Length));
        var schema = Compact64bitInt.ReadValue(body);
        var content = BinaryItem.Deserialize(body).Content;
        if (schema != 1 || body.Remaining != 0) throw new InvalidDataException("Invalid data-element hash schema or length.");
        return new(schema, content);
    }
}

/// <summary>Cache-only excluded bytes, MS-FSSHTTPB 2.2.1.12.6.4. This is never materializable content.</summary>
public sealed record ObjectGroupExcludedData(IReadOnlyList<ExGuid> ObjectReferences, IReadOnlyList<CellId> CellReferences, ulong DataSize)
{
    public void Serialize(BinaryWriterEx writer)
    {
        // Stage the variable references so each list is enumerated only once.
        var body = new BinaryWriterEx();
        Compact64bitInt.Write(body, (ulong)ObjectReferences.Count);
        foreach (var reference in ObjectReferences) reference.Serialize(body);
        Compact64bitInt.Write(body, (ulong)CellReferences.Count);
        foreach (var cell in CellReferences) cell.Serialize(body);
        Compact64bitInt.Write(body, DataSize);
        StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.ObjectGroupObjectExcludedData, body.Length);
        body.CopyTo(writer);
    }

    public static ObjectGroupExcludedData Deserialize(BinaryReaderEx reader)
    {
        var header = StreamObjectHeaderStart.Parse(reader);
        if (header.Type != StreamObjectTypeHeaderStart.ObjectGroupObjectExcludedData || header.Compound != 0)
            throw new InvalidDataException("Invalid excluded-data header.");
        var body = new BinaryReaderEx(reader.ReadMemory(header.Length));
        var count = Compact64bitInt.ReadValue(body);
        if (count > 100_000 || count > (ulong)body.Remaining) throw new InvalidDataException("Excluded object reference limit exceeded.");
        var refs = new List<ExGuid>();
        for (ulong i = 0; i < count; i++) refs.Add(ExGuid.Deserialize(body));
        count = Compact64bitInt.ReadValue(body);
        if (count > 100_000 || count > (ulong)body.Remaining / 2) throw new InvalidDataException("Excluded cell reference limit exceeded.");
        var cells = new List<CellId>();
        for (ulong i = 0; i < count; i++) cells.Add(CellId.Deserialize(body));
        var size = Compact64bitInt.ReadValue(body);
        if (body.Remaining != 0) throw new InvalidDataException("Invalid excluded-data length.");
        return new(refs.AsReadOnly(), cells.AsReadOnly(), size);
    }
}
