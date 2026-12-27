namespace CellBridge.FssHttpB;

/// <summary>Structural reader for MS-ONESTORE 2.6.1 through 2.6.9.</summary>
internal static class OneNotePropertySet
{
    private const uint OsidStreamNotPresent = 0x80000000;
    private const uint ExtendedStreamsPresent = 0x40000000;
    private const int MaxNesting = 64;

    internal static void Validate(ObjectGroupObject obj, CellId cell, ExGuid defaultContext, ref int remainingProperties,
        Dictionary<uint, ReadOnlyMemory<byte>>? properties = null)
    {
        var reader = new BinaryReaderEx(obj.Content);
        var oids = ReadStream(reader, out var oidHeader);
        ReadOnlyMemory<byte> osids = default, contexts = default;
        bool hasContexts = (oidHeader & ExtendedStreamsPresent) != 0;
        if ((oidHeader & OsidStreamNotPresent) == 0)
        {
            osids = ReadStream(reader, out var osidHeader);
            if (osidHeader != (hasContexts ? ExtendedStreamsPresent : 0))
                throw new InvalidDataException("Inconsistent OneNote object-space stream flags.");
            if (hasContexts)
            {
                contexts = ReadStream(reader, out var contextHeader);
                if (contextHeader != 0)
                    throw new InvalidDataException("Invalid OneNote context stream flags.");
            }
        }
        else if (hasContexts)
        {
            throw new InvalidDataException("OneNote contexts require an object-space stream.");
        }

        Span<int> remainingReferences = stackalloc int[3] { oids.Length / 4, osids.Length / 4, contexts.Length / 4 };
        ReadSet(reader, remainingReferences, ref remainingProperties, 1, properties);
        foreach (int remaining in remainingReferences)
            if (remaining != 0) throw new InvalidDataException("Unused OneNote CompactID slots.");

        if (reader.Remaining != 0 && (reader.Remaining != (8 - reader.Position % 8) % 8 ||
            reader.RemainingSpan.ContainsAnyExcept((byte)0)))
            throw new InvalidDataException("Invalid OneNote property-set padding.");

        // MS-ONESTORE 2.7.8 pairs OIDs with the outer ordered GUID array.
        // The outer cell IDs retain both halves and both kinds of CompactID stream.
        if (oids.Length / 4 != obj.ObjectReferences.Count ||
            (osids.Length + contexts.Length) / 4 != obj.CellReferences.Count)
            throw new InvalidDataException("OneNote CompactID streams disagree with the outer reference arrays.");
        ValidateObjectSlots(oids, obj.ObjectReferences);
        ValidateCellSlots(obj.CellReferences, cell, defaultContext, osids, contexts);
    }

    private static ReadOnlyMemory<byte> ReadStream(BinaryReaderEx reader, out uint flags)
    {
        uint header = reader.ReadUInt32();
        flags = header & (OsidStreamNotPresent | ExtendedStreamsPresent);
        return reader.ReadMemory((int)(header & 0x00FFFFFF) * 4);
    }

    private static void ValidateObjectSlots(ReadOnlyMemory<byte> compactIds, IReadOnlyList<ExGuid> references)
    {
        if (references.Count == 0) return;
        var reader = new BinaryReaderEx(compactIds);
        var mapping = new Dictionary<uint, ExGuid>();
        foreach (var reference in references)
        {
            uint compactId = reader.ReadUInt32();
            if ((compactId == 0) != reference.IsNull)
                throw new InvalidDataException("OneNote object arrays disagree about a null reference slot.");
            if (compactId == 0) continue;
            if (!mapping.TryAdd(compactId, reference) && !mapping[compactId].Equals(reference))
                throw new InvalidDataException("Inconsistent OneNote CompactID object mapping.");
        }
    }

    private static void ValidateCellSlots(IReadOnlyList<CellId> references, CellId current, ExGuid defaultContext,
        ReadOnlyMemory<byte> osids, ReadOnlyMemory<byte> contexts)
    {
        if (references.Count == 0) return;
        var spaceSlots = new BinaryReaderEx(osids);
        var contextSlots = new BinaryReaderEx(contexts);
        var spaceMappings = new Dictionary<uint, CellId>();
        var contextMappings = new Dictionary<uint, CellId>();
        foreach (var target in references)
        {
            if (target.LongId.IsNull != target.ShortId.IsNull)
                throw new InvalidDataException("OneNote cell reference has only one ID half.");
            if (target.LongId.IsNull) continue;

            // MS-ONESTORE 2.1.5: a context reference stays in its object space,
            // while an object-space reference targets another space's default context.
            bool sameSpace = target.ShortId.Equals(current.ShortId);
            if (!sameSpace && !target.LongId.Equals(defaultContext))
                throw new InvalidDataException("OneNote object-space reference requires the target's default context.");
            uint slot = NextNonNull(sameSpace ? contextSlots : spaceSlots);
            var mappings = sameSpace ? contextMappings : spaceMappings;
            if (slot == 0 || !mappings.TryAdd(slot, target) && !mappings[slot].Equals(target))
                throw new InvalidDataException("Inconsistent OneNote CompactID cell mapping.");
        }
        if (NextNonNull(spaceSlots) != 0 || NextNonNull(contextSlots) != 0)
            throw new InvalidDataException("Unmapped OneNote CompactID cell reference.");
    }

    private static uint NextNonNull(BinaryReaderEx reader)
    {
        while (reader.Remaining != 0)
        {
            uint id = reader.ReadUInt32();
            if (id != 0) return id;
        }
        return 0;
    }

    private static void ReadSet(BinaryReaderEx reader, Span<int> references, ref int remainingProperties,
        int depth, Dictionary<uint, ReadOnlyMemory<byte>>? selected = null)
    {
        if (depth > MaxNesting || --remainingProperties < 0)
            throw new InvalidDataException("OneNote property-set traversal budget exceeded.");
        int count = reader.ReadUInt16();
        if (count > remainingProperties)
            throw new InvalidDataException("OneNote property-set traversal budget exceeded.");
        remainingProperties -= count;
        var ids = new BinaryReaderEx(reader.ReadMemory(count * 4));
        var seen = count > 1 ? new HashSet<uint>() : null;
        while (ids.Remaining != 0)
        {
            uint id = ids.ReadUInt32();
            if (seen is not null && !seen.Add(id & 0x03FFFFFF))
                throw new InvalidDataException("Duplicate OneNote property identifier.");
            uint type = PropertyType(id);
            if ((id & 0x80000000) != 0 && type != 0x2)
                throw new InvalidDataException("OneNote non-Boolean property has a Boolean value bit.");
            ReadOnlyMemory<byte> value = default;
            switch (type)
            {
                case 0x1 or 0x2: break;
                case >= 0x3 and <= 0x6: value = reader.ReadMemory(1 << (int)(type - 3)); break;
                case 0x7:
                    uint length = reader.ReadUInt32();
                    if (length >= 0x40000000) throw new InvalidDataException("Invalid OneNote property length.");
                    value = reader.ReadMemory((int)length);
                    break;
                case 0x8 or 0xA or 0xC:
                    ConsumeReferences(ref references[(int)(type - 8) / 2], 1);
                    break;
                case 0x9 or 0xB or 0xD:
                    ConsumeReferences(ref references[(int)(type - 9) / 2], reader.ReadUInt32());
                    break;
                case 0x10:
                    uint entries = reader.ReadUInt32();
                    if (entries == 0) break;
                    if (PropertyType(reader.ReadUInt32()) != 0x11 || entries > (uint)(reader.Remaining / 2) ||
                        entries > (uint)remainingProperties)
                        throw new InvalidDataException("Invalid OneNote array of property sets.");
                    for (uint i = 0; i < entries; i++)
                        ReadSet(reader, references, ref remainingProperties, depth + 1);
                    break;
                case 0x11:
                    ReadSet(reader, references, ref remainingProperties, depth + 1);
                    break;
                default: throw new NotSupportedException($"Unsupported OneNote property wire type 0x{type:X}.");
            }
            selected?.Add(id, value);
        }
    }

    private static uint PropertyType(uint id) => (id >> 26) & 0x1F;

    private static void ConsumeReferences(ref int remaining, uint count)
    {
        if (count > (uint)remaining) throw new InvalidDataException("OneNote property exhausts its CompactID stream.");
        remaining -= (int)count;
    }
}
