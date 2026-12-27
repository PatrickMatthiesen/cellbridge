namespace CellBridge.FssHttpB;

public sealed record HistoricalGraphPublication(GenericPartitionGraphSnapshot Graph, ulong Knowledge);

/// <summary>Publishes historical cells through fresh immutable wrappers without changing their objects or ancestors.</summary>
public static class HistoricalGraphRestorer
{
    /// <summary>Creates a fresh revision wrapper whose objects remain in the selected base revision.</summary>
    public static DataElement BuildInheritedRevision(ExGuid elementId, SerialNumber serial,
        ExGuid revision, ExGuid baseRevision, IEnumerable<RevisionRootReference> roots)
    {
        var payload = new BinaryWriterEx();
        StreamObjectHeaderStart.WriteStart32Bit(payload, StreamObjectTypeHeaderStart.RevisionManifest,
            revision.GetSerializedLength() + baseRevision.GetSerializedLength());
        revision.Serialize(payload);
        baseRevision.Serialize(payload);
        foreach (var root in roots)
        {
            StreamObjectHeaderStart.WriteStart32Bit(payload, StreamObjectTypeHeaderStart.RevisionManifestRootDeclare,
                root.Root.GetSerializedLength() + root.Object.GetSerializedLength());
            root.Root.Serialize(payload);
            root.Object.Serialize(payload);
        }
        return new(DataElementType.RevisionManifestDataElementData, elementId, serial) { Data = payload.MoveToArray() };
    }

    public static HistoricalGraphPublication Rebase(GenericPartitionGraphSnapshot current,
        GenericPartitionGraphSnapshot selected, Guid serialNamespace, ulong knowledge, GenericGraphLimits? limits = null)
    {
        var elements = current.Elements.ToDictionary(e => e.DataElementExtendedGuid);
        foreach (var element in selected.Elements)
        {
            if (elements.TryGetValue(element.DataElementExtendedGuid, out var prior))
            {
                if (prior.DataElementType != element.DataElementType || !prior.SerialNumber.Equals(element.SerialNumber) ||
                    !(prior.Data ?? []).SequenceEqual(element.Data ?? []))
                    throw new InvalidDataException("Conflicting immutable historical data-element identity.");
            }
            else elements.Add(element.DataElementExtendedGuid, element);
        }
        var selectedIndex = selected.Elements.Single(e => e.DataElementExtendedGuid.Equals(selected.StorageIndex));
        var selectedMappings = StorageIndexMappingSerials.ReadMappings(selectedIndex.Data ?? []);
        var revisions = new Dictionary<ExGuid, StorageIndexMapping>();
        foreach (var index in elements.Values.Where(e => e.DataElementType == DataElementType.StorageIndexDataElementData))
            foreach (var mapping in StorageIndexMappingSerials.ReadMappings(index.Data ?? []))
            {
                if (mapping.Serial.Guid == serialNamespace) knowledge = Math.Max(knowledge, mapping.Serial.Value);
                if (mapping.Revision is { } revision)
                {
                    if (revisions.TryGetValue(revision, out var prior) && !prior.Target.Equals(mapping.Target))
                        throw new InvalidDataException("Conflicting immutable revision mapping.");
                    revisions[revision] = mapping;
                }
            }
        foreach (var element in elements.Values)
            if (element.SerialNumber.Guid == serialNamespace) knowledge = Math.Max(knowledge, element.SerialNumber.Value);

        // Retain every old index for immutable history and serial validation, but publish
        // only the selected index's revisions and the fresh wrappers in the new index.
        var selectedRevisions = selectedMappings
            .Where(mapping => mapping.Type == StreamObjectTypeHeaderStart.StorageIndexRevisionMapping)
            .ToDictionary(mapping => mapping.Revision!, mapping => mapping);
        SerialNumber NextSerial() => new(serialNamespace, checked(++knowledge));
        ExGuid NextId() => new(1, Guid.NewGuid());
        var mappings = new List<StorageIndexMapping>();
        var manifest = selectedMappings.SingleOrDefault(m => m.Type == StreamObjectTypeHeaderStart.StorageIndexManifestMapping);
        var selectsManifest = manifest is not null && !manifest.Target.IsNull;
        if (selectsManifest) mappings.Add(manifest!);
        foreach (var cell in selected.Cells)
        {
            var revision = NextId();
            var revisionElement = NextId();
            var serial = NextSerial();
            elements.Add(revisionElement, BuildInheritedRevision(revisionElement, serial,
                revision, selected.GetCurrentRevision(cell), selected.GetRevisionRoots(cell)));
            var mapping = new StorageIndexMapping(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping,
                revision, null, revisionElement, NextSerial());
            revisions.Add(revision, mapping);
            selectedRevisions.Add(revision, mapping);
            var cellManifest = StorageManifestBuilder.BuildCellManifestDataElement(NextId(), NextSerial(), revision);
            elements.Add(cellManifest.DataElementExtendedGuid, cellManifest);
            mappings.Add(new(StreamObjectTypeHeaderStart.StorageIndexCellMapping, null, cell, cellManifest.DataElementExtendedGuid, NextSerial()));
        }
        // An empty index selects no graph. Retained elements remain immutable,
        // but selecting old revision mappings would fabricate a nonempty graph.
        if (selectsManifest) mappings.AddRange(selectedRevisions.Values);
        var payload = new BinaryWriterEx();
        foreach (var mapping in mappings)
        {
            int length = (mapping.Cell?.GetSerializedLength() ?? 0)
                + (mapping.Revision?.GetSerializedLength() ?? 0)
                + mapping.Target.GetSerializedLength() + mapping.Serial.GetSerializedLength();
            StreamObjectHeaderStart.WriteStart32Bit(payload, mapping.Type, length);
            mapping.Cell?.Serialize(payload);
            mapping.Revision?.Serialize(payload);
            mapping.Target.Serialize(payload);
            mapping.Serial.Serialize(payload);
        }
        var indexId = NextId();
        elements.Add(indexId, new(DataElementType.StorageIndexDataElementData, indexId, NextSerial()) { Data = payload.MoveToArray() });
        return new(GenericPartitionGraphSnapshot.Create(elements.Values, indexId, limits), knowledge);
    }
}
