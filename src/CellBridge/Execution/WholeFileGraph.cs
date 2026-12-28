using System.Collections.Immutable;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Fresh immutable graph identities for a complete package, retaining its original file cell.</summary>
internal sealed class WholeFileGraph(IndexedCellId cell)
{
    private static ExGuid Fresh() => new(1, Guid.NewGuid());

    private readonly StorageManifestBuilder.StableIdentity identity = new(Fresh(), Fresh(), Fresh(), Fresh(),
        Fresh(), Fresh(), Fresh(), IndexedDocumentGraph.Restore(cell), Guid.NewGuid());

    internal ImmutableArray<IndexedMappingKey> MappingKeys =>
    [
        new(IndexedMappingKind.Manifest), new(IndexedMappingKind.Cell, Cell: cell),
        new(IndexedMappingKind.Revision, Revision: IndexedDocumentGraph.Capture(identity.RevisionId)),
    ];

    internal async ValueTask<(FsshttpbCellSubRequest Operation, DataElementPackage Package)> BuildAsync(
        ulong requestId, Stream bytes, ulong knowledge, IndexedPartitionSavePreparer.ValidatedWholeFile file,
        CancellationToken ct)
    {
        var imported = await FileContentPartitionBuilder.BuildChunkedQueryChangesResponseAsync(requestId, bytes,
            identity, knowledge, file.ValidatedZip?.ChunkBoundaries ?? [], ct);
        var index = ((QueryChangesSubResponseData)imported.SubResponses[0].Data!).StorageIndexExtendedGuid;
        var operation = new FsshttpbCellSubRequest(RequestTypes.PutChanges)
        { RequestId = requestId, Data = new PutChangesSubRequestData { StorageIndex = index } };
        return (operation, imported.DataElementPackage!);
    }

    // Office sends a delta against its last accepted manifest and cell. Retain the
    // unmodified client elements, including the groups that a later save may reuse.
    // Only the fresh revision manifest selects the rewritten file as the current root.
    internal async ValueTask<(FsshttpbCellSubRequest, DataElementPackage)> ReplaceFileRootAsync(
        ulong requestId, ulong knowledge, PreservedMacroFile file, PutChangesSubRequestData put,
        IReadOnlyDictionary<ExtendedId, DataElement> incoming, IReadOnlyList<StorageIndexMapping> updates,
        ExtendedId revision, CancellationToken ct)
    {
        var mapping = updates.SingleOrDefault(m => m.Revision is not null && IndexedDocumentGraph.Capture(m.Revision) == revision);
        if (mapping is null || !incoming.TryGetValue(IndexedDocumentGraph.Capture(mapping.Target), out var submitted))
            throw new InvalidDataException("A normalized macro save requires a new file revision.");
        var client = IndexedGraphRecords.ReadRevision(submitted);
        var (operation, generated) = await BuildAsync(requestId, file.Content, knowledge, file.File, ct);
        var replacement = (PutChangesSubRequestData)operation.Data!;
        replacement.ExpectedStorageIndex = put.ExpectedStorageIndex;
        replacement.Flags = put.Flags;
        replacement.AdditionalFlagsBits = put.AdditionalFlagsBits;

        var elements = new DataElementPackage();
        foreach (var element in incoming.Values)
            if (!element.DataElementExtendedGuid.Equals(put.StorageIndex) && !element.DataElementExtendedGuid.Equals(mapping.Target))
                elements.DataElements.Add(element);
        var groups = client.ObjectGroups.ToHashSet();
        foreach (var group in generated.DataElements.Where(e => e.DataElementType == DataElementType.ObjectGroupDataElementData))
            if (groups.Add(group.DataElementExtendedGuid)) elements.DataElements.Add(group);
        var manifest = generated.DataElements.Single(e => e.DataElementType == DataElementType.RevisionManifestDataElementData);
        var roots = client.Roots.Select(r => r.Root.Value == 2 && r.Root.Guid == StorageManifestBuilder.RootExtendedGuid
            ? r with { Object = identity.ObjectGuid } : r);
        elements.DataElements.Add(StorageManifestBuilder.BuildRevisionManifestDataElement(
            manifest.DataElementExtendedGuid, manifest.SerialNumber, client.Revision, client.BaseRevision, roots, groups));
        var index = generated.DataElements.Single(e => e.DataElementType == DataElementType.StorageIndexDataElementData);
        index.Data = StorageIndexPatch.Serialize(updates.Select(update => update == mapping
            ? update with { Target = manifest.DataElementExtendedGuid, Serial = manifest.SerialNumber } : update));
        elements.DataElements.Add(index);
        return (operation, elements);
    }
}
