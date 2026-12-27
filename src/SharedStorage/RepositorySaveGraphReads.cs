using System.Collections.Immutable;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.Shared;

internal sealed partial class RelationalDocumentRepository<TContext> where TContext : DbContext
{
    private async Task<SaveGraphRead> ReadSaveGraphAsync(TContext db, IndexedGraphScope scope,
        ImmutableArray<IndexedObjectBinding> bindings, ImmutableArray<IndexedStorageMapping> mappings,
        SaveGraphReadRequest request, CancellationToken cancellationToken)
    {
        ExtendedId[] submittedIds = request.SubmittedElementIds.IsDefaultOrEmpty ? [] : request.SubmittedElementIds.Distinct().ToArray();
        SerialId[] mappingSerials = request.MappingSerials.IsDefaultOrEmpty ? [] : request.MappingSerials.Distinct().ToArray();
        var groupIds = bindings.Select(binding => binding.GroupElement).Distinct().ToArray();
        var objects = ImmutableArray.CreateBuilder<IndexedObjectDefinition>();
        foreach (var batch in groupIds.Select(ElementKey).Distinct(StringComparer.Ordinal).Chunk(256))
            objects.AddRange(await ReadObjectDefinitionsAsync(db, scope, batch, cancellationToken));
        var currentObjects = objects.ToImmutable();
        var blobIds = currentObjects.Where(o => o.BlobElement is not null).Select(o => o.BlobElement!).Distinct().ToArray();
        var currentIds = groupIds.Concat(blobIds)
            .Concat(mappings.Where(mapping => !IsNull(mapping.Target)).Select(mapping => mapping.Target))
            .Distinct().ToArray();
        var allIds = submittedIds.Concat(currentIds).Distinct().ToArray();
        var elements = new Dictionary<ExtendedId, GraphElementState>();
        foreach (var batch in allIds.Chunk(256))
        {
            var keys = batch.Select(ElementKey).ToArray();
            var rows = await db.Set<RepositoryElementRow>().AsNoTracking().Where(row => row.ResourceId == scope.ResourceId &&
                row.Lifecycle == scope.LifecycleGeneration && row.Partition == scope.TargetPartition && keys.Contains(row.ElementKey))
                .Select(row => new { row.ElementKey, row.Json }).ToArrayAsync(cancellationToken);
            foreach (var row in rows)
            {
                var element = Decode<GraphElementState>(row.Json);
                if (ElementKey(element.Id) != row.ElementKey || !elements.TryAdd(element.Id, element))
                    throw new StorageCorruptionException("An indexed graph element disagrees with its identity or is duplicated.");
            }
        }

        var blobs = ImmutableArray.CreateBuilder<IndexedBlobMetadata>();
        foreach (var batch in blobIds.Select(ElementKey).Distinct(StringComparer.Ordinal).Chunk(256))
        {
            var rows = await db.Set<RepositoryGraphRow>().AsNoTracking().Where(row => row.ResourceId == scope.ResourceId &&
                row.Lifecycle == scope.LifecycleGeneration && row.Partition == scope.TargetPartition &&
                row.Kind == "blob" && batch.Contains(row.OwnerKey) && row.RecordKey == "")
                .Select(row => new { row.OwnerKey, row.Json }).ToArrayAsync(cancellationToken);
            foreach (var row in rows)
            {
                var blob = Decode<IndexedBlobMetadata>(row.Json);
                if (blob.Scope != scope || ElementKey(blob.ElementId) != row.OwnerKey)
                    throw new StorageCorruptionException("Indexed BLOB metadata disagrees with its key.");
                blobs.Add(blob);
            }
        }

        var claims = mappingSerials.Length == 0
            ? ImmutableArray<IndexedStorageMapping>.Empty
            : await MappingClaimsAsync(db, scope, mappingSerials, cancellationToken);

        return new(
            submittedIds.Where(elements.ContainsKey).Select(id => elements[id]).ToImmutableArray(),
            claims,
            currentIds.Where(elements.ContainsKey).Select(id => elements[id]).ToImmutableArray(),
            currentObjects)
        {
            CurrentBlobs = blobs.ToImmutable(),
        };
    }

    public ValueTask<IReadOnlyDictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>>> ReadGroupsAsync(
        IndexedGraphScope scope, IReadOnlyCollection<ExtendedId> groups, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(groups);
        cancellationToken.ThrowIfCancellationRequested();
        if (groups.Count == 0)
            return ValueTask.FromResult<IReadOnlyDictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>>>(
                ImmutableDictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>>.Empty);
        return ReadAsync<IReadOnlyDictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>>>(async db =>
        {
            var result = new Dictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>>();
            foreach (var batch in groups.Distinct().Chunk(256))
            {
                var ids = batch.ToDictionary(ElementKey, StringComparer.Ordinal);
                var objects = await ReadObjectDefinitionsAsync(db, scope, ids.Keys.ToArray(), cancellationToken);
                foreach (var definitions in objects.GroupBy(definition => definition.GroupElement))
                    result.Add(definitions.Key, definitions.ToImmutableArray());
                var missing = ids.Where(pair => !result.ContainsKey(pair.Value)).Select(pair => pair.Key).ToArray();
                if (missing.Length == 0) continue;

                // Empty groups have an element descriptor but no object rows. Read only
                // these descriptors in the same snapshot as the object definitions.
                var rows = await db.Set<RepositoryElementRow>().AsNoTracking().Where(row => row.ResourceId == scope.ResourceId &&
                    row.Lifecycle == scope.LifecycleGeneration && row.Partition == scope.TargetPartition && missing.Contains(row.ElementKey))
                    .Select(row => new { row.ElementKey, row.Json }).ToArrayAsync(cancellationToken);
                foreach (var key in missing)
                    result.Add(ids[key], default);
                foreach (var row in rows)
                {
                    var element = Decode<GraphElementState>(row.Json);
                    if (element.Id != ids[row.ElementKey])
                        throw new StorageCorruptionException("An indexed graph element disagrees with its identity.");
                    if (element.Type == (uint)DataElementType.ObjectGroupDataElementData)
                        result[element.Id] = [];
                }
            }
            return result;
        }, cancellationToken);
    }

    private static async Task<IEnumerable<IndexedObjectDefinition>> ReadObjectDefinitionsAsync(TContext db, IndexedGraphScope scope,
        string[] groupKeys, CancellationToken cancellationToken)
    {
        var rows = await db.Set<RepositoryGraphRow>().AsNoTracking().Where(row => row.ResourceId == scope.ResourceId &&
            row.Lifecycle == scope.LifecycleGeneration && row.Partition == scope.TargetPartition && row.Kind == "object" &&
            groupKeys.Contains(row.OwnerKey)).OrderBy(row => row.OwnerKey).ThenBy(row => row.RecordKey)
            .Select(row => new { row.OwnerKey, row.RecordKey, row.Json }).ToArrayAsync(cancellationToken);
        return rows.Select(row =>
        {
            var definition = Decode<IndexedObjectDefinition>(row.Json);
            if (definition.Scope != scope || row.OwnerKey != ElementKey(definition.GroupElement) ||
                row.RecordKey != definition.Ordinal.ToString("D10"))
                throw new StorageCorruptionException("An indexed object definition disagrees with its owner or key.");
            return definition;
        });
    }

    private static bool IsNull(ExtendedId id) => id.Guid == Guid.Empty && id.Value == 0;
}
