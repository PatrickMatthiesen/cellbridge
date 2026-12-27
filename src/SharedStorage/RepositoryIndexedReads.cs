using System.Collections.Immutable;
using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.Shared;

internal sealed partial class RelationalDocumentRepository<TContext> where TContext : DbContext
{
    public ValueTask<ImmutableArray<ExtendedId>> ReadVisibleElementIdsAsync(IndexedGraphScope scope, long publicationSequence,
        IReadOnlyCollection<ExtendedId> elementIds, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(elementIds);
        ArgumentOutOfRangeException.ThrowIfNegative(publicationSequence);
        cancellationToken.ThrowIfCancellationRequested();
        if (elementIds.Count == 0) return ValueTask.FromResult(ImmutableArray<ExtendedId>.Empty);
        return ReadAsync(async db =>
        {
            var current = await db.Set<RepositoryPartitionRow>().AsNoTracking().Where(row => row.ResourceId == scope.ResourceId &&
                row.Lifecycle == scope.LifecycleGeneration && row.Partition == scope.TargetPartition).Select(row => (long?)row.Sequence).SingleOrDefaultAsync(cancellationToken);
            if (current is null || publicationSequence > current) return ImmutableArray<ExtendedId>.Empty;
            var result = ImmutableArray.CreateBuilder<ExtendedId>();
            foreach (var batch in elementIds.Distinct().Chunk(256))
            {
                var requested = batch.ToDictionary(ElementKey, StringComparer.Ordinal);
                var keys = requested.Keys.ToArray();
                var intervals = db.Set<RepositoryVisibilityRow>().AsNoTracking().Where(row => row.ResourceId == scope.ResourceId &&
                    row.Lifecycle == scope.LifecycleGeneration && row.Partition == scope.TargetPartition && row.StartSequence <= publicationSequence);
                var candidates = intervals.Where(row => keys.Contains(row.ElementKey));
                // Historical lookup uses the latest start at or before the requested
                // sequence. An older interval cannot revive a subsequently retired ID.
                var visible = await (current == publicationSequence
                    ? candidates.Where(row => row.EndSequence == null)
                    : candidates.Where(row => (row.EndSequence == null || row.EndSequence > publicationSequence) &&
                        !intervals.Any(later => later.ElementKey == row.ElementKey && later.StartSequence > row.StartSequence)))
                    .Select(row => row.ElementKey).ToArrayAsync(cancellationToken);
                var found = visible.ToHashSet(StringComparer.Ordinal);
                if (found.Count != visible.Length)
                    throw new StorageCorruptionException("An element has overlapping visibility intervals.");
                foreach (var pair in requested)
                    if (found.Contains(pair.Key)) result.Add(pair.Value);
            }
            return result.ToImmutable();
        }, cancellationToken);
    }
    public ValueTask<ImmutableArray<GraphElementState>> ReadElementsAsync(IndexedGraphScope scope, IReadOnlyCollection<ExtendedId> ids,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(ids);
        cancellationToken.ThrowIfCancellationRequested();
        if (ids.Count == 0) return ValueTask.FromResult(ImmutableArray<GraphElementState>.Empty);
        return ReadWithoutTransactionAsync(async db =>
        {
            var result = ImmutableArray.CreateBuilder<GraphElementState>();
            foreach (var batch in ids.Distinct().Chunk(256))
            {
                var keys = batch.Select(ElementKey).ToArray();
                var json = await db.Set<RepositoryElementRow>().AsNoTracking().Where(row => row.ResourceId == scope.ResourceId &&
                    row.Lifecycle == scope.LifecycleGeneration && row.Partition == scope.TargetPartition && keys.Contains(row.ElementKey))
                    .Select(row => row.Json).ToArrayAsync(cancellationToken);
                result.AddRange(json.Select(Decode<GraphElementState>));
            }
            return result.ToImmutable();
        }, cancellationToken);
    }
    public ValueTask<ImmutableArray<IndexedBlobMetadata>> ReadBlobMetadataAsync(IndexedGraphScope scope, IReadOnlyCollection<ExtendedId> ids,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(ids);
        cancellationToken.ThrowIfCancellationRequested();
        if (ids.Count == 0) return ValueTask.FromResult(ImmutableArray<IndexedBlobMetadata>.Empty);
        return ReadWithoutTransactionAsync(async db =>
        {
            var result = ImmutableArray.CreateBuilder<IndexedBlobMetadata>();
            foreach (var batch in ids.Distinct().Chunk(256))
            {
                var keys = batch.Select(ElementKey).ToArray();
                var rows = await db.Set<RepositoryGraphRow>().AsNoTracking().Where(row => row.ResourceId == scope.ResourceId &&
                    row.Lifecycle == scope.LifecycleGeneration && row.Partition == scope.TargetPartition &&
                    row.Kind == "blob" && keys.Contains(row.OwnerKey) && row.RecordKey == "")
                    .Select(row => new { row.OwnerKey, row.Json }).ToArrayAsync(cancellationToken);
                foreach (var row in rows)
                {
                    var blob = Decode<IndexedBlobMetadata>(row.Json);
                    if (blob.Scope != scope || ElementKey(blob.ElementId) != row.OwnerKey)
                        throw new StorageCorruptionException("Indexed BLOB metadata disagrees with its key.");
                    result.Add(blob);
                }
            }
            return result.ToImmutable();
        }, cancellationToken);
    }
    public ValueTask<ImmutableArray<IndexedStorageMapping>> ReadMappingClaimsAsync(IndexedGraphScope scope, IReadOnlyCollection<SerialId> serials,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(serials);
        cancellationToken.ThrowIfCancellationRequested();
        if (serials.Count == 0) return ValueTask.FromResult(ImmutableArray<IndexedStorageMapping>.Empty);
        return ReadWithoutTransactionAsync(db => MappingClaimsAsync(db, scope, serials, cancellationToken), cancellationToken);
    }

    private static async Task<ImmutableArray<IndexedStorageMapping>> MappingClaimsAsync(TContext db, IndexedGraphScope scope,
        IReadOnlyCollection<SerialId> serials, CancellationToken cancellationToken)
    {
        var result = ImmutableArray.CreateBuilder<IndexedStorageMapping>();
        var claims = db.Set<RepositoryMappingClaimRow>().AsNoTracking().Where(row => row.ResourceId == scope.ResourceId &&
            row.Lifecycle == scope.LifecycleGeneration && row.Partition == scope.TargetPartition);
        foreach (var batch in serials.Distinct().Chunk(PublicationReadBatchSize))
        {
            cancellationToken.ThrowIfCancellationRequested();
            var guid = batch[0].Guid;
            IQueryable<RepositoryMappingClaimRow> selected;
            if (batch.All(key => key.Guid == guid))
            {
                var values = batch.Select(key => (decimal?)key.Value).ToArray();
                selected = claims.Where(row => row.SerialGuid == guid && values.Contains(row.SerialValue));
            }
            else selected = claims.Where(ClaimKeys(batch.Select(key => new ClaimWriteKey(key.Guid, key.Value)).ToArray()));
            var rows = await selected.Select(row => new { row.SerialGuid, row.SerialValue, row.Json }).ToArrayAsync(cancellationToken);
            foreach (var row in rows)
            {
                var mapping = Decode<IndexedStorageMapping>(row.Json);
                if (mapping.Scope != scope || mapping.Serial.Guid != row.SerialGuid || mapping.Serial.Value != row.SerialValue)
                    throw new StorageCorruptionException("A mapping claim disagrees with its indexed identity.");
                result.Add(mapping);
            }
        }
        return result.ToImmutable();
    }
}
