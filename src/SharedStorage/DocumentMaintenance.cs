using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.Shared;

internal sealed record DocumentMaintenanceReport(long StoredBytes, long Documents, long Snapshots,
    long ReferencedObjects, long OrphanObjects, long OrphanBytes, bool Applied);

internal sealed class DocumentMaintenance<TContext>(IDocumentDatabase<TContext> database, IRepositoryDatabase<TContext> repositoryDatabase, StorageLimits? limits)
    where TContext : DbContext
{
    private readonly RelationalDocumentRepository<TContext> repository = new(repositoryDatabase, limits);
    public async Task<DocumentMaintenanceReport> CollectOrphansAsync(bool apply = false, bool quiescent = false, Action<string>? deleteFile = null,
        CancellationToken cancellationToken = default)
    {
        if (apply && !quiescent)
            throw new InvalidOperationException("Applying maintenance requires all readers and writers to be stopped.");
        try
        {
            await using var db = database.CreateContext();
            await using var transaction = await db.Database.BeginTransactionAsync(cancellationToken);
            await database.ConfigureAsync(db, cancellationToken);
            await database.CheckConfigurationAsync(db, cancellationToken);
            var normalizedIds = await repository.ValidateOfflineInventoryAsync(db, cancellationToken);
            var normalizedOwners = normalizedIds.ToHashSet();
            var references = new Dictionary<string, ContentHandle>(StringComparer.Ordinal);
            var descriptors = new Dictionary<string, ContentHandle>(StringComparer.Ordinal);
            await foreach (var row in db.Set<RepositoryReferenceRow>().AsNoTracking().AsAsyncEnumerable().WithCancellation(cancellationToken))
            {
                if (!normalizedOwners.Contains(row.ResourceId)) throw new StorageCorruptionException("A normalized content reference has no document owner.");
                if (row.ReferenceCount <= 0) throw new StorageCorruptionException("A normalized document content root has a non-positive reference count.");
                var handle = new ContentHandle(row.ObjectKey, row.Length, row.Sha256);
                if (descriptors.TryGetValue(handle.Key, out var other) && handle != other)
                    throw new StorageCorruptionException("Normalized document content metadata conflicts with another retained root.");
                descriptors[handle.Key] = handle;
                if (row.IsPending) continue;
                references[handle.Key] = handle;
            }
            var orphans = new List<ContentHandle>();
            long objectBytes = 0, objectCount = 0;
            await foreach (var row in db.Set<ObjectRow>().AsNoTracking().AsAsyncEnumerable().WithCancellation(cancellationToken))
            {
                var handle = new ContentHandle(row.ObjectKey, row.Length, row.Sha256);
                objectBytes = checked(objectBytes + row.Length);
                objectCount = checked(objectCount + 1);
                if (!references.Remove(handle.Key, out var expected)) orphans.Add(handle);
                else if (expected != handle)
                    throw new StorageCorruptionException("Referenced object metadata is corrupt.");
            }
            if (references.Count != 0)
                throw new StorageCorruptionException("Referenced objects are absent from the object inventory.");
            var receiptBytes = await db.Set<RecoveryReceiptRow>().SumAsync(row => (long?)DocumentSql.ByteLength(row.ReceiptJson), cancellationToken) ?? 0;
            var orphanBytes = orphans.Sum(handle => handle.Length);
            if (apply)
            {
                await repository.DiscardPendingReferencesAsync(db, cancellationToken);
                foreach (var keys in orphans.Select(orphan => orphan.Key).Chunk(256))
                {
                    if (deleteFile is not null)
                        foreach (var key in keys)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            deleteFile(key);
                        }
                    await db.Set<ChunkRow>().Where(row => keys.Contains(row.ObjectKey)).ExecuteDeleteAsync(cancellationToken);
                    await db.Set<ObjectRow>().Where(row => keys.Contains(row.ObjectKey)).ExecuteDeleteAsync(cancellationToken);
                }
                await db.SaveChangesAsync(cancellationToken);
            }
            var normalizedBytes = await RepositoryInventory.JsonBytesAsync(db, cancellationToken);
            await transaction.CommitAsync(CancellationToken.None);
            return new(checked(objectBytes + receiptBytes + normalizedBytes - (apply ? orphanBytes : 0)),
                normalizedIds.LongLength, 0, objectCount - orphans.Count, orphans.Count, orphanBytes, apply);
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { throw; }
        catch (Exception ex) when (database.IsDatabaseException(ex))
        { throw new StorageUnavailableException("Maintenance failed or its commit outcome is unknown. Inspect the store before retrying.", ex); }
    }
}
