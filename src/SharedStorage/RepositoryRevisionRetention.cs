using System.Text;
using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.Shared;

internal sealed partial class RelationalDocumentRepository<TContext> where TContext : DbContext
{
    private async ValueTask<(int Count, long MetadataBytes, ulong PrunedThroughRevision)> PruneRevisionsAsync(
        TContext db, DocumentHead head, DocumentRevisionRecord? incoming, CancellationToken ct)
    {
        if (incoming is null)
            return (0, 0, head.PrunedThroughRevision);

        var removable = await PlanRevisionPruningAsync(db, head, ct);
        if (removable.Length == 0)
            return (0, 0, head.PrunedThroughRevision);

        var id = head.ResourceId;
        var lifecycle = head.LifecycleGeneration;
        var rows = await PrefetchAsync(db, StoredRevisions(db, head), removable, numbers => row => numbers.Contains(row.RevisionNumber),
            row => row.RevisionNumber, row => row.ResourceId == id && row.Lifecycle == lifecycle,
            "expired-revisions", ct, includeTracked: false);
        long bytes = 0;
        var prunedThrough = head.PrunedThroughRevision;
        foreach (var (number, row) in rows)
        {
            if (row is null || number < 1)
                throw new StorageCorruptionException("An expired revision has no valid stored row.");
            // The row was charged at insertion using this canonical JSON's UTF-8 length.
            bytes = checked(bytes + Encoding.UTF8.GetByteCount(row.Json));
            prunedThrough = Math.Max(prunedThrough, (ulong)number);
            db.Set<RepositoryRevisionRow>().Remove(row);
        }
        return (rows.Count, bytes, prunedThrough);
    }

    private async ValueTask<decimal[]> PlanRevisionPruningAsync(TContext db, DocumentHead head, CancellationToken ct)
    {
        if (limits.RetainLatestRevisions is not { } retain || head.Counters.Revisions < retain)
            return [];

        // The incoming revision occupies one slot. Planning needs only revision numbers and pins.
        var older = await StoredRevisions(db, head).OrderByDescending(row => row.RevisionNumber).Skip(retain - 1)
            .Select(row => row.RevisionNumber).ToArrayAsync(ct);
        if (older.Length != head.Counters.Revisions - (retain - 1))
            throw new StorageCorruptionException("The revision count disagrees with the stored history.");

        var pinned = await ReadRevisionPinsAsync(db, head, ct);
        return older.Where(number => !pinned.Contains(number)).ToArray();
    }

    private static IQueryable<RepositoryRevisionRow> StoredRevisions(TContext db, DocumentHead head)
    {
        var latest = (decimal)head.LatestRevisionNumber;
        return db.Set<RepositoryRevisionRow>().Where(row => row.ResourceId == head.ResourceId &&
            row.Lifecycle == head.LifecycleGeneration && row.RevisionNumber <= latest);
    }

    private static async Task<HashSet<decimal>> ReadRevisionPinsAsync(TContext db, DocumentHead head, CancellationToken ct)
    {
        var pins = new HashSet<decimal>();
        if (head.Counters.WholeFileSaveReceipts > 0 || head.Counters.RestoreReceipts > 0)
        {
            var receipts = db.Set<RepositoryReceiptRow>().Where(row => row.ResourceId == head.ResourceId &&
                row.Lifecycle == head.LifecycleGeneration && (row.Family == (int)SaveOperationFamily.WholeFile ||
                    row.Family == (int)SaveOperationFamily.Restore)).Select(row => new { row.Family, row.Json });
            await foreach (var row in receipts.AsAsyncEnumerable().WithCancellation(ct))
            {
                var receipt = Decode<DocumentOperationReceipt>(row.Json);
                if ((int)receipt.Operation.Family != row.Family || receipt.Operation.LifecycleGeneration != head.LifecycleGeneration)
                    throw new StorageCorruptionException("A revision pin disagrees with its stored operation receipt identity.");
                pins.Add(receipt.RevisionNumber);
            }
        }
        if (head.Counters.PendingDeliveries > 0)
        {
            var deliveries = db.Set<RepositoryDeliveryRow>().Where(row => row.ResourceId == head.ResourceId).Select(row => row.Json);
            await foreach (var json in deliveries.AsAsyncEnumerable().WithCancellation(ct))
            {
                var delivery = Decode<DocumentDelivery>(json);
                if (delivery.ResourceId != head.ResourceId || delivery.LifecycleGeneration != head.LifecycleGeneration)
                    throw new StorageCorruptionException("An outbox entry belongs to another document incarnation.");
                pins.Add(delivery.Package.RevisionNumber);
            }
        }
        return pins;
    }
}
