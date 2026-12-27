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

        var (removable, pins, deliveries) = await PlanRevisionPruningAsync(db, head, ct);
        if (removable.Length == 0)
            return (0, 0, head.PrunedThroughRevision);

        // The incoming package becomes the head. The previous head's digest is
        // still protected if it occurs in the retained history or outbox.
        var liveDigests = new HashSet<string>(StringComparer.Ordinal) { incoming.Package.PackageDigest };
        var outbox = deliveries.ToLookup(delivery => (decimal)delivery.Package.RevisionNumber);
        var expired = removable.ToHashSet();
        long bytes = 0;
        var prunedThrough = head.PrunedThroughRevision;
        var rowCount = 0;
        var foundLatest = false;
        await foreach (var row in StoredRevisions(db, head).AsNoTracking().AsAsyncEnumerable().WithCancellation(ct))
        {
            rowCount++;
            var revision = Decode<DocumentRevisionRecord>(row.Json);
            if (row.RevisionNumber < 1 || revision.RevisionNumber != row.RevisionNumber ||
                revision.ResourceId != head.ResourceId || revision.LifecycleGeneration != head.LifecycleGeneration ||
                revision.Package is not { Root: not null } package || package.RevisionNumber != revision.RevisionNumber)
                throw new StorageCorruptionException("An application revision disagrees with its stored identity.");
            ValidatePackage(head, package);
            if (revision.RevisionNumber == head.LatestRevisionNumber)
            {
                if (package != head.Package || revision.ContentVersion != head.ContentVersion)
                    throw new StorageCorruptionException("The current package disagrees with the latest application revision.");
                foundLatest = true;
            }
            if (!expired.Remove(row.RevisionNumber))
            {
                pins.Remove(row.RevisionNumber);
                foreach (var delivery in outbox[row.RevisionNumber])
                    if (delivery.Package != package || delivery.ContentVersion != revision.ContentVersion)
                        throw new StorageCorruptionException("A delivery has no matching immutable application revision.");
                liveDigests.Add(package.PackageDigest);
                continue;
            }
            // The row was charged at insertion using this canonical JSON's UTF-8 length.
            bytes = checked(bytes + Encoding.UTF8.GetByteCount(row.Json));
            prunedThrough = Math.Max(prunedThrough, revision.RevisionNumber);
            db.Set<RepositoryRevisionRow>().Remove(row);
        }
        if (rowCount != head.Counters.Revisions || expired.Count != 0 || pins.Count != 0 || !foundLatest)
            throw new StorageCorruptionException("The revision count or pins disagree with the stored history.");

        var id = head.ResourceId;
        var lifecycle = head.LifecycleGeneration;
        var indexes = db.Set<RepositoryPackageIndexRow>().Where(row => row.ResourceId == id && row.Lifecycle == lifecycle);
        // Read keys first so we do not materialize the potentially large indexes we keep.
        var digests = await indexes.Select(row => row.PackageDigest).ToArrayAsync(ct);
        var unreferenced = digests.Where(digest => !liveDigests.Contains(digest));
        var indexesToRemove = await PrefetchAsync(db, indexes, unreferenced, batch => row => batch.Contains(row.PackageDigest),
            row => row.PackageDigest, row => row.ResourceId == id && row.Lifecycle == lifecycle, "expired-package-indexes",
            ct, includeTracked: false);
        foreach (var (digest, row) in indexesToRemove)
        {
            if (row is null || Decode<ValidatedZipIndex>(row.Json).PackageDigest != digest)
                throw new StorageCorruptionException("An expired package ZIP validation index disagrees with its stored key.");
            bytes = checked(bytes + Encoding.UTF8.GetByteCount(row.Json));
            db.Set<RepositoryPackageIndexRow>().Remove(row);
        }
        return (removable.Length, bytes, prunedThrough);
    }

    private async ValueTask<(decimal[] Removable, HashSet<decimal> Pins, List<DocumentDelivery> Deliveries)>
        PlanRevisionPruningAsync(TContext db, DocumentHead head, CancellationToken ct)
    {
        if (limits.RetainLatestRevisions is not { } retain || head.Counters.Revisions < retain)
            return ([], [], []);

        // The incoming revision occupies one slot. Planning needs only revision numbers and pins.
        var older = await StoredRevisions(db, head).OrderByDescending(row => row.RevisionNumber).Skip(retain - 1)
            .Select(row => row.RevisionNumber).ToArrayAsync(ct);
        if (older.Length != head.Counters.Revisions - (retain - 1))
            throw new StorageCorruptionException("The revision count disagrees with the stored history.");

        var (pins, deliveries) = await ReadRevisionPinsAsync(db, head, ct);
        return (older.Where(number => !pins.Contains(number)).ToArray(), pins, deliveries);
    }

    private static IQueryable<RepositoryRevisionRow> StoredRevisions(TContext db, DocumentHead head)
    {
        var latest = (decimal)head.LatestRevisionNumber;
        return db.Set<RepositoryRevisionRow>().Where(row => row.ResourceId == head.ResourceId &&
            row.Lifecycle == head.LifecycleGeneration && row.RevisionNumber <= latest);
    }

    private static async Task<(HashSet<decimal> Pins, List<DocumentDelivery> Deliveries)>
        ReadRevisionPinsAsync(TContext db, DocumentHead head, CancellationToken ct)
    {
        var pins = new HashSet<decimal>();
        var deliveries = new List<DocumentDelivery>();
        if (head.Counters.WholeFileSaveReceipts > 0 || head.Counters.RestoreReceipts > 0)
        {
            var wholeFileCount = 0;
            var restoreCount = 0;
            var receipts = db.Set<RepositoryReceiptRow>().Where(row => row.ResourceId == head.ResourceId &&
                row.Lifecycle == head.LifecycleGeneration && (row.Family == (int)SaveOperationFamily.WholeFile ||
                    row.Family == (int)SaveOperationFamily.Restore)).Select(row => new { row.Family, row.Json });
            await foreach (var row in receipts.AsAsyncEnumerable().WithCancellation(ct))
            {
                var receipt = Decode<DocumentOperationReceipt>(row.Json);
                if ((int)receipt.Operation.Family != row.Family || receipt.Operation.LifecycleGeneration != head.LifecycleGeneration)
                    throw new StorageCorruptionException("A revision pin disagrees with its stored operation receipt identity.");
                pins.Add(receipt.RevisionNumber);
                if (receipt.Operation.Family == SaveOperationFamily.WholeFile) wholeFileCount++;
                else restoreCount++;
            }
            if (wholeFileCount != head.Counters.WholeFileSaveReceipts || restoreCount != head.Counters.RestoreReceipts)
                throw new StorageCorruptionException("The revision receipt counters disagree with the stored pins.");
        }
        if (head.Counters.PendingDeliveries > 0)
        {
            var rows = db.Set<RepositoryDeliveryRow>().Where(row => row.ResourceId == head.ResourceId)
                .Select(row => new { row.OperationId, row.Sequence, row.Json });
            await foreach (var row in rows.AsAsyncEnumerable().WithCancellation(ct))
            {
                var delivery = Decode<DocumentDelivery>(row.Json);
                if (delivery.ResourceId != head.ResourceId || delivery.LifecycleGeneration != head.LifecycleGeneration ||
                    delivery.OperationId != row.OperationId || delivery.Sequence != row.Sequence || delivery.Package is null)
                    throw new StorageCorruptionException("An outbox entry disagrees with its stored identity.");
                deliveries.Add(delivery);
                pins.Add(delivery.Package.RevisionNumber);
            }
            if (deliveries.Count != head.Counters.PendingDeliveries)
                throw new StorageCorruptionException("The delivery counter disagrees with the stored outbox.");
        }
        return (pins, deliveries);
    }
}
