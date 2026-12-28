using System.Text;
using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.Shared;

internal sealed partial class RelationalDocumentRepository<TContext> where TContext : DbContext
{
    private async ValueTask<(int Count, long MetadataBytes, ulong PrunedThroughRevision)> PruneRevisionsAsync(
        TContext db, DocumentHead head, DocumentRevisionRecord? incoming, CancellationToken ct)
    {
        if (incoming is null || limits.RetainLatestRevisions is not { } retain || head.Counters.Revisions < retain)
            return (0, 0, head.PrunedThroughRevision);

        var (removable, revisions, deliveries) = await PlanRevisionPruningAsync(db, head, retain, ct);
        if (removable.Length == 0)
            return (0, 0, head.PrunedThroughRevision);

        // The incoming package becomes the head. The previous head's digest is
        // still protected if it occurs in the retained history or outbox.
        var liveDigests = new HashSet<string>(StringComparer.Ordinal) { incoming.Package.PackageDigest };
        var expired = removable.ToDictionary(number => number, number => revisions[number]);
        foreach (var (number, digest) in revisions)
            if (!expired.ContainsKey(number)) liveDigests.Add(digest);

        await CheckRetainedPackageIdentitiesAsync(db, head, revisions, expired, deliveries, ct);
        long bytes = 0;
        var prunedThrough = head.PrunedThroughRevision;
        foreach (var batch in removable.Chunk(PublicationReadBatchSize))
        {
            var rows = StoredRevisions(db, head).Where(row => batch.Contains(row.RevisionNumber))
                .TagWith("CellBridge revision retention: expired revisions").AsAsyncEnumerable();
            await foreach (var row in rows.WithCancellation(ct))
            {
                if (!expired.Remove(row.RevisionNumber, out var digest) || digest != row.PackageDigest)
                    throw new StorageCorruptionException("An expired revision disagrees with its projected key.");
                var revision = ReadRevisionRecord(head, row.RevisionNumber, row.PackageDigest, row.PackageIdentityHash, row.Json);
                // Insertion charges the canonical JSON's UTF-8 length.
                bytes = checked(bytes + Encoding.UTF8.GetByteCount(row.Json));
                prunedThrough = Math.Max(prunedThrough, revision.RevisionNumber);
                db.Set<RepositoryRevisionRow>().Remove(row);
            }
        }
        if (expired.Count != 0)
            throw new StorageCorruptionException("An expired revision is missing.");

        var id = head.ResourceId;
        var lifecycle = head.LifecycleGeneration;
        var indexes = db.Set<RepositoryPackageIndexRow>().Where(row => row.ResourceId == id && row.Lifecycle == lifecycle);
        // Read keys first so we do not materialize the potentially large indexes we keep.
        var digests = await indexes.Select(row => row.PackageDigest).ToArrayAsync(ct);
        if (digests.Any(digest => !DocumentPackage.IsValidSha256(digest)))
            throw new StorageCorruptionException("A package ZIP validation index has an invalid digest.");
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

    private static async Task CheckRetainedPackageIdentitiesAsync(TContext db, DocumentHead head,
        Dictionary<decimal, string> revisions, Dictionary<decimal, string> expired, List<DocumentDelivery> deliveries, CancellationToken ct)
    {
        // Full reads verify the expired head below. For retained heads and deliveries,
        // compare the same package and content version through their bound fingerprints.
        var expected = new Dictionary<decimal, string>();
        if (!expired.ContainsKey(head.LatestRevisionNumber))
            expected.Add(head.LatestRevisionNumber, PackageIdentityHash(head.Package, head.ContentVersion));
        foreach (var delivery in deliveries)
        {
            var number = (decimal)delivery.Package.RevisionNumber;
            var hash = PackageIdentityHash(delivery.Package, delivery.ContentVersion);
            if (revisions[number] != delivery.Package.PackageDigest ||
                (!expected.TryAdd(number, hash) && expected[number] != hash))
                throw new StorageCorruptionException("A delivery has no matching immutable application revision.");
        }
        foreach (var batch in expected.Keys.ToArray().Chunk(PublicationReadBatchSize))
        {
            var rows = StoredRevisions(db, head).Where(row => batch.Contains(row.RevisionNumber))
                .Select(row => new { row.RevisionNumber, row.PackageIdentityHash })
                .TagWith("CellBridge revision retention: protected packages").AsAsyncEnumerable();
            await foreach (var row in rows.WithCancellation(ct))
                if (!expected.Remove(row.RevisionNumber, out var hash) || row.PackageIdentityHash != hash)
                    throw new StorageCorruptionException("A retained package disagrees with the document head or outbox.");
        }
        if (expected.Count != 0)
            throw new StorageCorruptionException("A retained package is missing from the stored history.");
    }

    private static async ValueTask<int> CountRemovableRevisionsAsync(TContext db, DocumentHead head, int retain, CancellationToken ct)
    {
        // A staging reservation only needs a quota estimate. Use the existing
        // candidate window so each content batch avoids reading retained digests.
        var latest = (decimal)head.LatestRevisionNumber;
        var candidates = await StoredRevisions(db, head).Where(row => row.RevisionNumber <= latest)
            .OrderByDescending(row => row.RevisionNumber).Skip(retain - 1).Select(row => row.RevisionNumber).ToArrayAsync(ct);
        if (candidates.Length != head.Counters.Revisions - (retain - 1))
            throw new StorageCorruptionException("The revision count disagrees with the stored history.");
        var (pins, _) = await ReadRevisionPinsAsync(db, head, ct);
        return candidates.Count(number => !pins.Contains(number));
    }

    private static async ValueTask<(decimal[] Removable, Dictionary<decimal, string> Revisions, List<DocumentDelivery> Deliveries)>
        PlanRevisionPruningAsync(TContext db, DocumentHead head, int retain, CancellationToken ct)
    {
        // The incoming revision occupies one slot. Scan only keys and digests.
        var rows = await StoredRevisions(db, head).OrderByDescending(row => row.RevisionNumber)
            .Select(row => new { row.RevisionNumber, row.PackageDigest })
            .TagWith("CellBridge revision retention: revision keys").ToArrayAsync(ct);
        if (rows.Length == 0 || rows.Length != head.Counters.Revisions || rows[0].RevisionNumber != head.LatestRevisionNumber)
            throw new StorageCorruptionException("The revision count disagrees with the stored history.");
        if (head.Package is not { Root: not null } package || package.RevisionNumber != head.LatestRevisionNumber ||
            head.ContentVersion == 0 || rows[0].PackageDigest != package.PackageDigest)
            throw new StorageCorruptionException("The current package disagrees with the latest application revision.");
        ValidatePackage(head, package);
        var revisions = new Dictionary<decimal, string>(rows.Length);
        foreach (var row in rows)
            if (row.RevisionNumber < 1 || !DocumentPackage.IsValidSha256(row.PackageDigest) ||
                !revisions.TryAdd(row.RevisionNumber, row.PackageDigest))
                throw new StorageCorruptionException("An application revision has an invalid projected key.");

        var (pins, deliveries) = await ReadRevisionPinsAsync(db, head, ct);
        if (!pins.IsSubsetOf(revisions.Keys))
            throw new StorageCorruptionException("A revision pin is missing from the stored history.");
        return (rows.Skip(retain - 1).Select(row => row.RevisionNumber).Where(number => !pins.Contains(number)).ToArray(), revisions, deliveries);
    }

    private static IQueryable<RepositoryRevisionRow> StoredRevisions(TContext db, DocumentHead head) =>
        db.Set<RepositoryRevisionRow>().AsNoTracking().Where(row => row.ResourceId == head.ResourceId &&
            row.Lifecycle == head.LifecycleGeneration);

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
        if (head.Delivery is not null || head.Counters.PendingDeliveries != 0)
        {
            var rows = db.Set<RepositoryDeliveryRow>().Where(row => row.ResourceId == head.ResourceId)
                .Select(row => new { row.OperationId, row.Sequence, row.Json });
            await foreach (var row in rows.AsAsyncEnumerable().WithCancellation(ct))
            {
                var delivery = Decode<DocumentDelivery>(row.Json);
                if (delivery.ResourceId != head.ResourceId || delivery.LifecycleGeneration != head.LifecycleGeneration ||
                    delivery.OperationId != row.OperationId || delivery.Sequence != row.Sequence ||
                    delivery.Package is not { Root: not null } || delivery.ContentVersion == 0)
                    throw new StorageCorruptionException("An outbox entry disagrees with its stored identity.");
                ValidatePackage(head, delivery.Package);
                deliveries.Add(delivery);
                pins.Add(delivery.Package.RevisionNumber);
            }
            if (deliveries.Count != head.Counters.PendingDeliveries)
                throw new StorageCorruptionException("The delivery counter disagrees with the stored outbox.");
        }
        return (pins, deliveries);
    }
}
