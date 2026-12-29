using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.Shared;

internal sealed partial class RelationalDocumentRepository<TContext> : ICollaborationRepository where TContext : DbContext
{
    public ValueTask<PendingCollaborationRead?> ReadPendingCollaborationAsync(Guid resourceId,
        CancellationToken cancellationToken = default) =>
        ReadAsync<PendingCollaborationRead?>(async db =>
        {
            var room = await ReadCollaborationStateAsync(db, resourceId, cancellationToken);
            if (room is not { Pending: true }) return null;

            var headers = db.Set<RepositoryCollaborationPageRow>().AsNoTracking()
                .Where(row => row.ResourceId == resourceId && row.Page == 0 && row.Data != null &&
                    row.Key.StartsWith(PendingCollaborationRead.MemberPrefix))
                .Select(row => row.Data!);
            DateTime? latest = null;
            await foreach (var header in headers.AsAsyncEnumerable().WithCancellation(cancellationToken))
                latest = PendingCollaborationRead.LatestExpiry(latest, header);
            return new(room, latest);
        }, cancellationToken);

    public ValueTask<CollaborationRead> ReadCollaborationAsync(Guid resourceId, CollaborationCursor? after,
        CancellationToken cancellationToken = default) =>
        ReadAsync(async db =>
        {
            var room = await ReadCollaborationStateAsync(db, resourceId, cancellationToken);
            if (room is null) return CollaborationRead.Empty;

            var incremental = after is { } cursor && cursor.Epoch == room.Cursor.Epoch &&
                cursor.Version <= room.Cursor.Version && cursor.Version >= room.Cursor.Version - CollaborationChange.RetainedVersions;
            if (incremental && after == room.Cursor) return new(room, false, [], []);

            var pages = db.Set<RepositoryCollaborationPageRow>().AsNoTracking().Where(row => row.ResourceId == resourceId);
            if (incremental)
            {
                var version = after!.Value.Version;
                pages = pages.Where(row => row.Version > version);
            }
            else
                pages = pages.Where(row => row.Data != null);

            var records = new List<CollaborationRecord>();
            var removed = new List<string>();
            RepositoryCollaborationPageRow? header = null;
            List<ReadOnlyMemory<byte>>? recordPages = null;
            // Both providers use binary key collations for the validated ASCII keys.
            await foreach (var row in pages.OrderBy(row => row.Key).ThenBy(row => row.Page)
                .AsAsyncEnumerable().WithCancellation(cancellationToken))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (header is null || !string.Equals(header.Key, row.Key, StringComparison.Ordinal))
                {
                    CompleteRecord();
                    if (row.Page != 0)
                        throw new StorageCorruptionException("A collaboration record is missing its header.");
                    header = row;
                    recordPages = null;
                    continue;
                }
                if (header.Data is null)
                    throw new StorageCorruptionException("A removed collaboration record still has pages.");
                if (row.Page != (recordPages?.Count ?? 0) + 1 || row.Version != header.Version || row.Data is null)
                    throw new StorageCorruptionException("A collaboration record has invalid pages.");
                (recordPages ??= []).Add(row.Data);
            }
            CompleteRecord();
            return new(room, !incremental, records, removed);

            void CompleteRecord()
            {
                if (header is null) return;
                if (header.Data is null)
                    removed.Add(header.Key);
                else
                    records.Add(new(header.Key, header.Data, recordPages is null ? [] : recordPages));
            }
        }, cancellationToken);

    public ValueTask<bool> TryApplyCollaborationAsync(Guid resourceId, long expectedStateVersion, CollaborationChange change,
        CancellationToken cancellationToken = default) =>
        MutateAsync(resourceId, async (db, row, _) =>
        {
            if (row is null || row.IsDeleted || row.StateVersion != expectedStateVersion) return false;
            var head = Head(row);
            var current = await ReadCollaborationStateAsync(db, resourceId, cancellationToken);
            return change.Matches(current, head, head.ContentVersion) &&
                await WriteCollaborationAsync(db, resourceId, current, change, cancellationToken);
        }, cancellationToken, shouldCommit: applied => applied);

    public async ValueTask<int> ExpireCollaborationAsync(DateTime utcNow, int limit,
        CancellationToken cancellationToken = default)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(limit);
        if (utcNow.Kind != DateTimeKind.Utc) throw new ArgumentException("The expiry cutoff must be UTC.", nameof(utcNow));
        try
        {
            await using var db = database.CreateContext();
            await using var transaction = await db.Database.BeginTransactionAsync(cancellationToken);
            await database.ConfigureAsync(db, cancellationToken);
            var expired = db.Set<RepositoryCollaborationRow>().Where(row => row.ExpiresUtc <= utcNow);
            var batch = expired.OrderBy(row => row.ExpiresUtc).ThenBy(row => row.ResourceId).Take(limit);
            var removed = await expired.Where(row => batch.Any(candidate => candidate.ResourceId == row.ResourceId &&
                candidate.Epoch == row.Epoch && candidate.Version == row.Version)).ExecuteDeleteAsync(cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            await transaction.CommitAsync(CancellationToken.None);
            return removed;
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { throw; }
        catch (Exception error) when (database.IsDatabaseException(error))
        { throw new StorageUnavailableException("Collaboration expiry failed.", error); }
    }

    private static async Task<CollaborationState?> ReadCollaborationStateAsync(TContext db, Guid resourceId, CancellationToken ct)
    {
        var row = await db.Set<RepositoryCollaborationRow>().AsNoTracking()
            .SingleOrDefaultAsync(row => row.ResourceId == resourceId, ct);
        return row is null ? null : new(new(row.Epoch, row.Version), row.Lifecycle, checked((uint)row.ContentVersion),
            row.ExpiresUtc is { } expires ? DateTime.SpecifyKind(expires, DateTimeKind.Utc) : null);
    }

    private static Task InvalidateCleanCollaborationAsync(TContext db, Guid resourceId, CancellationToken ct) =>
        db.Set<RepositoryCollaborationRow>().Where(row => row.ResourceId == resourceId && row.ExpiresUtc != null)
            .ExecuteDeleteAsync(ct);

    private static async Task<bool> WriteCollaborationAsync(TContext db, Guid resourceId, CollaborationState? current,
        CollaborationChange change, CancellationToken ct)
    {
        var rooms = db.Set<RepositoryCollaborationRow>();
        if (change.Next is not { } next)
        {
            // Matches checked the current cursor and any pending checkpoint.
            return await AtCursor(current!.Cursor).ExecuteDeleteAsync(ct) == 1;
        }
        if (current is not null)
        {
            // Claim the room row before changing pages. Expiry locks that row
            // before cascading to pages, and may have removed it since the read.
            var version = next.Cursor.Version;
            var contentVersion = (long)next.ContentVersion;
            var expires = next.ExpiresUtc;
            if (await AtCursor(current.Cursor).ExecuteUpdateAsync(update => update
                .SetProperty(row => row.Version, version)
                .SetProperty(row => row.ContentVersion, contentVersion)
                .SetProperty(row => row.ExpiresUtc, expires), ct) != 1)
                return false;
        }
        else
        {
            rooms.Add(new()
            {
                ResourceId = resourceId,
                Epoch = next.Cursor.Epoch,
                Version = next.Cursor.Version,
                Lifecycle = next.LifecycleGeneration,
                ContentVersion = next.ContentVersion,
                ExpiresUtc = next.ExpiresUtc,
            });
        }

        var nextVersion = next.Cursor.Version;
        var pages = db.Set<RepositoryCollaborationPageRow>();
        if (current is not null)
        {
            var storedPages = pages.Where(row => row.ResourceId == resourceId);
            var changedKeys = change.Records.Select(record => record.Key).Concat(change.Removed);
            foreach (var keys in changedKeys.Chunk(256))
                await storedPages.Where(row => keys.Contains(row.Key)).ExecuteDeleteAsync(ct);
            if (nextVersion > CollaborationChange.RetainedVersions)
            {
                var oldest = nextVersion - CollaborationChange.RetainedVersions;
                await storedPages.Where(row => row.Version <= oldest && row.Page == 0 && row.Data == null).ExecuteDeleteAsync(ct);
            }
        }
        foreach (var record in change.Records)
        {
            ct.ThrowIfCancellationRequested();
            AddPage(record.Key, 0, record.Header.ToArray());
            for (var i = 0; i < record.Pages.Count; i++)
                AddPage(record.Key, i + 1, record.Pages[i].ToArray());
        }
        foreach (var key in change.Removed) AddPage(key, 0, null);
        return true;

        IQueryable<RepositoryCollaborationRow> AtCursor(CollaborationCursor cursor) =>
            rooms.Where(row => row.ResourceId == resourceId && row.Epoch == cursor.Epoch && row.Version == cursor.Version);

        void AddPage(string key, int page, byte[]? data) => pages.Add(new()
        {
            ResourceId = resourceId, Key = key, Page = page, Version = nextVersion, Data = data,
        });
    }
}
