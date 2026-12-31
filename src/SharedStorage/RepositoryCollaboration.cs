using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.Shared;

internal sealed partial class RelationalDocumentRepository<TContext> : ICollaborationRepository where TContext : DbContext
{
    internal ValueTask<CollaborationState?> ReadRoomStateAsync(Guid resourceId, CancellationToken ct) =>
        ReadWithoutTransactionAsync(db => ReadCollaborationStateAsync(db, resourceId, ct), ct);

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
        ReadAsync(async db => await ReadCollaborationPagesAsync(db, resourceId, after,
            await ReadCollaborationStateAsync(db, resourceId, cancellationToken), forPoll: false, cancellationToken), cancellationToken);

    internal async ValueTask<CollaborationPoll?> ReadCollaborationPollAsync(Guid resourceId, CollaborationCursor? after,
        CancellationToken ct)
    {
        if (after is { } cursor)
        {
            var selected = await ReadWithoutTransactionAsync(db => database.ReadIdlePollAsync(db, resourceId, ct), ct);
            if (selected is null) return null;
            var room = CollaborationStateOf(selected.Room);
            if (room is null || room.Cursor == cursor)
                return Poll(selected, room is null ? CollaborationRead.Empty : new(room, false, [], []));
        }

        // A cold or changed poll reselects its grant, file and cursor in
        // a snapshot. Only the pages at the exact same cursor can be shared.
        var (row, pages) = await ReadRoomAsync<RepositoryPollRow?>(resourceId, after, forPoll: true, async db =>
        {
            var selected = await RepositoryPollRow.Query(db, resourceId).SingleOrDefaultAsync(ct);
            return (selected, CollaborationStateOf(selected?.Room));
        }, ct);
        return row is null ? null : Poll(row, pages);

        static CollaborationPoll? Poll(RepositoryPollRow selected, CollaborationRead pages)
        {
            var head = Head(selected.Head);
            return head.IsDeleted ? null : new(pages, head,
                selected.File is null ? null : ReadPartitionHead(head, selected.File).Knowledge);
        }
    }

    internal async ValueTask<CollaborationSnapshot> ReadCollaborationSnapshotAsync(Guid resourceId, CollaborationCursor? after,
        bool forPoll, CancellationToken ct)
    {
        var (control, pages) = await ReadRoomAsync<CollaborationControl?>(resourceId, after, forPoll, async db =>
        {
            // OCS checks schema ownership using live leases. The file save
            // itself still validates the full control state under its guard.
            var selected = await (from poll in RepositoryPollRow.Query(db, resourceId)
                from now in database.Clock(db)
                join row in db.Set<RepositoryCoordinationRow>() on poll.Head.ResourceId equals row.ResourceId into states
                from state in states.DefaultIfEmpty()
                select new { Poll = poll, Now = now, Coordination = state.Json })
                .AsNoTracking().SingleOrDefaultAsync(ct);
            if (selected is null || Head(selected.Poll.Head) is not { IsDeleted: false } head)
                return (null, null);
            var coordination = ReadCoordination(head, selected.Coordination);
            var file = selected.Poll.File;
            var selectedControl = new CollaborationControl(head, DateTime.SpecifyKind(selected.Now, DateTimeKind.Utc), coordination,
                file is null ? null : ReadPartitionHead(head, file).Knowledge);
            return (selectedControl, CollaborationStateOf(selected.Poll.Room));
        }, ct);
        return new(pages, control);
    }

    private readonly record struct PollPageKey(Guid Resource, CollaborationCursor? After, CollaborationCursor Target);
    private readonly Dictionary<PollPageKey, Task<CollaborationRead?>> readingPages = [];

    private async ValueTask<(T Selection, CollaborationRead Room)> ReadRoomAsync<T>(Guid resourceId,
        CollaborationCursor? after, bool forPoll, Func<TContext, Task<(T Selection, CollaborationState? State)>> select,
        CancellationToken ct)
    {
        while (true)
        {
            PollPageKey key = default;
            TaskCompletionSource<CollaborationRead?>? source = null;
            Task<CollaborationRead?>? pending = null;
            CollaborationRead? completed = null;
            try
            {
                (var selection, completed) = await ReadAsync<(T, CollaborationRead?)>(async db =>
                {
                    var (selected, state) = await select(db);
                    if (forPoll && state is not null && state.Cursor != after)
                    {
                        // Each caller selects its own head. A cursor fixes the
                        // page contents even if the grants have since changed.
                        key = new(resourceId, after, state.Cursor);
                        lock (readingPages)
                        {
                            if (readingPages.TryGetValue(key, out pending)) return (selected, null);
                            source = new(TaskCreationOptions.RunContinuationsAsynchronously);
                            readingPages.Add(key, source.Task);
                        }
                    }
                    return (selected, await ReadCollaborationPagesAsync(db, resourceId, after, state, forPoll, ct));
                }, ct);

                if (completed is not null) return (selection, completed);

                // Release the transaction and connection before waiting. If
                // the page reader failed or canceled, start a fresh snapshot.
                if (await pending!.WaitAsync(ct) is { } shared) return (selection, shared);
            }
            finally
            {
                if (source is not null)
                {
                    lock (readingPages) readingPages.Remove(key);
                    source.SetResult(completed);
                }
            }
        }
    }

    private async Task<CollaborationRead> ReadCollaborationPagesAsync(TContext db, Guid resourceId,
        CollaborationCursor? after, CollaborationState? room, bool forPoll, CancellationToken cancellationToken)
    {
        if (room is null) return CollaborationRead.Empty;

        var incremental = after is { } cursor && cursor.Epoch == room.Cursor.Epoch &&
            cursor.Version <= room.Cursor.Version && cursor.Version >= room.Cursor.Version - CollaborationChange.RetainedVersions;
        if (incremental && after == room.Cursor) return new(room, false, [], []);

        var pages = incremental
            ? database.CollaborationPagesAfter(db, resourceId, after!.Value.Version)
            : db.Set<RepositoryCollaborationPageRow>().Where(row => row.ResourceId == resourceId && row.Data != null);
        // The committed poll view never consumes private uploads or replay receipts.
        if (forPoll) pages = pages.Where(row => !row.Key.StartsWith("s:") && !row.Key.StartsWith("r:"));

        var records = new List<CollaborationRecord>();
        var removed = new List<string>();
        RepositoryCollaborationPageRow? header = null;
        List<ReadOnlyMemory<byte>>? recordPages = null;
        // Both providers use binary key collations for the validated ASCII keys.
        await foreach (var row in pages.AsNoTracking().OrderBy(row => row.Key).ThenBy(row => row.Page)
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
    }

    public ValueTask<bool> TryApplyCollaborationAsync(Guid resourceId, long expectedStateVersion, CollaborationChange change,
        CancellationToken cancellationToken = default) =>
        ExecuteWriteAsync(async db =>
        {
            // Two first joins can observe an absent room before a waiting
            // FOR UPDATE obtains the guard. Start the creation read after
            // taking the guard. Existing rooms use a cursor-checked UPDATE.
            IQueryable<RepositoryHeadRow> heads;
            if (change.Expected is null)
            {
                await database.GuardAsync(db, resourceId, cancellationToken);
                heads = db.Set<RepositoryHeadRow>().Where(h => h.ResourceId == resourceId);
            }
            else heads = database.GuardedHead(db, resourceId);
            var selected = await (from document in heads
                where !document.IsDeleted && document.StateVersion == expectedStateVersion
                join room in db.Set<RepositoryCollaborationRow>() on document.ResourceId equals room.ResourceId into rooms
                from room in rooms.DefaultIfEmpty()
                select new { Head = document, Room = room })
                .AsNoTracking().SingleOrDefaultAsync(cancellationToken);
            if (selected is null) return false;
            var head = Head(selected.Head);
            var current = CollaborationStateOf(selected.Room);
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
        return CollaborationStateOf(row);
    }

    private static CollaborationState? CollaborationStateOf(RepositoryCollaborationRow? row) =>
        row is null ? null : new(new(row.Epoch, row.Version), row.Lifecycle, checked((uint)row.ContentVersion),
            row.ExpiresUtc is { } expires ? DateTime.SpecifyKind(expires, DateTimeKind.Utc) : null);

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
            // Prune exactly the version that just left the retention window.
            // Include it once, even for a change that only advances the cursor.
            var oldest = nextVersion - CollaborationChange.RetainedVersions;
            foreach (var keys in changedKeys.Chunk(256).DefaultIfEmpty([]))
            {
                if (keys.Length == 0 && oldest <= 0) break;
                await storedPages.Where(row => keys.Contains(row.Key) ||
                    oldest > 0 && row.Version == oldest && row.Page == 0 && row.Data == null).ExecuteDeleteAsync(ct);
                oldest = 0;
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
