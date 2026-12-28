using Microsoft.EntityFrameworkCore;

namespace CellBridge.Lists.SqlServer;

internal sealed partial class EfListEngine
{
    private sealed class DatabaseLocks(EfListEngine engine) : IListDatabaseLocks
    {
        public IQueryable<WorkspaceRow> LockedQuota(ListDbContext db, Guid workspaceId) =>
            db.Workspaces.FromSql($"SELECT * FROM cellbridge_lists.workspaces WITH (UPDLOCK) WHERE workspace_id={workspaceId}");

        public async Task AuthorizationAsync(ListDbContext db, Guid workspaceId, bool exclusive, bool mutation,
            OperationAuthorization? authorization, CancellationToken ct)
        {
            // Mutations coordinate with archive, restore and batches before taking list or record locks.
            // Built-in reads protect mutable grants. Host reads use the immutable workspace anchor.
            if (exclusive || mutation || authorization is null)
                await SqlServerListDatabase.LockAsync(db, SqlServerListDatabase.WorkspaceLock(workspaceId),
                    exclusive, engine._limits, ct);
            await engine.RequireAnchorAsync(db, workspaceId, authorization, authorization is not null, ct);
        }

        public Task QuotaAsync(ListDbContext db, Guid workspaceId, CancellationToken ct) =>
            LockedQuota(db, workspaceId).Select(row => row.WorkspaceId).SingleAsync(ct);

        // ListExclusiveAsync coordinates schema publication. The quota lock
        // serializes counter allocation and accounting until commit.
        public Task MutationAsync(ListDbContext db, Guid workspaceId, CancellationToken ct) => Task.CompletedTask;
        public Task CreateStateAsync(ListDbContext db, Guid workspaceId, Guid listId, CancellationToken ct) =>
            QuotaAsync(db, workspaceId, ct);

        private static string ListResource(Guid workspaceId, Guid listId) =>
            $"CellBridge.Lists.List:{workspaceId:N}:{listId:N}";

        public Task ListSharedAsync(ListDbContext db, Guid workspaceId, Guid listId, CancellationToken ct) =>
            SqlServerListDatabase.LockAsync(db, ListResource(workspaceId, listId), false, engine._limits, ct);
        public Task ListExclusiveAsync(ListDbContext db, Guid workspaceId, Guid listId, CancellationToken ct) =>
            SqlServerListDatabase.LockAsync(db, ListResource(workspaceId, listId), true, engine._limits, ct);

        public Task RecordAsync(ListDbContext db, Guid workspaceId, Guid listId, Guid recordId, bool deleteLock, CancellationToken ct)
        {
            if (recordId == Guid.Empty) return ListSharedAsync(db, workspaceId, listId, ct);
            // IntentExclusive is compatible with other record writers, but not a
            // page's Shared lock or schema publication. Lock even absent IDs so
            // simultaneous creates see the winner's receipt before validating.
            var list = ListResource(workspaceId, listId);
            var record = $"{list}:{recordId:N}";
            var timeout = (int)Math.Ceiling(engine._limits.StatementTimeout.TotalMilliseconds);
            return db.Database.ExecuteSqlAsync($"""
                DECLARE @result int;
                EXEC @result=sys.sp_getapplock @Resource={list}, @LockMode='IntentExclusive',
                    @LockOwner='Transaction', @LockTimeout={timeout};
                IF @result < 0 THROW 51000, 'CellBridge Lists schema lock failed.', 1;
                EXEC @result=sys.sp_getapplock @Resource={record}, @LockMode='Exclusive',
                    @LockOwner='Transaction', @LockTimeout={timeout};
                IF @result < 0 THROW 51000, 'CellBridge Lists record coordination failed.', 1;
                """, ct);
        }
    }
}
