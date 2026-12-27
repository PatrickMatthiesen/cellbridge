using System.Security.Cryptography;
using System.Text.Json;
using Microsoft.EntityFrameworkCore;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;

public sealed partial class SqlServerListEngine : IListChangeFeed
#else
namespace CellBridge.Lists.PostgreSql;

public sealed partial class PostgreSqlListEngine : IListChangeFeed
#endif
{
    public Task<ListChangePage> ReadListChangesAsync(ListActor actor, Guid workspaceId, Guid listId,
        ListChangeCheckpoint? checkpoint = null, int? limit = null, CancellationToken ct = default) =>
        _engine.ReadListChangesAsync(actor, workspaceId, listId, checkpoint, limit, ct);
}

internal sealed partial class EfListEngine : IListChangeFeed
{
    public Task<ListChangePage> ReadListChangesAsync(ListActor actor, Guid workspaceId, Guid listId,
        ListChangeCheckpoint? checkpoint = null, int? limit = null, CancellationToken ct = default)
    {
        int maximum = Math.Min(100, _limits.MaxPageSize);
        int size = limit ?? Math.Min(50, maximum);
        if (size < 1 || size > maximum) throw Validation("Invalid change page size.");
        if (checkpoint is not null && (checkpoint.WorkspaceId != workspaceId ||
            checkpoint.ListId != listId || checkpoint.Position < 0))
            throw Validation("Invalid change checkpoint.");

        return ReadAsync<ListChangePage>(actor, workspaceId, async (db, _, _, _, authorization) =>
        {
            await RequireAccessAsync(db, workspaceId, listId, actor.Subject, ListAccess.Read, ct, authorization);
            var scope = Convert.ToHexString(SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(
                new[] { Convert.ToHexString(ContinuationContextFingerprint(actor)), authorization?.Anchor.Scope })));
            if (checkpoint is not null && checkpoint.Scope != scope) throw Validation("Invalid change checkpoint.");

            var audit = db.AuditEvents.AsNoTracking().Where(row => row.WorkspaceId == workspaceId);
            var position = checkpoint?.Position ?? 0;
            var continuing = checkpoint is not null;
            var pending = audit.Where(e => e.Id > position);
            // Both providers lock this workspace's quota row before allocating an audit
            // identity. Another writer in the same workspace cannot commit past it.
            // Use the existing (workspace_id, id) key even when the list is quiet.
            var window = await db.Lists.AsNoTracking().Where(row => row.WorkspaceId == workspaceId &&
                    row.ListId == listId && row.ArchivedUtc == null)
                .Select(row => new
                {
                    Head = audit.OrderByDescending(e => e.Id).Select(e => e.Id).FirstOrDefault(),
                    Retained = position == 0 || audit.Any(e => e.Id == position),
                    // A revocation followed by a regrant invalidates the entire interval,
                    // even if the change is beyond the requested page. Read this with
                    // the high-water mark to avoid a separate permission-history query.
                    Reset = continuing && pending.Any(e =>
                        e.ListId == listId && (e.Action == "list.archive" || e.Action == "list.restore") ||
                        e.TargetSubject == actor.Subject && (e.ListId == listId && e.Action == "grant.set" ||
                            e.ListId == null && (e.Action == "membership.set" || e.Action == "membership.remove")))
                }).SingleOrDefaultAsync(ct) ?? throw NotFound();
            var next = new ListChangeCheckpoint(workspaceId, listId, scope, window.Head);
            if (checkpoint is null) return new([], next, false, false);
            if (!window.Retained || position > window.Head || window.Reset) return new([], null, false, true);
            if (position == window.Head) return new([], next, false, false);

            var rows = await pending.Where(e => e.Id <= window.Head && e.ListId == listId &&
                    (e.Action == "record.create" || e.Action == "record.update" || e.Action == "record.delete" ||
                     e.Action == "record.restore" || e.Action == "schema.publish" ||
                     e.Action == DiscussionStart || e.Action == DiscussionReply ||
                     e.Action == DiscussionResolve || e.Action == DiscussionReopen))
                .OrderBy(e => e.Id).Take(size + 1)
                .Select(e => new { e.Id, e.Action, e.RecordId, e.Revision, e.Utc }).ToListAsync(ct);
            bool more = rows.Count > size;
            if (more) next = next with { Position = rows[size - 1].Id };
            return new(rows.Take(size).Select(e => new ListChange(
                e.Action is DiscussionStart or DiscussionReply or DiscussionResolve or DiscussionReopen
                    ? "record.discussion" : e.Action, e.RecordId, e.Revision, e.Utc)).ToArray(),
                next, more, false);
        }, [(listId, ListAuthorizationAction.Read)], ct);
    }
}
