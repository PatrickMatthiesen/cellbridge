using System.Globalization;
using Microsoft.EntityFrameworkCore;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;
#else
namespace CellBridge.Lists.PostgreSql;
#endif

internal sealed partial class EfListEngine
{
    public async Task<ListDefinition> GetWriteDefinitionAsync(ListActor actor, Guid workspaceId, Guid listId,
        CancellationToken ct)
    {
        ValidateActor(actor);
        var authorization = await AuthorizeOperationAsync(actor, workspaceId,
            [(listId, ListAuthorizationAction.Read), (listId, ListAuthorizationAction.Write)], ct);
        return await InTransactionAsync(workspaceId, false, authorization,
            (db, connection, transaction) => ReadListDefinitionAsync(db, connection, transaction,
                workspaceId, listId, actor.Subject, ListAccess.Read | ListAccess.Write, ct, authorization), ct);
    }

    public async Task<string> GetExportVersionAsync(ListActor actor, Guid workspaceId, Guid listId, CancellationToken ct)
    {
        ValidateActor(actor);
        var authorization = await AuthorizeOperationAsync(actor, workspaceId,
            [(listId, ListAuthorizationAction.Read)], ct);
        return await InTransactionAsync(workspaceId, false, authorization, async (db, connection, transaction) =>
        {
            var definition = await ReadListDefinitionAsync(db, connection, transaction, workspaceId, listId,
                actor.Subject, ListAccess.Read, ct, authorization);
            // These counters advance transactionally with writes. Audit IDs can commit out of allocation order.
            var counters = await db.Workspaces.AsNoTracking().Where(row => row.WorkspaceId == workspaceId)
                .Select(row => new { row.AuditCount, row.SecurityAuditCount }).SingleAsync(ct);
            return string.Create(CultureInfo.InvariantCulture,
                $"{definition.SchemaVersion}/{definition.LifecycleVersion}/{counters.AuditCount}/{counters.SecurityAuditCount}");
        }, ct);
    }
}
