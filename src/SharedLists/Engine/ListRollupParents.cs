using Microsoft.EntityFrameworkCore;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;
#else
namespace CellBridge.Lists.PostgreSql;
#endif

internal sealed partial class EfListEngine
{
    internal async Task VerifyRollupParentsAsync(ListActor actor, Guid workspaceId, Guid listId, long schemaVersion,
        IReadOnlyList<Guid> recordIds, CancellationToken ct)
    {
        ValidateActor(actor);
        if (recordIds is not { Count: > 0 } || schemaVersion <= 0)
            throw Validation("Parent record IDs and a positive schema version are required.");
        if (recordIds.Count > ListRollups.MaxParents) throw Limit("Parent record count exceeds the rollup limit.");
        var ids = recordIds.Distinct().ToArray();
        if (ids.Length != recordIds.Count || ids.Contains(Guid.Empty))
            throw Validation("Parent record IDs must be unique and nonempty.");

        var authorization = await AuthorizeOperationAsync(actor, workspaceId,
            [(listId, ListAuthorizationAction.Read)], ct);
        await InTransactionAsync(workspaceId, false, authorization, async (db, connection, transaction) =>
        {
            var definition = await ReadListDefinitionAsync(db, connection, transaction, workspaceId, listId,
                actor.Subject, ListAccess.Read, ct, authorization);
            if (definition.SchemaVersion != schemaVersion) throw Conflict("The list schema changed.");
            var count = await db.Records.CountAsync(row => row.WorkspaceId == workspaceId &&
                row.ListId == listId && ids.Contains(row.RecordId), ct);
            if (count != ids.Length) throw NotFound();
            return true;
        }, ct);
    }
}
