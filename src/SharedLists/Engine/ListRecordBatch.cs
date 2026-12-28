using System.Text.Json.Nodes;
using Microsoft.EntityFrameworkCore;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;

public sealed partial class SqlServerListEngine : IListRecordBatchMutations
#else
namespace CellBridge.Lists.PostgreSql;

public sealed partial class PostgreSqlListEngine : IListRecordBatchMutations
#endif
{
    public Task<ListRecordBatchResult> ApplyRecordBatchAsync(ListActor actor, Guid workspaceId, Guid listId,
        ListRecordBatchRequest request, CancellationToken ct = default) =>
        _engine.ApplyRecordBatchAsync(actor, workspaceId, listId, request, ct);
}

internal sealed partial class EfListEngine : IListRecordBatchMutations
{
    public async Task<ListRecordBatchResult> ApplyRecordBatchAsync(ListActor actor, Guid workspaceId, Guid listId,
        ListRecordBatchRequest request, CancellationToken ct = default)
    {
        ValidateActor(actor);
        ArgumentNullException.ThrowIfNull(request);
        if (listId == Guid.Empty) throw Validation("A list ID is required.");
        ListValidation.ValidateRecordBatch(request, _limits);
        var operations = request.Operations.Select(operation => operation with
        {
            Changes = operation.Changes?.Select(change => change with { Value = change.Value?.DeepClone() }).ToArray()
        }).ToArray();
        var patches = operations.Where(operation => operation.Operation == ListRecordBatchOperationKind.Patch).ToArray();
        var referenceFields = patches.SelectMany(operation => operation.Changes!)
            .Where(change => !change.Remove && change.Value is not null).Select(change => change.FieldId).ToHashSet();
        var access = patches.Length == 0 ? ListAccess.Write : ListAccess.Read | ListAccess.Write;
        var authorization = patches.Length == 0
            ? await AuthorizeOperationAsync(actor, workspaceId, [(listId, ListAuthorizationAction.Write)], ct)
            : await AuthorizeForListWithReferencesAsync(actor, workspaceId, listId,
                [ListAuthorizationAction.Read, ListAuthorizationAction.Write], referenceFields, ct);

        // A later operation can take record and reference locks after an earlier
        // one takes the quota lock. Exclude other workspace operations before
        // taking any of those locks to avoid reversing their usual lock order.
        return await InTransactionAsync(workspaceId, exclusiveAuthorization: true, authorization,
            async (db, connection, transaction) =>
            {
                var results = new ListRecordBatchItem[operations.Length];
                for (var index = 0; index < operations.Length; index++)
                {
                    ct.ThrowIfCancellationRequested();
                    var operation = operations[index];
                    var deleting = operation.Operation == ListRecordBatchOperationKind.Delete;
                    var context = await ReadMutationContextAsync(db, connection, transaction, workspaceId, listId,
                        operation.RecordId, actor.Subject, access, deleteLock: deleting, ct, authorization);
                    if (context.Definition.SchemaVersion != request.SchemaVersion)
                        throw Conflict("The current schema version is required.");
                    var current = RequireRecordRevision(context, operation.ExpectedRevision);
                    var revision = checked(current.Revision + 1);
                    if (deleting)
                    {
                        var deletedUtc = await ApplyRecordDeleteAsync(db, current, context, actor.Subject, ct);
                        await VerifyBatchPublicationAsync(db, current, revision, actor.Subject, deletedUtc, null, null, ct);
                    }
                    else
                    {
                        var updated = await ApplyRecordPatchAsync(db, connection, transaction, current, context,
                            operation.Changes!, actor.Subject, authorization, ct);
                        var fields = operation.Changes!.Select(change => change.FieldId)
                            .Concat(ChangedFields(current.Values, updated.Values)).ToHashSet();
                        await VerifyBatchPublicationAsync(db, current, revision, actor.Subject, updated.ModifiedUtc,
                            updated, fields, ct);
                    }
                    results[index] = new(current.Id, operation.Operation, revision);
                    // The next operation must load the ledger and edges as saved by this one.
                    db.ChangeTracker.Clear();
                }
                return new ListRecordBatchResult(request.SchemaVersion, results);
            }, ct, mutation: true);
    }

    private static async Task VerifyBatchPublicationAsync(ListDbContext db, ListRecord previous, long revision,
        string subject, DateTimeOffset utc, ListRecord? updated, HashSet<Guid>? patchFields, CancellationToken ct)
    {
        var snapshot = await ArchivedRevisions(db, previous.WorkspaceId, previous.ListId, previous.Id)
            .SingleOrDefaultAsync(row => row.Revision == previous.Revision, ct);
        if (snapshot is null || snapshot.SchemaVersion != previous.SchemaVersion || snapshot.Number != previous.Number ||
            snapshot.CreatedUtc != previous.CreatedUtc || snapshot.ModifiedUtc != previous.ModifiedUtc ||
            snapshot.CreatedBy != previous.CreatedBy || snapshot.ModifiedBy != previous.ModifiedBy ||
            !JsonNode.DeepEquals(ListJson.Object(snapshot.ValuesJson), previous.Values))
            throw InvalidPublication();

        var audit = await db.AuditEvents.AsNoTracking().SingleOrDefaultAsync(row => !row.Security &&
            row.WorkspaceId == previous.WorkspaceId && row.ListId == previous.ListId &&
            row.RecordId == previous.Id && row.Revision == revision, ct);
        var action = updated is null ? "record.delete" : "record.update";
        if (audit is null || audit.Actor != subject || audit.Utc != utc || audit.Action != action ||
            audit.TargetSubject is not null || audit.FieldIds.Length != (patchFields?.Count ?? 0) ||
            (patchFields is not null && !patchFields.SetEquals(audit.FieldIds)))
            throw InvalidPublication();

        var live = LiveRecord(db, previous.WorkspaceId, previous.ListId, previous.Id);
        if (updated is not null)
        {
            var stored = await live.SingleOrDefaultAsync(ct);
            if (stored is null || ToListRecord(stored, updated.Values) != updated ||
                !JsonNode.DeepEquals(ListJson.Object(stored.ValuesJson), updated.Values))
                throw InvalidPublication();
            return;
        }
        var deleted = await DeletedRecords(db, previous.WorkspaceId, previous.ListId)
            .SingleOrDefaultAsync(row => row.RecordId == previous.Id, ct);
        if (deleted is null || deleted.Revision != revision || deleted.Number != previous.Number ||
            deleted.DeletedBy != subject || deleted.DeletedUtc != utc ||
            await live.AnyAsync(ct))
            throw InvalidPublication();
    }
}
