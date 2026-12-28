using Microsoft.EntityFrameworkCore;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;
#else
namespace CellBridge.Lists.PostgreSql;
#endif

internal sealed partial class EfListEngine
{
    /// <summary>Filters, exact typed ordering and keyset paging execute in the database. Only a page is materialized.</summary>
    public Task<RecordPage> QueryAsync(ListActor actor, Guid workspaceId, Guid listId, ListQuery query,
        CancellationToken ct = default)
    {
        ValidateActor(actor);
        return QueryAuthorizedAsync();

        async Task<RecordPage> QueryAuthorizedAsync()
        {
            var authorization = await AuthorizeOperationAsync(actor, workspaceId,
                [(listId, ListAuthorizationAction.Read)], ct);
            return await InTransactionAsync(workspaceId, false, authorization, async (db, connection, transaction) =>
            {
                var definition = await ReadListDefinitionAsync(db, connection, transaction, workspaceId, listId,
                    actor.Subject, ListAccess.Read, ct, authorization);
                ListValidation.ValidateQuery(definition, query, _limits);
                var materialized = await ComposeRecordPage(db, workspaceId, listId, definition, query).ToListAsync(ct);
                if (query.AfterRecordId is not null && materialized.Count == 0)
                    throw Validation("Page cursor is no longer present in this filtered list.");
                var rows = materialized.OfType<RecordRow>().ToList();
                var hasMore = rows.Count > query.Limit;
                if (hasMore) rows.RemoveAt(rows.Count - 1);
                var result = rows.Select(ToListRecord).ToArray();
                return new RecordPage(result, hasMore ? result[^1].Id : null, definition.SchemaVersion)
                { LifecycleVersion = definition.LifecycleVersion };
            }, ct);
        }
    }

    private static IQueryable<RecordRow?> ComposeRecordPage(ListDbContext db, Guid workspaceId, Guid listId,
        ListDefinition definition, ListQuery query)
    {
        var fields = definition.Fields.ToDictionary(field => field.Id);
        var records = ApplyFilters(db.Records.AsNoTracking()
            .Where(row => row.WorkspaceId == workspaceId && row.ListId == listId), fields, query);
        var sortFields = ListValidation.QuerySorts(query)
            .Select(sort => (Field: fields[sort.FieldId], sort.Descending)).ToArray();
        if (query.AfterRecordId is not { } cursor)
            return ApplyOrder(records, sortFields, query.Descending).Take(query.Limit + 1);

        var anchor = records.Where(row => row.RecordId == cursor);
        var page = PageAfterSort(records, anchor, sortFields, query.Descending, query.Limit + 1);
        return ApplyOrder(page!, sortFields, query.Descending);
    }
}
