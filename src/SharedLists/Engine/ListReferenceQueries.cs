using System.Linq.Expressions;
using System.Text.Json.Nodes;
using Microsoft.EntityFrameworkCore;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;
#else
namespace CellBridge.Lists.PostgreSql;
#endif

internal sealed partial class EfListEngine
{
    public async Task<ReferenceLabel> ResolveReferenceAsync(ListActor actor, Guid workspaceId, Guid listId,
        Guid recordId, Guid fieldId, CancellationToken ct = default)
    {
        var result = await ResolveReferencesAsync(actor, workspaceId, listId, [new(recordId, fieldId)], ct);
        return result[0].Target ?? throw NotFound();
    }

    public async Task<IReadOnlyList<ReferenceResolution>> ResolveReferencesAsync(ListActor actor, Guid workspaceId,
        Guid listId, IReadOnlyList<ReferenceLookup> lookups, CancellationToken ct = default)
    {
        ValidateActor(actor);
        if (lookups is null || lookups.Count == 0) throw Validation("At least one reference lookup is required.");
        if (lookups.Count > _limits.MaxReferenceResolutions) throw Limit("Reference lookup count exceeds the configured limit.");
        var requested = lookups.ToArray();
        if (requested.Any(lookup => lookup.RecordId == Guid.Empty || lookup.FieldId == Guid.Empty))
            throw Validation("Reference lookups require a source record ID and field ID.");
        var fieldIds = requested.Select(lookup => lookup.FieldId).ToHashSet();
        var authorization = await AuthorizeForListWithReferencesAsync(actor, workspaceId, listId,
            [ListAuthorizationAction.Read], fieldIds, ct);
        return await InTransactionAsync<IReadOnlyList<ReferenceResolution>>(workspaceId, false, authorization,
            async (db, connection, transaction) =>
        {
            var source = await ReadListDefinitionAsync(db, connection, transaction, workspaceId, listId,
                actor.Subject, ListAccess.Read, ct, authorization);
            var fields = source.Fields.Where(field => field.Type == ListFieldType.Reference && fieldIds.Contains(field.Id))
                .ToDictionary(field => field.Id);
            if (fields.Count != fieldIds.Count) throw Validation("The reference field does not exist.");

            var targetListIds = fields.Values.Select(field => field.ReferenceListId!.Value).Distinct().ToArray();
            if (authorization is not null && targetListIds.Any(id => !authorization.Allows(id, ListAccess.Read)))
                throw NotFound();

            var targetLists = db.Lists.AsNoTracking().Where(row => row.WorkspaceId == workspaceId &&
                row.ArchivedUtc == null && targetListIds.Contains(row.ListId));
            if (authorization is null)
            {
                var grants = GrantsFor(db, actor.Subject).AsNoTracking();
                targetLists = targetLists.Where(list => grants.Any(grant => grant.WorkspaceId == list.WorkspaceId &&
                    grant.ListId == list.ListId && (grant.Access & (int)ListAccess.Read) != 0));
            }
            var definitions = await (from list in targetLists
                join schema in db.ListSchemas.AsNoTracking()
                    on new { list.WorkspaceId, list.ListId, list.SchemaVersion }
                    equals new { schema.WorkspaceId, schema.ListId, schema.SchemaVersion }
                select new { list.ListId, schema.Definition })
                .ToDictionaryAsync(row => row.ListId, row => ListJson.Deserialize<ListDefinition>(row.Definition), ct);
            if (definitions.Count != targetListIds.Length) throw NotFound();
            foreach (var field in fields.Values)
                if (field.ReferenceDisplayFieldId is { } display && definitions[field.ReferenceListId!.Value].Fields.All(x => x.Id != display))
                    throw Validation("The reference display field does not exist.");

            var sourceIds = requested.Select(lookup => lookup.RecordId).Distinct().ToArray();
            var sources = await db.Records.AsNoTracking()
                .Where(row => row.WorkspaceId == workspaceId && row.ListId == listId && sourceIds.Contains(row.RecordId))
                .Select(row => new { row.RecordId, row.ValuesJson })
                .ToDictionaryAsync(row => row.RecordId, row => ListJson.Object(row.ValuesJson), ct);
            var targetIds = new Guid?[requested.Length];
            var targets = new HashSet<(Guid ListId, Guid RecordId)>();
            for (var index = 0; index < requested.Length; index++)
            {
                var lookup = requested[index];
                if (!sources.TryGetValue(lookup.RecordId, out var values) ||
                    values[lookup.FieldId.ToString("D")] is not JsonValue reference) continue;
                var targetId = Guid.Parse(reference.GetValue<string>());
                targetIds[index] = targetId;
                targets.Add((fields[lookup.FieldId].ReferenceListId!.Value, targetId));
            }
            var labels = targets.Count == 0 ? [] : await ReadReferenceTargetsAsync(db, workspaceId, targets, ct);
            var result = new ReferenceResolution[requested.Length];
            for (var index = 0; index < requested.Length; index++)
            {
                var lookup = requested[index];
                var field = fields[lookup.FieldId];
                ReferenceLabel? label = null;
                if (targetIds[index] is { } targetId &&
                    labels.TryGetValue((field.ReferenceListId!.Value, targetId), out var target))
                {
                    var value = field.ReferenceDisplayFieldId is { } display ? target.Values[display.ToString("D")] : null;
                    label = new(targetId, target.Number, value?.DeepClone());
                }
                result[index] = new(lookup.RecordId, lookup.FieldId, targetIds[index], label);
            }
            return result;
        }, ct);
    }

    private static Task<Dictionary<(Guid, Guid), (long Number, JsonObject Values)>> ReadReferenceTargetsAsync(
        ListDbContext db, Guid workspaceId, HashSet<(Guid ListId, Guid RecordId)> targets, CancellationToken ct)
    {
        // Keep list and record IDs paired even when different lists reuse a record ID.
        // Each group becomes an indexed list match and a bound record-ID collection.
        var row = Expression.Parameter(typeof(RecordRow), "row");
        Expression? match = null;
        foreach (var list in targets.GroupBy(target => target.ListId))
        {
            var listId = list.Key;
            var ids = list.Select(target => target.RecordId).ToArray();
            var group = Substitute<Func<RecordRow, bool>>(record => record.ListId == listId && ids.Contains(record.RecordId), row);
            match = match is null ? group : Expression.OrElse(match, group);
        }
        return db.Records.AsNoTracking().Where(record => record.WorkspaceId == workspaceId)
            .Where(Expression.Lambda<Func<RecordRow, bool>>(match!, row))
            .Select(record => new { record.ListId, record.RecordId, record.Number, record.ValuesJson })
            .ToDictionaryAsync(record => (record.ListId, record.RecordId),
                record => (record.Number, ListJson.Object(record.ValuesJson)), ct);
    }
}
