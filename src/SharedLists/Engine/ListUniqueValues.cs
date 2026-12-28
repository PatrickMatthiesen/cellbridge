using System.Text;
using System.Text.Json.Nodes;
using Microsoft.EntityFrameworkCore;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;
#else
namespace CellBridge.Lists.PostgreSql;
#endif

internal sealed partial class EfListEngine
{
    private const int UniqueKeyBatchSize = 250;

    // The caller holds the workspace accounting lock, which serializes
    // changes to the unique index until commit.
    private static async Task ReconcileUniqueValuesAsync(ListDbContext db, ListDefinition definition,
        Guid recordId, JsonObject? before, JsonObject? after, CancellationToken ct)
    {
        var changes = GetUniqueChanges(definition.Fields.Where(field => field.Unique).ToArray(),
            recordId, before, after);
        var owners = await ReadUniqueOwnersAsync(db, definition, changes, ct);
        ApplyUniqueChanges(changes, owners);
        await WriteUniqueChangesAsync(db, definition, changes, ct);
    }

    private static UniqueChange[] GetUniqueChanges(ListField[] fields, Guid recordId, JsonObject? before, JsonObject? after)
    {
        var changes = new List<UniqueChange>();
        foreach (var field in fields)
        {
            var key = field.Id.ToString("D");
            var previous = before?[key]?.GetValue<string>();
            var current = after?[key]?.GetValue<string>();
            if (!StringComparer.Ordinal.Equals(previous, current))
                changes.Add(new(recordId, field.Id, previous, current));
        }
        return changes.ToArray();
    }

    private static async Task<Dictionary<(Guid FieldId, string Value), Guid>> ReadUniqueOwnersAsync(
        ListDbContext db, ListDefinition definition, IEnumerable<UniqueChange> changes, CancellationToken ct)
    {
        var owners = new Dictionary<(Guid FieldId, string Value), Guid>();
        var keys = changes.SelectMany(change => new[] { (change.FieldId, change.Before), (change.FieldId, change.After) })
            .Where(key => key.Item2 is not null).Select(key => (key.FieldId, Value: key.Item2!)).Distinct();
        foreach (var chunk in keys.Chunk(UniqueKeyBatchSize))
        {
            var (rows, parameters) = UniqueSqlRows(definition,
                chunk.Select(key => new object[] { key.FieldId, Encoding.UTF8.GetBytes(key.Value) }));
            var sql = $$"""
                SELECT u.record_id AS "RecordId", u.field_id AS "FieldId", u.value_key AS "ValueKey"
                FROM cellbridge_lists.record_unique_values AS u
                JOIN (VALUES {{rows}}) AS requested(field_id, value_key)
                  ON u.field_id = requested.field_id AND u.value_key = requested.value_key
                WHERE u.workspace_id = {0} AND u.list_id = {1}
                """;
            var stored = await db.Database.SqlQueryRaw<StoredUniqueKey>(sql, parameters).ToListAsync(ct);
            foreach (var item in stored)
                owners.Add((item.FieldId, Encoding.UTF8.GetString(item.ValueKey)), item.RecordId);
        }
        return owners;
    }

    private static void ApplyUniqueChanges(UniqueChange[] changes, Dictionary<(Guid FieldId, string Value), Guid> owners)
    {
        foreach (var change in changes)
        {
            if (change.Before is { } before && owners.TryGetValue((change.FieldId, before), out var owner) &&
                owner == change.RecordId)
                owners.Remove((change.FieldId, before));
            if (change.After is { } after && !owners.TryAdd((change.FieldId, after), change.RecordId))
                throw Conflict($"The unique field {change.FieldId:D} already has this value.");
        }
    }

    private static async Task WriteUniqueChangesAsync(ListDbContext db, ListDefinition definition,
        IEnumerable<UniqueChange> changes, CancellationToken ct)
    {
        foreach (var chunk in changes.Where(change => change.Before is not null).Chunk(UniqueKeyBatchSize))
        {
            var (rows, parameters) = UniqueSqlRows(definition,
                chunk.Select(change => new object[] { change.RecordId, change.FieldId }));
            var sql = $$"""
                DELETE FROM cellbridge_lists.record_unique_values
                WHERE workspace_id = {0} AND list_id = {1} AND EXISTS (
                    SELECT 1 FROM (VALUES {{rows}}) AS requested(record_id, field_id)
                    WHERE requested.record_id = record_unique_values.record_id
                      AND requested.field_id = record_unique_values.field_id)
                """;
            await db.Database.ExecuteSqlRawAsync(sql, parameters, ct);
        }

        foreach (var chunk in changes.Where(change => change.After is not null).Chunk(UniqueKeyBatchSize))
        {
            var (rows, parameters) = UniqueSqlRows(definition,
                chunk.Select(change => new object[] { change.RecordId, change.FieldId, Encoding.UTF8.GetBytes(change.After!) }),
                commonColumns: true);
            try
            {
                var sql = $$"""
                    INSERT INTO cellbridge_lists.record_unique_values (workspace_id, list_id, record_id, field_id, value_key)
                    VALUES {{rows}}
                    """;
                var count = await db.Database.ExecuteSqlRawAsync(sql, parameters, ct);
                if (count != chunk.Length) throw InvalidPublication();
            }
            catch (Exception ex) when (IsUniqueViolation(ex))
            {
                var fieldId = chunk[0].FieldId;
                throw chunk.All(change => change.FieldId == fieldId)
                    ? Conflict($"The unique field {fieldId:D} already has this value.")
                    : Conflict("A unique field already has this value.");
            }
        }
    }

    private static (string Rows, object[] Parameters) UniqueSqlRows(ListDefinition definition,
        IEnumerable<object[]> values, bool commonColumns = false)
    {
        var parameters = new List<object> { definition.WorkspaceId, definition.Id };
        var sql = new StringBuilder();
        foreach (var row in values)
        {
            if (sql.Length != 0) sql.Append(',');
            sql.Append(commonColumns ? "({0},{1}," : "(");
            foreach (var value in row)
            {
                sql.Append('{').Append(parameters.Count).Append("},");
                parameters.Add(value);
            }
            sql[^1] = ')';
        }
        return (sql.ToString(), parameters.ToArray());
    }

    private sealed record UniqueChange(Guid RecordId, Guid FieldId, string? Before, string? After);

    private sealed class StoredUniqueKey
    {
        public Guid RecordId { get; init; }
        public Guid FieldId { get; init; }
        public byte[] ValueKey { get; init; } = null!;
    }
}
