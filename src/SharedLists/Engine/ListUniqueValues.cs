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
    // The caller has serialized mutations to this record and locked workspace
    // accounting. Index the published values inside that same transaction.
    private static async Task ReconcileUniqueValuesAsync(ListDbContext db, ListDefinition definition,
        Guid recordId, JsonObject? before, JsonObject? after, CancellationToken ct)
    {
        foreach (var field in definition.Fields)
        {
            if (!field.Unique) continue;
            var key = field.Id.ToString("D");
            var previous = before?[key]?.GetValue<string>();
            var current = after?[key]?.GetValue<string>();
            if (StringComparer.Ordinal.Equals(previous, current)) continue;

            if (previous is not null)
                await db.Database.ExecuteSqlAsync($"""
                    DELETE FROM cellbridge_lists.record_unique_values
                    WHERE workspace_id={definition.WorkspaceId} AND list_id={definition.Id}
                        AND record_id={recordId} AND field_id={field.Id}
                    """, ct);
            if (current is null) continue;

            // UTF-8 represents the validated Unicode strings exactly and
            // avoids provider collation and trailing-space comparison rules.
            var bytes = Encoding.UTF8.GetBytes(current);
            try
            {
                await db.Database.ExecuteSqlAsync($"""
                    INSERT INTO cellbridge_lists.record_unique_values
                        (workspace_id, list_id, record_id, field_id, value_key)
                    VALUES ({definition.WorkspaceId}, {definition.Id}, {recordId}, {field.Id}, {bytes})
                    """, ct);
            }
            catch (Exception ex) when (IsUniqueViolation(ex))
            {
                throw Conflict($"The unique field {field.Id:D} already has this value.");
            }
        }
    }
}
