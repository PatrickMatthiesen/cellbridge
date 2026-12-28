using System.Data.Common;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Storage;

namespace CellBridge.Lists.SqlServer;

internal sealed partial class EfListEngine
{
    private static DbContextOptions<SqlServerListDbContext> NormalizeOptions(DbContextOptions<SqlServerListDbContext> options) => SqlServerListDatabase.Normalize(options);
    private static PooledDbContextFactory<SqlServerListDbContext>? CreateContextFactory(DbContextOptions<SqlServerListDbContext> options) => null;
    private SqlServerListDbContext CreateContext() => new(_dbOptions);
    private Task<SqlServerListWorkspaceTransaction> OpenSessionAsync(Guid workspaceId, CancellationToken ct) =>
        SqlServerListWorkspaceTransaction.OpenAsync(_dbOptions, workspaceId, ct, _limits.StatementTimeout);
    private static Task<T> MapStoreFailuresAsync<T>(Func<Task<T>> operation, CancellationToken ct) => SqlServerListDatabase.MapFailuresAsync(operation, ct);

    private async Task EnsureHealthyAsync(CancellationToken ct)
    {
        await using var session = await OpenOperationSessionAsync(Guid.NewGuid(), ct);
        await session.CommitAsync(ct);
    }

    private async Task<SqlServerListWorkspaceTransaction> OpenOperationSessionAsync(Guid workspaceId, CancellationToken ct)
    {
        var session = await OpenSessionAsync(workspaceId, ct);
        try
        {
            await CheckConfigurationAsync(session.Context, ct);
            return session;
        }
        catch
        {
            await session.DisposeAsync();
            throw;
        }
    }

    private static Task ConfigureWorkspaceAsync(DbConnection connection, DbTransaction transaction, Guid workspaceId, CancellationToken ct) => Task.CompletedTask;
    private static Task<long> CanonicalJsonBytesAsync(SqlServerListDbContext db, string json, CancellationToken ct) =>
        Task.FromResult((long)Encoding.UTF8.GetByteCount(JsonNode.Parse(json)!.ToJsonString()));

    private static Task<long[]> CanonicalJsonBytesBatchAsync(SqlServerListDbContext db, string[] jsons, CancellationToken ct)
    {
        var result = new long[jsons.Length];
        for (var i = 0; i < jsons.Length; i++)
            result[i] = Encoding.UTF8.GetByteCount(JsonNode.Parse(jsons[i])!.ToJsonString());
        return Task.FromResult(result);
    }

    private static async Task<HashSet<(Guid ListId, Guid RecordId)>> LockBatchReferenceTargetsAsync(
        SqlServerListDbContext db, Guid workspaceId, (Guid TargetListId, Guid TargetRecordId)[] targets,
        CancellationToken ct)
    {
        if (targets.Length == 0) return [];
        var payload = JsonSerializer.Serialize(targets.Select(t => new { t.TargetListId, t.TargetRecordId }));
        var rows = await db.Database.SqlQuery<BatchReferenceTargetKey>($"""
            SELECT r.list_id AS [ListId], r.record_id AS [RecordId]
            FROM OPENJSON({payload}) WITH (
                TargetListId uniqueidentifier, TargetRecordId uniqueidentifier
            ) AS t
            JOIN cellbridge_lists.records AS r ON r.workspace_id = {workspaceId}
                AND r.list_id = t.TargetListId AND r.record_id = t.TargetRecordId
            """).ToListAsync(ct);
        return rows.Select(r => (r.ListId, r.RecordId)).ToHashSet();
    }

    private sealed class BatchReferenceTargetKey
    {
        public Guid ListId { get; init; }
        public Guid RecordId { get; init; }
    }
    private static Task<DateTimeOffset> ClockAsync(SqlServerListDbContext db, CancellationToken ct) => SqlServerListDatabase.ClockAsync(db, ct);

    private async Task<(long Bytes, bool Claimed)> ClaimIdentityAsync(SqlServerListDbContext db,
        Guid workspaceId, Guid listId, Guid recordId, string valuesJson, CancellationToken ct)
    {
        var bytes = await CanonicalJsonBytesAsync(db, valuesJson, ct);
        if (bytes > _limits.MaxRecordBytes) return (bytes, false);
        if (await db.RecordTombstones.AnyAsync(row => row.WorkspaceId == workspaceId && row.ListId == listId && row.RecordId == recordId, ct))
            return (bytes, false);
        db.RecordTombstones.Add(new RecordTombstoneRow { WorkspaceId = workspaceId, ListId = listId, RecordId = recordId });
        return (bytes, true);
    }

    private static async Task<HashSet<Guid>> LockReferenceTargetsAsync(SqlServerListDbContext db,
        Guid workspaceId, ReferenceAssignment[] ordered, Guid[] lockableFieldIds, CancellationToken ct)
    {
        if (lockableFieldIds.Length == 0) return [];
        var fields = lockableFieldIds.ToHashSet();
        var targets = JsonSerializer.Serialize(ordered.Where(reference => fields.Contains(reference.FieldId))
            .Select(reference => new { reference.FieldId, reference.TargetListId, reference.TargetRecordId }));
        // Keep each field paired with its exact target, including repeated targets.
        return await db.Database.SqlQuery<Guid>($"""
            SELECT t.FieldId AS [Value]
            FROM OPENJSON({targets}) WITH (
                FieldId uniqueidentifier, TargetListId uniqueidentifier, TargetRecordId uniqueidentifier
            ) AS t
            JOIN cellbridge_lists.records AS r ON r.workspace_id = {workspaceId}
                AND r.list_id = t.TargetListId AND r.record_id = t.TargetRecordId
            """).ToHashSetAsync(ct);
    }

    private static bool IsUniqueViolation(Exception ex) => ex is SqlException { Number: 2601 or 2627 } || ex.InnerException is not null && IsUniqueViolation(ex.InnerException);
    private static bool IsReferenceViolation(Exception ex) => ex is SqlException { Number: 547 } || ex.InnerException is not null && IsReferenceViolation(ex.InnerException);
    private static ListException InvalidStored() => new(ListFailure.Unavailable, "Persisted list state is invalid or changed during publication.");
    // The session already has its workspace context. Candidate reads use the immutable host anchor.
    private static Task ConfigureCandidateReadAsync(ListDbContext db, Guid workspaceId, OperationAuthorization authorization, CancellationToken ct) =>
        Task.CompletedTask;

    private Task LockRegistrationAsync(SqlServerListDbContext db, Guid workspaceId, bool template, CancellationToken ct) =>
        SqlServerListDatabase.LockAsync(db, template ? "CellBridge.Lists.Templates" : SqlServerListDatabase.WorkspaceLock(workspaceId), true, _limits, ct);
    private static Task<bool> TemplateDefinitionsEqualAsync(SqlServerListDbContext db, string left, string right, CancellationToken ct) =>
        Task.FromResult(JsonNode.DeepEquals(JsonNode.Parse(left), JsonNode.Parse(right)));

}
