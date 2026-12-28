using System.Data.Common;
using System.Text.Json.Nodes;
using CellBridge.Lists;
using CellBridge.Lists.PostgreSql;
using CellBridge.Tests;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Npgsql;

namespace CellBridge.Lists.PostgreSql.Tests;

[Collection("lists-postgresql")]
public sealed class ListRecordBatchTests(ListDatabaseFixture database)
{
    [PostgreSqlFact]
    public async Task ReclaimsExpiredReceiptsWhenBatchNeedsQuota()
    {
        var workspace = await database.NewWorkspaceAsync("batch receipt pruning");
        await ListRecordBatchScenario.VerifyQuotaPrunesReceiptsAsync(database.Engine, workspace, database.AdminActor,
            limits => new PostgreSqlListEngine(database.RuntimeSource!, limits),
            () => database.GetWorkspaceBytesAsync(workspace), Expire);

        async Task Expire(Guid listId, Guid recordId)
        {
            await using var command = database.AdminSource!.CreateCommand("""
                UPDATE cellbridge_lists.create_receipts SET expires_utc=clock_timestamp()
                WHERE workspace_id=$1 AND list_id=$2 AND record_id=$3
                """);
            command.Parameters.Add(new NpgsqlParameter { Value = workspace });
            command.Parameters.Add(new NpgsqlParameter { Value = listId });
            command.Parameters.Add(new NpgsqlParameter { Value = recordId });
            Assert.Equal(1, await command.ExecuteNonQueryAsync());
        }
    }

    [PostgreSqlFact]
    public async Task ReadCommandBudgetsDoNotGrowWithRequestedRows()
    {
        var workspace = await database.NewWorkspaceAsync("list read budgets");
        var counter = new SqlCommandCounter();
        var engine = new PostgreSqlListEngine(new DbContextOptionsBuilder<PostgreSqlListDbContext>()
            .UseNpgsql(database.RuntimeSource!).AddInterceptors(counter).Options);
        await ListRecordBatchScenario.VerifyReadCommandBudgetsAsync(engine, workspace, database.AdminActor,
            () => counter.Count);
    }

    [PostgreSqlFact]
    public async Task EnforcesUniqueValuesInRequestOrder() =>
        await ListRecordBatchScenario.VerifyUniqueOrderingAsync(database.Engine,
            await database.NewWorkspaceAsync("ordered unique values"), database.AdminActor);

    [PostgreSqlFact]
    public async Task RollsBackBatchWithDuplicateAuditForRecordRevision()
    {
        var workspace = await database.NewWorkspaceAsync("duplicate batch audit");
        await ListRecordBatchScenario.VerifyDuplicateAuditRollbackAsync(database.Engine, workspace, database.AdminActor,
            SeedAudit);

        async Task SeedAudit(Guid listId, Guid recordId)
        {
            await using var command = database.AdminSource!.CreateCommand("""
                INSERT INTO cellbridge_lists.audit_events (workspace_id, utc, actor, action, list_id, record_id, revision)
                VALUES ($1, clock_timestamp(), $2, 'record.delete', $3, $4, 2)
                """);
            command.Parameters.Add(new NpgsqlParameter { Value = workspace });
            command.Parameters.Add(new NpgsqlParameter { Value = database.AdminActor.Subject });
            command.Parameters.Add(new NpgsqlParameter { Value = listId });
            command.Parameters.Add(new NpgsqlParameter { Value = recordId });
            Assert.Equal(1, await command.ExecuteNonQueryAsync());
        }
    }

    [PostgreSqlFact]
    public async Task RejectsCorruptAuditFromCommandInterceptor() =>
        await ListRecordBatchScenario.VerifyCommandInterceptionAsync(database.Engine,
            await database.NewWorkspaceAsync("batch command interception"), database.AdminActor,
            interceptor => new PostgreSqlListEngine(new DbContextOptionsBuilder<PostgreSqlListDbContext>()
                .UseNpgsql(database.RuntimeSource!).AddInterceptors(interceptor).Options));

    [PostgreSqlFact]
    public async Task PublishesConditionalBatchWithHistoryAndFeed() =>
        await ListRecordBatchScenario.VerifyAsync(database.Engine, await database.NewWorkspaceAsync("record batch"),
            database.AdminActor);

    [PostgreSqlFact]
    public async Task RollsBackFailedBatchAndCoordinatesConcurrentWrites()
    {
        var workspace = await database.NewWorkspaceAsync("record batch rollback");
        await ListRecordBatchScenario.VerifyFailureAndConcurrencyAsync(database.Engine, workspace, database.AdminActor,
            (limits, interceptors) => new PostgreSqlListEngine(new DbContextOptionsBuilder<PostgreSqlListDbContext>()
                .UseNpgsql(database.RuntimeSource!).AddInterceptors(interceptors).Options, limits), Ledger);

        async Task<(long Bytes, long Audits)> Ledger()
        {
            await using var command = database.AdminSource!.CreateCommand("""
                SELECT stored_bytes, audit_count FROM cellbridge_lists.workspaces WHERE workspace_id=$1
                """);
            command.Parameters.Add(new NpgsqlParameter { Value = workspace });
            await using var reader = await command.ExecuteReaderAsync();
            Assert.True(await reader.ReadAsync());
            return (reader.GetInt64(0), reader.GetInt64(1));
        }
    }

    [PostgreSqlFact]
    public async Task BatchMutationsAndUniqueValueReconciliationKeepSqlCommandCountsBounded()
    {
        var workspace = await database.NewWorkspaceAsync("record batch scaling");
        var counter = new SqlCommandCounter();
        var engine = new PostgreSqlListEngine(new DbContextOptionsBuilder<PostgreSqlListDbContext>()
            .UseNpgsql(database.RuntimeSource!).AddInterceptors(counter).Options);

        var title = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text, Required: true);
        var uniqueFields = Enumerable.Range(0, 5)
            .Select(i => new ListField(Guid.NewGuid(), $"Code{i}", ListFieldType.Text, MaxLength: 64, Unique: true))
            .ToArray();
        var list = await engine.CreateListAsync(database.AdminActor, workspace,
            new(Guid.NewGuid(), "BatchScale", [title, .. uniqueFields]));

        var records = new List<(Guid Id, long Rev)>();
        for (var i = 0; i < ListRecordBatchRequest.MaxOperations; i++)
        {
            var values = new JsonObject { [title.Id.ToString("D")] = $"Row {i}" };
            for (var f = 0; f < 3; f++) values[uniqueFields[f].Id.ToString("D")] = $"init-{f}-{i}";
            var created = await engine.CreateRecordAsync(database.AdminActor, workspace, list.Id,
                new(Guid.NewGuid(), 1, values));
            records.Add((created.Id, created.Revision));
        }

        // 1. 32-operation batch with 3 unique fields per record (24 patches + 8 deletes)
        var ops = new ListRecordBatchOperation[ListRecordBatchRequest.MaxOperations];
        for (var i = 0; i < 24; i++)
        {
            ops[i] = new(records[i].Id, records[i].Rev, ListRecordBatchOperationKind.Patch,
            [
                new(uniqueFields[0].Id, JsonValue.Create($"next-0-{i}")),
                new(uniqueFields[1].Id, JsonValue.Create($"next-1-{i}")),
                new(uniqueFields[2].Id, JsonValue.Create($"next-2-{i}")),
            ]);
        }
        for (var i = 24; i < ListRecordBatchRequest.MaxOperations; i++)
            ops[i] = new(records[i].Id, records[i].Rev, ListRecordBatchOperationKind.Delete);

        counter.Reset();
        var batchResult = await engine.ApplyRecordBatchAsync(database.AdminActor, workspace, list.Id, new(1, ops));
        var batchCommands = counter.Count;
        Assert.Equal(ListRecordBatchRequest.MaxOperations, batchResult.Operations.Count);
        Assert.InRange(batchCommands, 1, 17);

        // Verify duplicate unique value inside a batch fails cleanly with Conflict
        var dupOps = new ListRecordBatchOperation[]
        {
            new(records[0].Id, 2, ListRecordBatchOperationKind.Patch, [new(uniqueFields[0].Id, JsonValue.Create("dup-val"))]),
            new(records[1].Id, 2, ListRecordBatchOperationKind.Patch, [new(uniqueFields[0].Id, JsonValue.Create("dup-val"))]),
        };
        var conflict = await Assert.ThrowsAsync<ListException>(() =>
            engine.ApplyRecordBatchAsync(database.AdminActor, workspace, list.Id, new(1, dupOps)));
        Assert.Equal(ListFailure.Conflict, conflict.Failure);

        // 2. Single update modifying 5 unique fields simultaneously must batch DELETE + INSERT
        var single = await engine.CreateRecordAsync(database.AdminActor, workspace, list.Id, new(Guid.NewGuid(), 1,
            new JsonObject
            {
                [title.Id.ToString("D")] = "FiveUnique",
                [uniqueFields[0].Id.ToString("D")] = "s0-a",
                [uniqueFields[1].Id.ToString("D")] = "s1-a",
                [uniqueFields[2].Id.ToString("D")] = "s2-a",
                [uniqueFields[3].Id.ToString("D")] = "s3-a",
                [uniqueFields[4].Id.ToString("D")] = "s4-a",
            }));
        counter.Reset();
        await engine.UpdateRecordAsync(database.AdminActor, workspace, list.Id, single.Id,
            new(single.Revision, 1, uniqueFields.Select((f, idx) => new FieldChange(f.Id, JsonValue.Create($"s{idx}-b"))).ToArray()));
        var uniqueCommands = counter.Count;
        Assert.InRange(uniqueCommands, 1, 12);
    }

    private sealed class SqlCommandCounter : DbCommandInterceptor
    {
        private int _count;
        public int Count => Volatile.Read(ref _count);
        public void Reset() => Interlocked.Exchange(ref _count, 0);

        public override ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command,
            CommandEventData eventData, InterceptionResult<DbDataReader> result, CancellationToken cancellationToken = default)
        { Interlocked.Increment(ref _count); return base.ReaderExecutingAsync(command, eventData, result, cancellationToken); }

        public override ValueTask<InterceptionResult<int>> NonQueryExecutingAsync(DbCommand command,
            CommandEventData eventData, InterceptionResult<int> result, CancellationToken cancellationToken = default)
        { Interlocked.Increment(ref _count); return base.NonQueryExecutingAsync(command, eventData, result, cancellationToken); }

        public override ValueTask<InterceptionResult<object>> ScalarExecutingAsync(DbCommand command,
            CommandEventData eventData, InterceptionResult<object> result, CancellationToken cancellationToken = default)
        { Interlocked.Increment(ref _count); return base.ScalarExecutingAsync(command, eventData, result, cancellationToken); }
    }
}
