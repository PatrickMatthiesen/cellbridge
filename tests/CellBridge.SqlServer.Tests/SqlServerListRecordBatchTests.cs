using System.Data.Common;
using System.Text.Json.Nodes;
using CellBridge.Lists;
using CellBridge.Lists.SqlServer;
using CellBridge.Tests;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;

namespace CellBridge.SqlServer.Tests;

public sealed partial class SqlServerListEngineTests
{
    [Fact]
    public async Task ReclaimsExpiredReceiptsWhenBatchNeedsQuota()
    {
        var env = await SetupAsync();
        await ListRecordBatchScenario.VerifyQuotaPrunesReceiptsAsync(env.Engine, env.Workspace, Admin,
            limits => new SqlServerListEngine(env.RuntimeOptions, limits), Bytes, Expire);

        async Task<long> Bytes()
        {
            await using var scope = await SqlServerListWorkspaceTransaction.OpenAsync(env.AdminOptions, env.Workspace);
            return await scope.Context.Workspaces.Select(row => row.StoredBytes).SingleAsync();
        }

        async Task Expire(Guid listId, Guid recordId)
        {
            await using var scope = await SqlServerListWorkspaceTransaction.OpenAsync(env.AdminOptions, env.Workspace);
            var receipt = await scope.Context.CreateReceipts.SingleAsync(row => row.ListId == listId && row.RecordId == recordId);
            receipt.ExpiresUtc = await SqlServerListDatabase.ClockAsync(scope.Context, default);
            await scope.Context.SaveChangesAsync();
            await scope.CommitAsync();
        }
    }

    [Fact]
    public async Task ReadCommandBudgetsDoNotGrowWithRequestedRows()
    {
        var env = await SetupAsync();
        var counter = new BatchSqlCommandCounter();
        var engine = new SqlServerListEngine(env.OptionsWith(counter));
        await ListRecordBatchScenario.VerifyReadCommandBudgetsAsync(engine, env.Workspace, Admin, () => counter.Count);
    }

    [Fact]
    public async Task EnforcesUniqueValuesInRequestOrder()
    {
        var env = await SetupAsync();
        await ListRecordBatchScenario.VerifyUniqueOrderingAsync(env.Engine, env.Workspace, Admin);
    }

    [Fact]
    public async Task RejectsCorruptAuditFromCommandInterceptor()
    {
        var env = await SetupAsync();
        await ListRecordBatchScenario.VerifyCommandInterceptionAsync(env.Engine, env.Workspace, Admin,
            interceptor => new SqlServerListEngine(env.OptionsWith(interceptor)));
    }

    [Fact]
    public async Task PublishesConditionalBatchWithHistoryAndFeed()
    {
        var env = await SetupAsync();
        await ListRecordBatchScenario.VerifyAsync(env.Engine, env.Workspace, Admin);
    }

    [Fact]
    public async Task RollsBackFailedBatchAndCoordinatesConcurrentWrites()
    {
        var env = await SetupAsync();
        await ListRecordBatchScenario.VerifyFailureAndConcurrencyAsync(env.Engine, env.Workspace, Admin,
            (limits, interceptors) => new SqlServerListEngine(env.OptionsWith(interceptors), limits), Ledger);

        async Task<(long Bytes, long Audits)> Ledger()
        {
            await using var scope = await SqlServerListWorkspaceTransaction.OpenAsync(env.AdminOptions, env.Workspace);
            var row = await scope.Context.Workspaces.SingleAsync();
            return (row.StoredBytes, row.AuditCount);
        }
    }

    [Fact]
    public async Task HostBatchWaitsAtWorkspaceBeforeTakingRecordOrQuotaLocks()
    {
        var env = await SetupAsync();
        var workspace = Guid.NewGuid();
        var actor = new ListActor("host", "tenant");
        var policy = new HostPolicy("policy");
        await SqlServerListSetup.RegisterHostWorkspaceAsync(env.AdminOptions, workspace, "Host", policy.PolicyDomain, actor.TenantId!);
        var engine = new SqlServerListEngine(env.RuntimeOptions, null, policy);
        var list = await engine.CreateListAsync(actor, workspace, NewListRequest());
        var first = await engine.CreateRecordAsync(actor, workspace, list.Id, Request(list));
        var second = await engine.CreateRecordAsync(actor, workspace, list.Id, Request(list));
        var changes = new FieldChange[] { new(list.Fields[0].Id, JsonValue.Create("batch")) };
        var batch = new ListRecordBatchRequest(1,
        [
            new(first.Id, 1, ListRecordBatchOperationKind.Patch, changes),
            new(second.Id, 2, ListRecordBatchOperationKind.Patch, changes)
        ]);

        // The ordinary patch holds the second record lock before it asks for quota.
        var pause = new PauseBeforeQuotaLock();
        var writer = new SqlServerListEngine(env.OptionsWith(pause), null, new HostPolicy(policy.PolicyDomain));
        var patch = writer.UpdateRecordAsync(actor, workspace, list.Id, second.Id,
            new(1, 1, [new(list.Fields[0].Id, JsonValue.Create("ordinary patch"))]));
        try
        {
            await pause.Reached.Task.WaitAsync(TimeSpan.FromSeconds(10));
            var limited = new SqlServerListEngine(env.RuntimeOptions,
                new ListLimits { StatementTimeout = TimeSpan.FromMilliseconds(500) }, policy);
            var failure = await Assert.ThrowsAsync<ListException>(() => limited.ApplyRecordBatchAsync(actor, workspace, list.Id, batch));
            Assert.Equal(ListFailure.Unavailable, failure.Failure);
            Assert.Contains("CellBridge Lists coordination failed.", failure.Message);
        }
        finally
        {
            pause.Release.TrySetResult();
            await patch;
        }

        var result = await engine.ApplyRecordBatchAsync(actor, workspace, list.Id, batch);
        Assert.Equal(new long[] { 2, 3 }, result.Operations.Select(operation => operation.Revision));
    }

    [Fact]
    public async Task BatchMutationsAndUniqueValueReconciliationKeepSqlCommandCountsBounded()
    {
        var env = await SetupAsync();
        var counter = new BatchSqlCommandCounter();
        var engine = new SqlServerListEngine(env.OptionsWith(counter));

        var title = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text, Required: true);
        var uniqueFields = Enumerable.Range(0, 5)
            .Select(i => new ListField(Guid.NewGuid(), $"Code{i}", ListFieldType.Text, MaxLength: 64, Unique: true))
            .ToArray();
        var list = await engine.CreateListAsync(Admin, env.Workspace,
            new(Guid.NewGuid(), "BatchScale", [title, .. uniqueFields]));

        var records = new List<(Guid Id, long Rev)>();
        for (var i = 0; i < ListRecordBatchRequest.MaxOperations; i++)
        {
            var values = new JsonObject { [title.Id.ToString("D")] = $"Row {i}" };
            for (var f = 0; f < 3; f++) values[uniqueFields[f].Id.ToString("D")] = $"init-{f}-{i}";
            var created = await engine.CreateRecordAsync(Admin, env.Workspace, list.Id,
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
        var batchResult = await engine.ApplyRecordBatchAsync(Admin, env.Workspace, list.Id, new(1, ops));
        var batchCommands = counter.Count;
        Assert.Equal(ListRecordBatchRequest.MaxOperations, batchResult.Operations.Count);
        Assert.InRange(batchCommands, 1, 25);

        // Verify duplicate unique value inside a batch fails cleanly with Conflict
        var dupOps = new ListRecordBatchOperation[]
        {
            new(records[0].Id, 2, ListRecordBatchOperationKind.Patch, [new(uniqueFields[0].Id, JsonValue.Create("dup-val"))]),
            new(records[1].Id, 2, ListRecordBatchOperationKind.Patch, [new(uniqueFields[0].Id, JsonValue.Create("dup-val"))]),
        };
        var conflict = await Assert.ThrowsAsync<ListException>(() =>
            engine.ApplyRecordBatchAsync(Admin, env.Workspace, list.Id, new(1, dupOps)));
        Assert.Equal(ListFailure.Conflict, conflict.Failure);

        // 2. Single update modifying 5 unique fields simultaneously must batch DELETE + INSERT
        var single = await engine.CreateRecordAsync(Admin, env.Workspace, list.Id, new(Guid.NewGuid(), 1,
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
        await engine.UpdateRecordAsync(Admin, env.Workspace, list.Id, single.Id,
            new(single.Revision, 1, uniqueFields.Select((f, idx) => new FieldChange(f.Id, JsonValue.Create($"s{idx}-b"))).ToArray()));
        var uniqueCommands = counter.Count;
        Assert.InRange(uniqueCommands, 1, 16);
    }

    private sealed class BatchSqlCommandCounter : DbCommandInterceptor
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

    private sealed class PauseBeforeQuotaLock : DbCommandInterceptor
    {
        public TaskCompletionSource Reached { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public TaskCompletionSource Release { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);

        public override async ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command,
            CommandEventData eventData, InterceptionResult<DbDataReader> result, CancellationToken cancellationToken = default)
        {
            if (command.CommandText.Contains("cellbridge_lists.workspaces WITH (UPDLOCK)", StringComparison.Ordinal))
            {
                Reached.TrySetResult();
                await Release.Task.WaitAsync(cancellationToken);
            }
            return result;
        }
    }
}
