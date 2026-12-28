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
