using CellBridge.Lists.SqlServer;
using CellBridge.Tests;
using Microsoft.EntityFrameworkCore;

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
}
