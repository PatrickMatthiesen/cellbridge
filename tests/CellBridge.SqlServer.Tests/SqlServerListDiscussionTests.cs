using CellBridge.Lists.SqlServer;
using CellBridge.Lists.Tests;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.SqlServer.Tests;

public sealed partial class SqlServerListEngineTests
{
    [Fact]
    public async Task DiscussionVersionsFeedAndRecoveryAreIndependentOfRecordEdits()
    {
        var env = await SetupAsync();
        await ListDiscussionScenario.VerifyLifecycleAsync(env.Engine, Admin, env.Workspace);
        await using var unscoped = new SqlServerListDbContext(env.RuntimeOptions);
        Assert.Empty(await unscoped.Set<RecordDiscussionRow>().ToListAsync());
        Assert.Empty(await unscoped.Set<RecordDiscussionMessageRow>().ToListAsync());
    }

    [Fact]
    public async Task DiscussionLimitsAndQuotaAreAtomic()
    {
        var env = await SetupAsync();
        await ListDiscussionScenario.VerifyBoundsAsync(env.Engine, Admin, env.Workspace,
            async listId => (await env.SnapshotAsync(listId)).Bytes, limits => new SqlServerListEngine(env.RuntimeOptions, limits));
    }
}
