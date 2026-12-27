using CellBridge.Lists.Tests;

namespace CellBridge.Lists.PostgreSql.Tests;

[Collection("lists-postgresql")]
public sealed class RecordDiscussionTests(ListDatabaseFixture database)
{
    [PostgreSqlFact]
    public async Task DiscussionVersionsFeedAndRecoveryAreIndependentOfRecordEdits()
    {
        var workspace = await database.NewWorkspaceAsync("Discussion lifecycle");
        await ListDiscussionScenario.VerifyLifecycleAsync(database.Engine, database.AdminActor, workspace);
        await using var hidden = database.RuntimeSource!.CreateCommand("""
            SELECT (SELECT count(*) FROM cellbridge_lists.record_discussions) +
                   (SELECT count(*) FROM cellbridge_lists.record_discussion_messages)
            """);
        Assert.Equal(0L, await hidden.ExecuteScalarAsync());
    }

    [PostgreSqlFact]
    public async Task DiscussionLimitsAndQuotaAreAtomic()
    {
        var workspace = await database.NewWorkspaceAsync("Discussion bounds");
        await ListDiscussionScenario.VerifyBoundsAsync(database.Engine, database.AdminActor, workspace,
            _ => database.GetWorkspaceBytesAsync(workspace), limits => new PostgreSqlListEngine(database.RuntimeSource!, limits));
    }
}
