using CellBridge.Tests;

namespace CellBridge.Lists.PostgreSql.Tests;

[Collection("lists-postgresql")]
public sealed class ListSummaryTests(ListDatabaseFixture database)
{
    [PostgreSqlFact]
    public async Task Summaries_cover_the_complete_authorized_query() =>
        await ListSummaryScenario.VerifyAsync(database.Engine, await database.NewWorkspaceAsync("List summaries"), database.AdminActor);
}
