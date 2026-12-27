using CellBridge.Tests;

namespace CellBridge.Lists.PostgreSql.Tests;

[Collection("lists-postgresql")]
public sealed class ListChangeFeedTests(ListDatabaseFixture database)
{
    [PostgreSqlFact]
    public async Task ChangesRespectPermissionsAndOrder() =>
        await ListChangeScenario.VerifyAsync(database.Engine, await database.NewWorkspaceAsync("change feed"), database.AdminActor);
}
