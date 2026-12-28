using CellBridge.Tests;

namespace CellBridge.SqlServer.Tests;

public sealed partial class SqlServerListEngineTests
{
    [Fact]
    public async Task ListChangeFeedRespectsPermissionsAndOrder()
    {
        var env = await SetupAsync();
        await ListChangeScenario.VerifyAsync(env.Engine, env.Workspace, Admin);
    }
}
