using CellBridge.Tests;

namespace CellBridge.SqlServer.Tests;

public sealed partial class SqlServerListEngineTests
{
    [Fact]
    public async Task Rollups_verify_the_currently_authorized_parent_selection()
    {
        var env = await SetupAsync();
        await ListRollupScenario.VerifyAsync(env.Engine, env.Workspace, Admin);
    }
}
