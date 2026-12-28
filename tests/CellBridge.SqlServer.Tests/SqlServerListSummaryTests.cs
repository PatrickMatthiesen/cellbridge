using CellBridge.Tests;

namespace CellBridge.SqlServer.Tests;

public sealed partial class SqlServerListEngineTests
{
    [Fact]
    public async Task Summaries_cover_the_complete_authorized_query()
    {
        var env = await SetupAsync();
        await ListSummaryScenario.VerifyAsync(env.Engine, env.Workspace, Admin);
    }
}
