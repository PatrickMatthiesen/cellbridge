using CellBridge.Lists.SqlServer;
using CellBridge.Lists.Tests;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.SqlServer.Tests;

public sealed class TypedFieldSqlShapeTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Sql_server_translates_typed_filters_and_ordering(bool continuation)
    {
        using var db = new SqlServerListDbContext(new DbContextOptionsBuilder<SqlServerListDbContext>()
            .UseSqlServer("Server=unused;Database=unused;Integrated Security=true").Options);
        var sql = new ListsTypedQueryScenario().QuerySql(db, continuation ? Guid.NewGuid() : null);
        Assert.Contains("JSON_QUERY", sql);
        Assert.Contains("JSON_VALUE", sql);
        Assert.Contains("bigint", sql);
        Assert.Contains("scalar_key", sql);
        Assert.Contains("Latin1_General_100_BIN2", sql);
        Assert.Contains("ORDER BY", sql);
        if (continuation) Assert.Contains("APPLY", sql);
    }
}

public sealed partial class SqlServerListEngineTests
{
    [Fact]
    public async Task Typed_fields_persist_and_query_with_keyset_paging()
    {
        var env = await SetupAsync();
        await new ListsTypedQueryScenario().VerifyAsync(env.Engine, Admin, env.Workspace);
    }

    [Fact]
    public async Task Document_and_note_links_persist_query_and_resolve_for_current_reader()
    {
        var env = await SetupAsync();
        await ListsTypedQueryScenario.VerifyResourceLinksAsync(env.Engine, Admin, env.Workspace);
    }
}
