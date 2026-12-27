using CellBridge.Storage.SqlServer;
using CellBridge.Tests;
using Microsoft.EntityFrameworkCore;
using Xunit.Abstractions;

namespace CellBridge.SqlServer.Tests;

[Collection("SQL Server")]
public sealed class SqlServerCatalogIndexTests(SqlServerFixture fixture, ITestOutputHelper output)
{
    [Fact]
    public async Task ReinitializationPreservesNativeCatalogOrder()
    {
        var options = new DbContextOptionsBuilder<SqlServerDocumentDbContext>().UseSqlServer(await fixture.CreateDatabaseAsync(),
            sql => sql.MigrationsHistoryTable(SqlServerDocumentDbContext.MigrationsHistoryTable, SqlServerDocumentDbContext.Schema)).Options;
        await using var db = new SqlServerDocumentDbContext(options);
        await db.Database.ExecuteSqlRawAsync("ALTER DATABASE CURRENT SET ALLOW_SNAPSHOT_ISOLATION ON");
        var store = new SqlServerStateStore(options);
        await CatalogIndexScenario.ReinitializeAsync(db, true, () => store.InitializeAsync(), store);
    }

    [Fact]
    public async Task CatalogSeekReadsOnlyTheRequestedRange()
    {
        var database = await SqlServerDocuments.CreateAsync(fixture);
        await using var db = new SqlServerDocumentDbContext(database.Options(admin: true));
        await CatalogIndexScenario.PlanAsync(db, true, interceptor => database.Provider(interceptor).Documents, output.WriteLine);
    }
}
