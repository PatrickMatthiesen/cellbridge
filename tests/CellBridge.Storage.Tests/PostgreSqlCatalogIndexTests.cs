using CellBridge.Storage.PostgreSql;
using CellBridge.Tests;
using Microsoft.EntityFrameworkCore;
using Xunit.Abstractions;

namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
public sealed class PostgreSqlCatalogIndexTests(ITestOutputHelper output)
{
    [PostgreSqlFact]
    public Task ReinitializationPreservesNativeCatalogOrder() =>
        EfPostgreSqlMigrationTests.WithEmptyDatabase(async source =>
        {
            var options = new DbContextOptionsBuilder<CellBridgeDbContext>().UseNpgsql(source,
                pg => pg.MigrationsHistoryTable("__CellBridgeDocumentMigrationsHistory")).Options;
            await using var db = new CellBridgeDbContext(options);
            var store = new PostgreSqlStateStore(options);
            await CatalogIndexScenario.ReinitializeAsync(db, false, () => store.InitializeAsync(), store);
        });

    [PostgreSqlFact]
    public Task CatalogSeekReadsOnlyTheRequestedRange() =>
        EfPostgreSqlMigrationTests.WithInitializedDatabaseAsync(new(), async source =>
        {
            await using var db = new CellBridgeDbContext(new DbContextOptionsBuilder<CellBridgeDbContext>().UseNpgsql(source).Options);
            await CatalogIndexScenario.PlanAsync(db, false, interceptor => new PostgreSqlStateStore(
                new DbContextOptionsBuilder<CellBridgeDbContext>().UseNpgsql(source).AddInterceptors(interceptor).Options), output.WriteLine);
        });
}
