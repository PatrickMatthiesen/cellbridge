using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;
using CellBridge.Tests;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
public sealed class PostgreSqlPartitionSerialRangeTests
{
    [PostgreSqlFact]
    public Task ProjectsSerialRangesWithOneVisibilityQuery() => RepositoryTestDatabase.WithDatabase(new(), source =>
    {
        var content = new PostgreSqlContentStore(source);
        var provider = new StorageProvider(new PostgreSqlStateStore(source, validationContent: content), content);
        return PartitionSerialRangeScenario.RunAsync(provider, interceptors => new PostgreSqlStateStore(
            new DbContextOptionsBuilder<CellBridgeDbContext>().UseNpgsql(source).AddInterceptors(interceptors).Options,
            validationContent: content));
    });
}
