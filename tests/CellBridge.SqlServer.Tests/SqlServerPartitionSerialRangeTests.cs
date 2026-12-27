using CellBridge.Storage.Abstractions;
using CellBridge.Storage.SqlServer;
using CellBridge.Tests;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;

namespace CellBridge.SqlServer.Tests;

[Collection("SQL Server")]
public sealed class SqlServerPartitionSerialRangeTests(SqlServerFixture fixture)
{
    [Theory]
    [InlineData(120)]
    [InlineData(160)]
    public async Task ProjectsSerialRangesWithOneVisibilityQuery(int compatibilityLevel)
    {
        var database = await SqlServerDocuments.CreateAsync(fixture);
        if (compatibilityLevel == 120)
        {
            await using var admin = new SqlServerDocumentDbContext(database.Options(admin: true));
            await admin.Database.ExecuteSqlRawAsync("ALTER DATABASE CURRENT SET COMPATIBILITY_LEVEL = 120");
        }
        await PartitionSerialRangeScenario.RunAsync(Provider([]), interceptors => Provider(interceptors).Documents);

        StorageProvider Provider(IInterceptor[] interceptors)
        {
            var options = new DbContextOptionsBuilder<SqlServerDocumentDbContext>(database.Options(false, interceptors))
                .UseSqlServer(sql => sql.UseCompatibilityLevel(compatibilityLevel)).Options;
            var content = new SqlServerContentStore(options);
            return new(new SqlServerStateStore(options, validationContent: content), content);
        }
    }
}
