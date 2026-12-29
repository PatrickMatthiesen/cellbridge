using System.Security.Cryptography;
using CellBridge.Lists.SqlServer;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.SqlServer;
using CellBridge.Storage.Tests;
using CellBridge.TestInfrastructure;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;
using Xunit.Abstractions;

namespace CellBridge.SqlServer.Tests;

[CollectionDefinition("SQL Server", DisableParallelization = true)]
public sealed class SqlServerCollection : ICollectionFixture<SqlServerFixture>;

public sealed class SqlServerFixture : IAsyncLifetime
{
    private SqlServerEnvironment? environment;
    private readonly Lazy<Task<(DbContextOptions<SqlServerListDbContext> AdminOptions, string Runtime)>> listEngineDatabase;

    public SqlServerFixture() => listEngineDatabase = new(CreateListEngineDatabaseAsync);

    public string Documents => environment!.ConnectionString;
    public string Lists => environment!.ListsConnectionString;
    public Task InitializeAsync() => InitializeCoreAsync();

    private async Task InitializeCoreAsync() => environment = await SqlServerEnvironment.StartAsync();
    public async Task DisposeAsync()
    {
        if (environment is not null) await environment.DisposeAsync();
    }

    // Logical databases stay inside this fixture's disposable engine. Their
    // endpoint and setup credentials come from the native Aspire reference.
    internal async Task<string> CreateDatabaseAsync()
    {
        var name = "cb_test_" + Guid.NewGuid().ToString("N");
        await using var connection = new SqlConnection(Documents);
        await connection.OpenAsync();
        await using var command = new SqlCommand($"CREATE DATABASE [{name}]", connection);
        await command.ExecuteNonQueryAsync();
        return new SqlConnectionStringBuilder(Documents) { InitialCatalog = name }.ConnectionString;
    }

    internal Task<(DbContextOptions<SqlServerListDbContext> AdminOptions, string Runtime)> GetListEngineDatabaseAsync() =>
        listEngineDatabase.Value;

    internal async Task<(DbContextOptions<SqlServerListDbContext> AdminOptions, string Runtime)> CreateListEngineDatabaseAsync()
    {
        var admin = await CreateDatabaseAsync();
        var adminOptions = new DbContextOptionsBuilder<SqlServerListDbContext>().UseSqlServer(admin).Options;
        await new SqlServerListMigrator(adminOptions).MigrateAsync();
        var user = "cb_lists_" + Guid.NewGuid().ToString("N");
        var password = "Cb!" + Convert.ToHexString(RandomNumberGenerator.GetBytes(24));
        await using var connection = new SqlConnection(admin);
        await connection.OpenAsync();
        await using var setup = new SqlCommand($"""
            CREATE LOGIN [{user}] WITH PASSWORD='{password}';
            CREATE USER [{user}] FOR LOGIN [{user}];
            GRANT VIEW DEFINITION ON SCHEMA::cellbridge_lists TO [{user}];
            """, connection);
        await setup.ExecuteNonQueryAsync();
        foreach (var (table, permissions) in SqlServerListEngine.RuntimePermissions)
        {
            await using var grant = new SqlCommand($"GRANT {string.Join(',', permissions)} ON cellbridge_lists.[{table}] TO [{user}]", connection);
            await grant.ExecuteNonQueryAsync();
        }
        var runtime = new SqlConnectionStringBuilder(admin) { UserID = user, Password = password, MaxPoolSize = 8 }.ConnectionString;
        return (adminOptions, runtime);
    }
}

[Collection("SQL Server")]
public sealed class SqlServerSetupTests(SqlServerFixture fixture, ITestOutputHelper output)
{
    [Fact]
    public async Task InitialNormalizedStorageUpgradesInPlace()
    {
        var admin = await fixture.CreateDatabaseAsync();
        var options = new DbContextOptionsBuilder<SqlServerDocumentDbContext>()
            .UseSqlServer(admin, sql => sql.MigrationsHistoryTable(SqlServerDocumentDbContext.MigrationsHistoryTable,
                SqlServerDocumentDbContext.Schema)).Options;
        await using var db = new SqlServerDocumentDbContext(options);
        await db.GetService<IMigrator>().MigrateAsync("20261227120000_InitialNormalizedDocumentStorage");
        await db.Database.ExecuteSqlRawAsync("""
            INSERT INTO cellbridge_documents.objects VALUES (REPLICATE('a',64), 2, REPLICATE('a',64));
            INSERT INTO cellbridge_documents.chunks VALUES (REPLICATE('a',64), 0, 0x0102);
            """);

        var migrator = new SqlServerStorageMigrator(options);
        await migrator.MigrateAsync();
        await migrator.MigrateAsync();
        Assert.Empty(await db.Database.GetPendingMigrationsAsync());
        Assert.Equal(1, await db.Database.SqlQueryRaw<int>("""
            SELECT CASE WHEN (SELECT Version FROM cellbridge_documents.schema_version) = 2 AND
                (SELECT Length FROM cellbridge_documents.objects WHERE [Key] = REPLICATE('a',64)) = 2 AND
                (SELECT [Bytes] FROM cellbridge_documents.chunks WHERE [Key] = REPLICATE('a',64)) = 0x0102
                THEN 1 ELSE 0 END AS Value
            """).SingleAsync());
    }

    [Fact]
    public async Task SetupLimitsViewDefinitionToTheReferencesTable()
    {
        const string pendingFilter = """
            SELECT filter_definition FROM sys.indexes
            WHERE object_id = OBJECT_ID(N'cellbridge_documents.repository_references')
                AND name = N'IX_repository_references_pending' AND has_filter = 1
            """;
        var documents = await SqlServerDocuments.CreateAsync(fixture);
        var runtime = new SqlConnectionStringBuilder(documents.Runtime);
        var provider = documents.Provider();
        await using var owner = new SqlConnection(documents.Admin);
        await owner.OpenAsync();
        await using (var revoke = new SqlCommand($"""
            REVOKE VIEW DEFINITION ON OBJECT::cellbridge_documents.repository_references FROM [{runtime.UserID}]
            """, owner))
            await revoke.ExecuteNonQueryAsync();

        Assert.Equal(DBNull.Value, await SqlServerContentTests.ScalarAsync<object>(documents.Runtime, pendingFilter));
        await Assert.ThrowsAsync<StorageUnavailableException>(() => provider.CheckHealthAsync().AsTask());

        await DocumentSetupCommand.RunAsync(new()
        {
            ["Storage__Provider"] = "SqlServer", ["ConnectionStrings__documents"] = documents.Admin,
            ["Storage__RuntimeRole"] = runtime.UserID, ["Storage__RuntimePassword"] = runtime.Password,
        });
        Assert.Equal("([IsPending]=(1))", await SqlServerContentTests.ScalarAsync<string>(documents.Runtime, pendingFilter));
        await provider.CheckHealthAsync();

        await using var connection = new SqlConnection(documents.Runtime);
        await connection.OpenAsync();
        await using var permissions = new SqlCommand("""
            SELECT HAS_PERMS_BY_NAME('cellbridge_documents.repository_references', 'OBJECT', 'VIEW DEFINITION'),
                   HAS_PERMS_BY_NAME('cellbridge_documents.chunks', 'OBJECT', 'VIEW DEFINITION'),
                   HAS_PERMS_BY_NAME('cellbridge_documents', 'SCHEMA', 'VIEW DEFINITION'),
                   HAS_PERMS_BY_NAME(DB_NAME(), 'DATABASE', 'VIEW DEFINITION')
            """, connection);
        await using var reader = await permissions.ExecuteReaderAsync();
        Assert.True(await reader.ReadAsync());
        Assert.Equal(1, reader.GetInt32(0));
        Assert.Equal(0, reader.GetInt32(1));
        Assert.Equal(0, reader.GetInt32(2));
        Assert.Equal(0, reader.GetInt32(3));
    }

    [Fact]
    public async Task SetupCommandGrantsHistoryDeletesOnlyWhenRetentionIsEnabled()
    {
        var admin = await fixture.CreateDatabaseAsync();
        var role = "cb_setup_" + Guid.NewGuid().ToString("N");
        var password = "Cb!" + Convert.ToHexString(RandomNumberGenerator.GetBytes(24));
        var settings = new Dictionary<string, string>
        {
            ["Storage__Provider"] = "SqlServer", ["ConnectionStrings__documents"] = admin,
            ["Storage__RuntimeRole"] = role, ["Storage__RuntimePassword"] = password,
        };
        await DocumentSetupCommand.RunAsync(settings);
        await CheckPermissionsAsync(0);
        settings["Storage__RetainLatestRevisions"] = "2";
        await DocumentSetupCommand.RunAsync(settings);
        await CheckPermissionsAsync(1);

        await using var owner = new SqlConnection(admin);
        await owner.OpenAsync();
        await using (var change = new SqlCommand("UPDATE cellbridge_documents.schema_version SET Version = 3", owner))
            await change.ExecuteNonQueryAsync();
        await DocumentSetupCommand.RunAsync(settings, expectSuccess: false);
        await using var verify = new SqlCommand("SELECT Version FROM cellbridge_documents.schema_version", owner);
        Assert.Equal(3, await verify.ExecuteScalarAsync());

        async Task CheckPermissionsAsync(int expected)
        {
            var runtime = new SqlConnectionStringBuilder(admin) { UserID = role, Password = password };
            await using var connection = new SqlConnection(runtime.ConnectionString);
            await connection.OpenAsync();
            await using var command = new SqlCommand("""
                SELECT HAS_PERMS_BY_NAME('cellbridge_documents.repository_revisions', 'OBJECT', 'DELETE'),
                       HAS_PERMS_BY_NAME('cellbridge_documents.repository_package_indexes', 'OBJECT', 'DELETE'),
                       HAS_PERMS_BY_NAME('cellbridge_documents.objects', 'OBJECT', 'DELETE'),
                       HAS_PERMS_BY_NAME('cellbridge_documents.chunks', 'OBJECT', 'DELETE')
                """, connection);
            await using var reader = await command.ExecuteReaderAsync();
            Assert.True(await reader.ReadAsync());
            Assert.Equal(expected, reader.GetInt32(0));
            Assert.Equal(expected, reader.GetInt32(1));
            Assert.Equal(0, reader.GetInt32(2));
            Assert.Equal(0, reader.GetInt32(3));
        }
    }

    [Fact]
    public async Task OwnedEngineUsesDeveloperEditionAndSeparateEmptyDatabases()
    {
        foreach (var connectionString in new[] { fixture.Documents, fixture.Lists })
        {
            await using var connection = new SqlConnection(connectionString);
            await connection.OpenAsync();
            await using var version = new SqlCommand("SELECT @@VERSION, DB_NAME(), SERVERPROPERTY('Edition')", connection);
            await using var reader = await version.ExecuteReaderAsync();
            Assert.True(await reader.ReadAsync());
            output.WriteLine(reader.GetString(0));
            Assert.Contains("Developer", reader.GetString(2));
            Assert.Contains(reader.GetString(1), new[] { "documents", "lists" });
        }
    }
}
