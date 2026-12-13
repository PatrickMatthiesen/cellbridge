using System.Security.Cryptography;
using CellBridge.Lists.SqlServer;
using CellBridge.TestInfrastructure;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;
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
