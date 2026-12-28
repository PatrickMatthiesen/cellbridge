using CellBridge.Lists.PostgreSql;
using CellBridge.Lists.SqlServer;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Configuration;
using Npgsql;

internal static class ListsInitialization
{
    internal static async Task RunAsync(IConfiguration configuration, bool allowExistingRole)
    {
        bool sqlServer = SetupDatabase.IsSqlServer(configuration, "Lists:Provider");
        var connectionString = configuration.GetConnectionString("lists-admin") ?? configuration.GetConnectionString("lists");
        if (string.IsNullOrWhiteSpace(connectionString))
            throw new OperatorException("Set ConnectionStrings__lists with setup credentials or supply ConnectionStrings__lists-admin.");
        var role = configuration["Lists:RuntimeRole"];
        var password = configuration["Lists:RuntimePassword"];
        if (string.IsNullOrWhiteSpace(role))
            throw new OperatorException("Set Lists__RuntimeRole to a separate, restricted database principal.");
        if ((!allowExistingRole || sqlServer || password is not null) && string.IsNullOrEmpty(password))
            throw new OperatorException("Set Lists__RuntimePassword for the restricted runtime login.");

        if (sqlServer)
            await InitializeSqlServerAsync(connectionString, role, password!);
        else
            await InitializePostgreSqlAsync(connectionString, role, password);
        Console.WriteLine("CellBridge Lists schema and restricted runtime role are ready.");
    }

    private static async Task InitializePostgreSqlAsync(string connectionString, string role, string? password)
    {
        await using var source = NpgsqlDataSource.Create(connectionString);
        if (password is not null)
        {
            await using (var exists = source.CreateCommand("SELECT EXISTS (SELECT 1 FROM pg_roles WHERE rolname=$1)"))
            {
                exists.Parameters.AddWithValue(role);
                if (!(bool)(await exists.ExecuteScalarAsync())!)
                {
                    await using var format = source.CreateCommand("SELECT format('CREATE ROLE %I LOGIN PASSWORD %L NOSUPERUSER NOBYPASSRLS NOCREATEDB NOCREATEROLE NOINHERIT', $1::text, $2::text)");
                    format.Parameters.AddWithValue(role);
                    format.Parameters.AddWithValue(password);
                    var sql = (string)(await format.ExecuteScalarAsync())!;
                    await using var create = source.CreateCommand(sql);
                    await create.ExecuteNonQueryAsync();
                }
            }
        }
        await PostgreSqlListSetup.InitializeAsync(source, role);
        if (password is not null)
        {
            var runtime = new NpgsqlConnectionStringBuilder(connectionString) { Username = role, Password = password };
            await using var runtimeSource = NpgsqlDataSource.Create(runtime.ConnectionString);
            await new PostgreSqlListEngine(runtimeSource).CheckHealthAsync();
        }
    }

    private static async Task InitializeSqlServerAsync(string connectionString, string role, string password)
    {
        SetupDatabase.ValidateSqlCredentials(role, password);
        var options = new DbContextOptionsBuilder<SqlServerListDbContext>().UseSqlServer(connectionString).Options;
        await new SqlServerListMigrator(options).MigrateAsync();
        await using var connection = new SqlConnection(connectionString);
        await connection.OpenAsync();
        var identifier = await SetupDatabase.CreateSqlUserAsync(connection, role, password);
        // Keep these grants in sync with SqlServerListEngine's runtime permission check.
        var grants = $$"""
            GRANT VIEW DEFINITION ON SCHEMA::cellbridge_lists TO {{identifier}};
            GRANT SELECT ON cellbridge_lists.schema_version TO {{identifier}};
            GRANT SELECT ON cellbridge_lists.templates TO {{identifier}};
            GRANT SELECT ON cellbridge_lists.__CellBridgeListsMigrationsHistory TO {{identifier}};
            GRANT SELECT,UPDATE ON cellbridge_lists.workspaces TO {{identifier}};
            GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_lists.memberships TO {{identifier}};
            GRANT SELECT,INSERT,UPDATE ON cellbridge_lists.lists TO {{identifier}};
            GRANT SELECT,INSERT ON cellbridge_lists.list_schemas TO {{identifier}};
            GRANT SELECT,INSERT,UPDATE ON cellbridge_lists.list_counters TO {{identifier}};
            GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_lists.list_grants TO {{identifier}};
            GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_lists.records TO {{identifier}};
            GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_lists.record_references TO {{identifier}};
            GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_lists.saved_views TO {{identifier}};
            GRANT SELECT,INSERT ON cellbridge_lists.record_tombstones TO {{identifier}};
            GRANT SELECT,INSERT,DELETE ON cellbridge_lists.record_revisions TO {{identifier}};
            GRANT SELECT,INSERT,DELETE ON cellbridge_lists.deleted_records TO {{identifier}};
            GRANT SELECT,INSERT,DELETE ON cellbridge_lists.record_unique_values TO {{identifier}};
            GRANT SELECT,INSERT,UPDATE ON cellbridge_lists.record_discussions TO {{identifier}};
            GRANT SELECT,INSERT ON cellbridge_lists.record_discussion_messages TO {{identifier}};
            GRANT SELECT,INSERT,DELETE ON cellbridge_lists.create_receipts TO {{identifier}};
            GRANT SELECT,INSERT ON cellbridge_lists.audit_events TO {{identifier}};
            GRANT EXECUTE ON cellbridge_lists.scalar_key TO {{identifier}};
            GRANT EXECUTE ON cellbridge_lists.uuid_key TO {{identifier}};
            GRANT EXECUTE ON cellbridge_lists.key_compare TO {{identifier}};
            """;
        await using (var grant = new SqlCommand(grants, connection)) await grant.ExecuteNonQueryAsync();

        var runtime = new SqlConnectionStringBuilder(connectionString) { UserID = role, Password = password, IntegratedSecurity = false };
        var runtimeOptions = new DbContextOptionsBuilder<SqlServerListDbContext>().UseSqlServer(runtime.ConnectionString).Options;
        await new SqlServerListEngine(runtimeOptions).CheckHealthAsync();
    }
}

internal static class SetupDatabase
{
    internal static bool IsSqlServer(IConfiguration configuration, string key)
    {
        var provider = configuration[key];
        if (string.Equals(provider, "SqlServer", StringComparison.OrdinalIgnoreCase)) return true;
        if (string.Equals(provider, "PostgreSql", StringComparison.OrdinalIgnoreCase)) return false;
        if (((IConfigurationRoot)configuration).Providers.Any(source => source.TryGet(key, out _)))
            throw new UsageException($"{key} must be PostgreSql or SqlServer.");
        return false;
    }

    internal static void ValidateSqlCredentials(string? role, string? password)
    {
        if (string.IsNullOrWhiteSpace(role) || role.Length > 128 || string.IsNullOrEmpty(password) || password.Length > 128)
            throw new OperatorException("SQL Server initialization requires a runtime role and password of at most 128 characters.");
    }

    internal static async Task<string> CreateSqlUserAsync(SqlConnection connection, string role, string password)
    {
        await using (var create = connection.CreateCommand())
        {
            create.CommandText = """
                IF NOT EXISTS (SELECT 1 FROM sys.server_principals WHERE name=@role)
                BEGIN
                    DECLARE @login nvarchar(max)=N'CREATE LOGIN '+QUOTENAME(@role)+N' WITH PASSWORD='+QUOTENAME(@password, '''');
                    EXEC(@login);
                END;
                IF NOT EXISTS (SELECT 1 FROM sys.database_principals WHERE name=@role)
                BEGIN
                    DECLARE @user nvarchar(max)=N'CREATE USER '+QUOTENAME(@role)+N' FOR LOGIN '+QUOTENAME(@role);
                    EXEC(@user);
                END;
                IF NOT EXISTS (SELECT 1 FROM sys.database_principals d
                    JOIN sys.server_principals s ON d.sid=s.sid
                    WHERE d.name=@role AND s.name=@role AND d.type='S' AND s.type='S' AND d.principal_id>4)
                    THROW 51000, 'A separate runtime SQL login and mapped database user are required.', 1;
                """;
            create.Parameters.AddWithValue("@role", role);
            create.Parameters.AddWithValue("@password", password);
            await create.ExecuteNonQueryAsync();
        }
        return "[" + role.Replace("]", "]]", StringComparison.Ordinal) + "]";
    }
}
