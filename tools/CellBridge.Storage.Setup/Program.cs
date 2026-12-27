using CellBridge.Storage.PostgreSql;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Hosting;
using Npgsql;
using CellBridge.Storage.SqlServer;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;

const string usage = """
    Usage: CellBridge.Storage.Setup [--initialize-lists | --collect-orphans [--apply --quiescent]]
    With no options, initialize document storage. PostgreSQL upgrades schemas 3 through 10 to 11.
    SQL Server applies the document migrations through schema version 6.
    Set Storage__Provider to PostgreSql (default, ConnectionStrings__cellbridge) or SqlServer
    (ConnectionStrings__documents, Storage__RuntimeRole and Storage__RuntimePassword).
    --initialize-lists uses Lists__Provider, ConnectionStrings__lists or ConnectionStrings__lists-admin,
    Lists__RuntimeRole and Lists__RuntimePassword. Supply setup credentials.
    --collect-orphans reports by default. Stop readers and writers before --apply --quiescent.
    """;
return await OperatorCommand.RunAsync(args, usage, RunAsync, ["--initialize-lists", "--collect-orphans"], requireCommand: false);

async Task RunAsync()
{
    var flags = new HashSet<string>(StringComparer.Ordinal);
    foreach (var option in args)
    {
        if (option is not ("--collect-orphans" or "--apply" or "--quiescent" or "--initialize-lists"))
            throw new UsageException("Unknown storage setup option.");
        if (!flags.Add(option)) throw new UsageException($"Duplicate option {option}.");
    }
    var initializeLists = flags.Contains("--initialize-lists");
    var collectOrphans = flags.Contains("--collect-orphans");
    if (initializeLists && args.Length != 1)
        throw new UsageException("--initialize-lists cannot be combined with other options.");
    if (!initializeLists && !collectOrphans && args.Length != 0)
        throw new UsageException("--apply and --quiescent require --collect-orphans.");
    if (flags.Contains("--apply") && !flags.Contains("--quiescent"))
        throw new UsageException("Stop all readers and writers before using --apply with --quiescent.");

    var builder = Host.CreateApplicationBuilder();
    if (initializeLists)
    {
        await ListsInitialization.RunAsync(builder.Configuration, allowExistingRole: false);
        return;
    }
    var sqlServer = SetupDatabase.IsSqlServer(builder.Configuration, "Storage:Provider");
    var connectionName = sqlServer ? "documents" : "cellbridge";
    var connectionString = builder.Configuration.GetConnectionString(connectionName);
    if (string.IsNullOrWhiteSpace(connectionString))
        throw new OperatorException($"Set ConnectionStrings__{connectionName} for storage setup.");
    var limits = builder.Configuration.GetSection("Storage").Get<StorageLimits>() ?? new StorageLimits();
    if (sqlServer)
    {
        if (collectOrphans)
        {
            var options = new DbContextOptionsBuilder<SqlServerDocumentDbContext>().UseSqlServer(connectionString).Options;
            var report = await new CellBridge.Storage.SqlServer.StorageMaintenance(options, limits).CollectOrphansAsync(
                apply: flags.Contains("--apply"),
                quiescent: flags.Contains("--quiescent"));
            Console.WriteLine(System.Text.Json.JsonSerializer.Serialize(report));
            return;
        }
        var role = builder.Configuration["Storage:RuntimeRole"];
        var password = builder.Configuration["Storage:RuntimePassword"];
        SetupDatabase.ValidateSqlCredentials(role, password);
        await new SqlServerStorageMigrator(new DbContextOptionsBuilder<SqlServerDocumentDbContext>()
            .UseSqlServer(connectionString).Options, limits).MigrateAsync();
        await using var connection = new SqlConnection(connectionString);
        await connection.OpenAsync();
        var identifier = await SetupDatabase.CreateSqlUserAsync(connection, role!, password!);
        var grants = $$"""
            GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_documents.documents TO {{identifier}};
            GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_documents.snapshots TO {{identifier}};
            GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_documents.metadata TO {{identifier}};
            GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_documents.revisions TO {{identifier}};
            GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_documents.reservations TO {{identifier}};
            GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_documents.recovery_receipts TO {{identifier}};
            GRANT SELECT,INSERT ON cellbridge_documents.objects TO {{identifier}};
            GRANT SELECT,INSERT ON cellbridge_documents.chunks TO {{identifier}};
            GRANT SELECT ON cellbridge_documents.schema_version TO {{identifier}};
            """;
        await using (var grant = new SqlCommand(grants, connection)) await grant.ExecuteNonQueryAsync();
        foreach (var table in new[] { "heads", "coordination", "editors", "partitions", "bindings", "paths", "deliveries", "references", "mappings" })
        {
            await using var grant = new SqlCommand($"GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_documents.[repository_{table}] TO {identifier}", connection);
            await grant.ExecuteNonQueryAsync();
        }
        foreach (var table in new[] { "elements", "graph", "binding_changes", "checkpoints", "revisions", "receipts", "deltas", "mapping_roots", "mapping_claims" })
        {
            await using var grant = new SqlCommand($"GRANT SELECT,INSERT ON cellbridge_documents.[repository_{table}] TO {identifier}", connection);
            await grant.ExecuteNonQueryAsync();
        }
        if (limits.RetainLatestRevisions.HasValue)
        {
            await using var grant = new SqlCommand($"GRANT DELETE ON cellbridge_documents.repository_revisions TO {identifier}", connection);
            await grant.ExecuteNonQueryAsync();
        }
        await using var visibilityGrant = new SqlCommand($"GRANT SELECT,INSERT ON cellbridge_documents.repository_visibility TO {identifier}; GRANT UPDATE (EndSequence) ON cellbridge_documents.repository_visibility TO {identifier}", connection);
        await visibilityGrant.ExecuteNonQueryAsync();
        await using var mappingIntervalsGrant = new SqlCommand($"GRANT SELECT,INSERT ON cellbridge_documents.repository_mapping_intervals TO {identifier}; GRANT UPDATE (EndSequence) ON cellbridge_documents.repository_mapping_intervals TO {identifier}", connection);
        await mappingIntervalsGrant.ExecuteNonQueryAsync();

        var runtimeConnection = new SqlConnectionStringBuilder(connectionString) { UserID = role!, Password = password!, IntegratedSecurity = false };
        var runtimeOptions = new DbContextOptionsBuilder<SqlServerDocumentDbContext>().UseSqlServer(runtimeConnection.ConnectionString).Options;
        await new StorageProvider(new SqlServerStateStore(runtimeOptions, limits), new SqlServerContentStore(runtimeOptions, limits.MaxObjectBytes), limits).CheckHealthAsync();
        Console.WriteLine("CellBridge SQL Server document schema version 6 and restricted runtime login are ready.");
        return;
    }

    await using var source = NpgsqlDataSource.Create(connectionString);
    if (collectOrphans)
    {
        var report = await new CellBridge.Storage.PostgreSql.StorageMaintenance(source, limits).CollectOrphansAsync(
            apply: flags.Contains("--apply"),
            quiescent: flags.Contains("--quiescent"),
            fileSystemRoot: builder.Configuration["Storage:ContentRoot"]);
        Console.WriteLine(System.Text.Json.JsonSerializer.Serialize(report));
    }
    else
    {
        IContentStore? migrationContent = builder.Configuration["Storage:ContentRoot"] is { Length: > 0 } root
            ? new PostgreSqlFileSystemContentStore(source, root, limits.MaxObjectBytes) : null;
        await new PostgreSqlStorageMigrator(source, limits, migrationContent).MigrateAsync();
        await AuthenticationDatabase.InitializeAsync(connectionString);
        Console.WriteLine("CellBridge storage schema version 11 and authentication schema version 1 are ready.");
    }
}
