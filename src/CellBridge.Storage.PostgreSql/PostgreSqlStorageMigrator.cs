using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql.Migrations;
using Microsoft.EntityFrameworkCore;
using Npgsql;

namespace CellBridge.Storage.PostgreSql;

/// <summary>Applies library-owned storage migrations when the consumer explicitly invokes it.</summary>
public sealed class PostgreSqlStorageMigrator
{
    private readonly DbContextOptions<CellBridgeDbContext> _options;

    public PostgreSqlStorageMigrator(NpgsqlDataSource source, StorageLimits? limits = null)
        : this(PostgreSqlDatabase.CreateOptions(source), limits) { }

    public PostgreSqlStorageMigrator(DbContextOptions<CellBridgeDbContext> options, StorageLimits? limits = null)
    {
        _options = PostgreSqlDatabase.NormalizeOptions(options);
        (limits ?? new StorageLimits()).Validate();
    }

    public async Task MigrateAsync(CancellationToken cancellationToken = default)
    {
        await using var context = new CellBridgeDbContext(_options);
        await context.Database.OpenConnectionAsync(cancellationToken);
        var connection = (NpgsqlConnection)context.Database.GetDbConnection();
        await using var migrationLock = new NpgsqlCommand("SELECT pg_advisory_lock(748219351)", connection);
        await migrationLock.ExecuteNonQueryAsync(cancellationToken);
        try
        {
            await using var transaction = await context.Database.BeginTransactionAsync(cancellationToken);
            var (conn, npgsqlTransaction) = PostgreSqlDatabase.GetTransaction(context);
            await ConfigureMigrationTransactionAsync(context, cancellationToken);

            var hasSchema = await HasSchemaTableAsync(conn, npgsqlTransaction, cancellationToken);
            if (hasSchema)
            {
                await using (var schemaGate = new NpgsqlCommand(
                    "LOCK TABLE cellbridge_schema IN ACCESS EXCLUSIVE MODE", conn, npgsqlTransaction))
                    await schemaGate.ExecuteNonQueryAsync(cancellationToken);

                var versions = await context.SchemaVersions.AsNoTracking().Select(row => row.Version).ToListAsync(cancellationToken);
                if (versions.Count != 1)
                    throw new StorageUnavailableException(versions.Count == 0
                        ? "Missing storage schema version."
                        : "Multiple storage schema versions.");
                if (versions[0] != 1)
                    throw new StorageUnavailableException(
                        "Unsupported storage schema. Only schema version 1 is supported; persisted data was not changed.");
            }

            await CreateHistoryTableAsync(conn, npgsqlTransaction, cancellationToken);
            await ValidateHistoryAsync(conn, npgsqlTransaction, expectApplied: hasSchema, cancellationToken);

            await context.Database.MigrateAsync(cancellationToken);
            await PostgreSqlDocumentDatabase.ValidateRecoverySchemaAsync(conn, npgsqlTransaction, cancellationToken);
            await PostgreSqlStateStore.ConfigureTransactionAsync(context, cancellationToken);
            await transaction.CommitAsync(cancellationToken);
        }
        finally
        {
            await using var unlock = new NpgsqlCommand("SELECT pg_advisory_unlock(748219351)", connection);
            await unlock.ExecuteNonQueryAsync(CancellationToken.None);
        }
    }

    private static async Task<bool> HasSchemaTableAsync(NpgsqlConnection connection, NpgsqlTransaction transaction,
        CancellationToken cancellationToken)
    {
        await using var command = new NpgsqlCommand("SELECT to_regclass('cellbridge_schema') IS NOT NULL", connection, transaction);
        return (bool)(await command.ExecuteScalarAsync(cancellationToken))!;
    }

    private static Task ConfigureMigrationTransactionAsync(CellBridgeDbContext context,
        CancellationToken cancellationToken) => context.Database.ExecuteSqlRawAsync(
            "SET LOCAL synchronous_commit=on; SET LOCAL lock_timeout='5s'; SET LOCAL statement_timeout='30s'",
            cancellationToken);

    private static async Task ValidateHistoryAsync(NpgsqlConnection connection, NpgsqlTransaction transaction,
        bool expectApplied, CancellationToken cancellationToken)
    {
        await using var command = new NpgsqlCommand(
            $"SELECT \"MigrationId\" FROM \"{CellBridgeDbContext.MigrationsHistoryTable}\"", connection, transaction);
        await using var reader = await command.ExecuteReaderAsync(cancellationToken);
        var applied = new HashSet<string>(StringComparer.Ordinal);
        while (await reader.ReadAsync(cancellationToken))
        {
            var migration = reader.GetString(0);
            applied.Add(migration);
            if (!(expectApplied && migration == InitialNormalizedDocumentStorage.MigrationId))
                throw new StorageUnavailableException("Unsupported or inconsistent document migration history; persisted data was not changed.");
        }
        if (expectApplied && !applied.Contains(InitialNormalizedDocumentStorage.MigrationId))
            throw new StorageUnavailableException("The document storage schema is missing its migration history.");
    }

    private static async Task CreateHistoryTableAsync(NpgsqlConnection connection,
        NpgsqlTransaction transaction, CancellationToken cancellationToken)
    {
        await using var command = new NpgsqlCommand($"""
            CREATE TABLE IF NOT EXISTS "{CellBridgeDbContext.MigrationsHistoryTable}" (
                "MigrationId" character varying(150) NOT NULL,
                "ProductVersion" character varying(32) NOT NULL,
                CONSTRAINT "PK_{CellBridgeDbContext.MigrationsHistoryTable}" PRIMARY KEY ("MigrationId")
            )
            """, connection, transaction);
        await command.ExecuteNonQueryAsync(cancellationToken);
    }
}
