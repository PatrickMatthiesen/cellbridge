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
                await using var schemaGate = new NpgsqlCommand(
                    "LOCK TABLE cellbridge_schema IN ACCESS EXCLUSIVE MODE", conn, npgsqlTransaction);
                await schemaGate.ExecuteNonQueryAsync(cancellationToken);
            }
            else
                await CreateHistoryTableAsync(conn, npgsqlTransaction, cancellationToken);

            var appliedMigrations = await ValidateHistoryAsync(conn, npgsqlTransaction, hasSchema, cancellationToken);
            if (appliedMigrations == 1)
                await PostgreSqlDocumentDatabase.CheckConfigurationAsync(context, cancellationToken, expectedVersion: 1);
            if (appliedMigrations < 2)
                await context.Database.MigrateAsync(cancellationToken);
            await PostgreSqlDocumentDatabase.CheckSchemaLayoutAsync(context, cancellationToken);
            await PostgreSqlDocumentDatabase.CheckConfigurationAsync(context, cancellationToken);
            await PostgreSqlDocumentDatabase.ValidateRecoverySchemaAsync(conn, npgsqlTransaction, cancellationToken);
            await transaction.CommitAsync(cancellationToken);
        }
        catch (PostgresException error) when (error.SqlState is PostgresErrorCodes.UndefinedTable or
            PostgresErrorCodes.UndefinedColumn or PostgresErrorCodes.DuplicateTable)
        {
            throw new StorageUnavailableException("The document database does not match the normalized storage schema.", error);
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

    private static async Task<int> ValidateHistoryAsync(NpgsqlConnection connection, NpgsqlTransaction transaction,
        bool hasSchema, CancellationToken cancellationToken)
    {
        await using var command = new NpgsqlCommand($"""
            SELECT CASE
                WHEN NOT $1 AND count(*) = 0 THEN 0
                WHEN $1 AND count(*) BETWEEN 1 AND 2
                    AND count(*) FILTER (WHERE "MigrationId" COLLATE "C" = $2) = 1
                    AND bool_and("MigrationId" COLLATE "C" IN ($2, $3) AND "ProductVersion" IS NOT NULL)
                    THEN count(*)::integer
                ELSE -1 END
            FROM "{CellBridgeDbContext.MigrationsHistoryTable}"
            """, connection, transaction);
        command.Parameters.AddWithValue(hasSchema);
        command.Parameters.AddWithValue(InitialNormalizedDocumentStorage.MigrationId);
        command.Parameters.AddWithValue(AddRepositoryCollaboration.MigrationId);
        var count = (int)(await command.ExecuteScalarAsync(cancellationToken))!;
        if (count < 0)
            throw new StorageUnavailableException("Unsupported or inconsistent document migration history; persisted data was not changed.");
        return count;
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
