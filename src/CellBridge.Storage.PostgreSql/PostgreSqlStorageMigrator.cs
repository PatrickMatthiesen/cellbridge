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

            await ValidateHistoryAsync(conn, npgsqlTransaction, expectApplied: hasSchema, cancellationToken);
            if (!hasSchema)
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

    private static async Task ValidateHistoryAsync(NpgsqlConnection connection, NpgsqlTransaction transaction,
        bool expectApplied, CancellationToken cancellationToken)
    {
        await using var command = new NpgsqlCommand($"""
            SELECT CASE WHEN $1 THEN count(*) = 1 AND bool_and("MigrationId" COLLATE "C" = $2 AND "ProductVersion" IS NOT NULL)
                ELSE count(*) = 0 END
            FROM "{CellBridgeDbContext.MigrationsHistoryTable}"
            """, connection, transaction);
        command.Parameters.AddWithValue(expectApplied);
        command.Parameters.AddWithValue(InitialNormalizedDocumentStorage.MigrationId);
        if (await command.ExecuteScalarAsync(cancellationToken) is not true)
            throw new StorageUnavailableException("Unsupported or inconsistent document migration history; persisted data was not changed.");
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
