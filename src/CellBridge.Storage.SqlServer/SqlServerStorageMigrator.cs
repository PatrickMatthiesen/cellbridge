using CellBridge.Storage.Abstractions;
using CellBridge.Storage.SqlServer.Migrations;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.SqlServer;

/// <summary>Explicit consumer initialization. Constructors and requests never change the schema.</summary>
public sealed class SqlServerStorageMigrator
{
    private readonly DbContextOptions<SqlServerDocumentDbContext> options;

    public SqlServerStorageMigrator(DbContextOptions<SqlServerDocumentDbContext> options, StorageLimits? limits = null)
    {
        this.options = SqlServerDocumentDatabase.Normalize(options);
        (limits ?? new()).Validate();
    }

    public async Task MigrateAsync(CancellationToken cancellationToken = default)
    {
        await using var db = new SqlServerDocumentDbContext(options);
        try
        {
            await using var transaction = await db.Database.BeginTransactionAsync(cancellationToken);
            await SqlServerDocumentDatabase.ConfigureTransactionAsync(db, cancellationToken);
            await SqlServerDocumentDatabase.CheckDurabilityAsync(db, cancellationToken);
            await SqlServerDocumentDatabase.LockAsync(db, SqlServerDocumentDatabase.MigrationGate, cancellationToken);
            var applied = (await db.Database.GetAppliedMigrationsAsync(cancellationToken)).ToArray();
            var hasSchema = await db.Database.SqlQueryRaw<int>(
                "SELECT CASE WHEN OBJECT_ID(N'cellbridge_documents.schema_version', N'U') IS NULL THEN 0 ELSE 1 END AS Value")
                .SingleAsync(cancellationToken) == 1;
            if (hasSchema ? !applied.SequenceEqual([InitialNormalizedDocumentStorage.MigrationId], StringComparer.Ordinal) : applied.Length != 0)
                throw new StorageUnavailableException("Unsupported document migration history; persisted data was not changed.");
            if (!hasSchema)
                await db.Database.MigrateAsync(cancellationToken);
            await SqlServerDocumentDatabase.CheckSchemaLayoutAsync(db, cancellationToken);
            await SqlServerDocumentDatabase.CheckSchemaVersionAsync(db, cancellationToken);
            await transaction.CommitAsync(cancellationToken);
        }
        catch (SqlException error) when (error.Number is 207 or 208 or 2714)
        {
            throw new StorageUnavailableException("The document database does not match the normalized storage schema.", error);
        }
        // ALTER DATABASE is outside the schema transaction and only runs after validation.
        if (await db.Database.SqlQueryRaw<int>("SELECT CAST(snapshot_isolation_state AS int) AS Value FROM sys.databases WHERE database_id=DB_ID()").SingleAsync(cancellationToken) != 1)
            await db.Database.ExecuteSqlRawAsync("ALTER DATABASE CURRENT SET ALLOW_SNAPSHOT_ISOLATION ON", cancellationToken);
    }
}
