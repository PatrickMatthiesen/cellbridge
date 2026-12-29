using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.Data.SqlClient;

namespace CellBridge.Storage.SqlServer;

internal sealed partial class SqlServerDocumentDatabase : IDocumentDatabase<SqlServerDocumentDbContext>, IDocumentLocking<SqlServerDocumentDbContext>
{
    internal const string MigrationGate = "CellBridge.Documents.Migrations";
    public static DbContextOptions<SqlServerDocumentDbContext> Normalize(
        DbContextOptions<SqlServerDocumentDbContext> options)
    {
        ArgumentNullException.ThrowIfNull(options);
        using var check = new SqlServerDocumentDbContext(options);
        if (!check.Database.IsSqlServer()) throw new ArgumentException("Configure the SQL Server EF provider.", nameof(options));
        if (check.Database.CreateExecutionStrategy().RetriesOnFailure)
            throw new ArgumentException("CellBridge owns explicit transactions. Do not enable EnableRetryOnFailure.", nameof(options));
        return new DbContextOptionsBuilder<SqlServerDocumentDbContext>(options)
            .UseSqlServer(sql => sql.MigrationsHistoryTable(SqlServerDocumentDbContext.MigrationsHistoryTable,
                SqlServerDocumentDbContext.Schema))
            .UseQueryTrackingBehavior(QueryTrackingBehavior.TrackAll)
            .ConfigureWarnings(warnings => warnings.Ignore(RelationalEventId.MigrationsUserTransactionWarning)).Options;
    }

    public static Task ConfigureTransactionAsync(SqlServerDocumentDbContext context, CancellationToken ct)
    {
        context.Database.AutoSavepointsEnabled = false;
        // Required for DML and seeks on the filtered computed catalog index.
        return context.Database.ExecuteSqlRawAsync("""
            SET XACT_ABORT ON; SET LOCK_TIMEOUT 10000;
            SET ANSI_NULLS, ANSI_PADDING, ANSI_WARNINGS, ARITHABORT, CONCAT_NULL_YIELDS_NULL, QUOTED_IDENTIFIER ON;
            SET NUMERIC_ROUNDABORT OFF;
            """, ct);
    }

    public static Task LockAsync(SqlServerDocumentDbContext context, string resource, CancellationToken ct, string mode = "Exclusive") =>
        context.Database.ExecuteSqlAsync($"""
            DECLARE @result int;
            EXEC @result = sys.sp_getapplock @Resource={resource}, @LockMode={mode},
                @LockOwner='Transaction', @LockTimeout=10000;
            IF @result < 0 THROW 51000, 'CellBridge storage coordination timed out.', 1;
            """, ct);

    public static async Task CheckConfigurationAsync(SqlServerDocumentDbContext db, CancellationToken ct)
    {
        await CheckSchemaVersionAsync(db, ct);
        await CheckDurabilityAsync(db, ct);
    }

    internal static async Task CheckSchemaVersionAsync(SqlServerDocumentDbContext db, CancellationToken ct, int expectedVersion = 2)
    {
        var versions = await db.SchemaVersions.AsNoTracking().OrderBy(row => row.Id).Take(2).ToListAsync(ct);
        if (versions.Count != 1 || versions[0].Id != 1 || versions[0].Version != expectedVersion)
            throw new StorageUnavailableException($"Document schema version {expectedVersion} is required. Run explicit storage initialization.");
    }

    internal static async Task CheckSchemaLayoutAsync(SqlServerDocumentDbContext db, CancellationToken ct)
    {
        var columns = await db.Database.SqlQueryRaw<SchemaColumn>("""
            SELECT document_table.name AS TableName, document_column.name AS ColumnName,
                TYPE_NAME(document_column.system_type_id) AS TypeName, document_column.max_length AS ByteLength,
                document_column.collation_name AS Collation, document_column.is_nullable AS IsNullable
            FROM sys.tables document_table
            JOIN sys.columns document_column ON document_column.object_id = document_table.object_id
            WHERE document_table.schema_id = SCHEMA_ID(N'cellbridge_documents')
            """).ToListAsync(ct);
        var actual = columns.ToDictionary(column => (column.TableName, column.ColumnName));
        foreach (var table in db.Model.GetRelationalModel().Tables)
        foreach (var column in table.Columns)
        {
            if (!actual.TryGetValue((table.Name, column.Name), out var stored) ||
                (table.Name == "repository_revisions" && !column.IsNullable && stored.IsNullable) ||
                (column.StoreType is "varchar(64)" or "char(64)" &&
                    (stored.TypeName != column.StoreType[..^4] || stored.ByteLength != 64 || stored.Collation != RepositoryModel.BinaryKeyCollation)) ||
                (table.Name is "repository_collaboration" or "repository_collaboration_pages" &&
                    (stored.IsNullable != column.IsNullable || column.StoreType != stored.StoreType ||
                        column.Name == "Key" && stored.Collation != RepositoryModel.BinaryKeyCollation)))
                throw new StorageUnavailableException("The document database does not match the normalized storage schema.");
        }

        var constraintsAndIndexes = await db.Database.SqlQueryRaw<int>("""
            SELECT CASE WHEN NOT EXISTS (
                SELECT 1 FROM (VALUES
                    (N'cellbridge_documents.schema_version', N'schema_singleton'),
                    (N'cellbridge_documents.objects', N'objects_length'),
                    (N'cellbridge_documents.chunks', N'chunks_ordinal'),
                    (N'cellbridge_documents.chunks', N'chunks_length'),
                    (N'cellbridge_documents.repository_revisions', N'CK_repository_revisions_projection'),
                    (N'cellbridge_documents.repository_collaboration_pages', N'CK_repository_collaboration_pages_key'),
                    (N'cellbridge_documents.repository_collaboration_pages', N'CK_repository_collaboration_pages_data')
                ) AS expected(table_name, constraint_name)
                WHERE NOT EXISTS (
                    SELECT 1 FROM sys.check_constraints
                    WHERE parent_object_id = OBJECT_ID(expected.table_name, N'U')
                        AND name = expected.constraint_name AND is_disabled = 0 AND is_not_trusted = 0
                        AND is_not_for_replication = 0
                )
            ) AND EXISTS (
                SELECT 1 FROM sys.foreign_keys
                WHERE parent_object_id = OBJECT_ID(N'cellbridge_documents.repository_collaboration_pages', N'U')
                    AND referenced_object_id = OBJECT_ID(N'cellbridge_documents.repository_collaboration', N'U')
                    AND name = N'FK_repository_collaboration_pages_room' AND delete_referential_action = 1
                    AND is_disabled = 0 AND is_not_trusted = 0 AND is_not_for_replication = 0
            ) AND NOT EXISTS (
                SELECT 1 FROM (VALUES
                    (N'cellbridge_documents.repository_collaboration', N'PK_repository_collaboration', 1),
                    (N'cellbridge_documents.repository_collaboration', N'IX_repository_collaboration_expires', 0),
                    (N'cellbridge_documents.repository_collaboration_pages', N'PK_repository_collaboration_pages', 1),
                    (N'cellbridge_documents.repository_collaboration_pages', N'IX_repository_collaboration_pages_version', 0)
                ) AS expected(table_name, index_name, is_primary)
                WHERE NOT EXISTS (
                    SELECT 1 FROM sys.indexes idx
                    WHERE idx.object_id = OBJECT_ID(expected.table_name, N'U') AND idx.name = expected.index_name
                        AND idx.is_primary_key = expected.is_primary AND idx.has_filter = 0
                        AND idx.is_disabled = 0 AND idx.is_hypothetical = 0
                )
            ) AND EXISTS (
                SELECT 1 FROM sys.indexes idx
                JOIN sys.index_columns key_column ON key_column.object_id = idx.object_id
                    AND key_column.index_id = idx.index_id AND key_column.key_ordinal = 1
                JOIN sys.columns col ON col.object_id = key_column.object_id AND col.column_id = key_column.column_id
                WHERE idx.object_id = OBJECT_ID(N'cellbridge_documents.repository_references', N'U')
                    AND idx.name = N'IX_repository_references_pending' AND idx.has_filter = 1
                    AND idx.type = 2 AND idx.is_unique = 0 AND idx.is_disabled = 0 AND idx.is_hypothetical = 0
                    AND col.name = N'IsPending' AND col.system_type_id = TYPE_ID(N'bit')
                    AND col.is_nullable = 0 AND col.is_computed = 0
                    AND NOT EXISTS (
                        SELECT 1 FROM sys.index_columns extra_key
                        WHERE extra_key.object_id = idx.object_id AND extra_key.index_id = idx.index_id
                            AND extra_key.key_ordinal > 1
                    )
                    AND idx.filter_definition COLLATE Latin1_General_100_BIN2 = N'([IsPending]=(1))'
            ) THEN 1 ELSE 0 END AS Value
            """).SingleAsync(ct);
        if (constraintsAndIndexes != 1)
            throw new StorageUnavailableException("The document database is missing normalized storage constraints or indexes.");
    }

    private sealed class SchemaColumn
    {
        public required string TableName { get; set; }
        public required string ColumnName { get; set; }
        public required string TypeName { get; set; }
        public short ByteLength { get; set; }
        public string? Collation { get; set; }
        public bool IsNullable { get; set; }
        public string StoreType => TypeName switch
        {
            "varchar" => $"varchar({ByteLength})",
            "varbinary" when ByteLength == -1 => "varbinary(max)",
            _ => TypeName,
        };
    }

    public static async Task CheckDurabilityAsync(SqlServerDocumentDbContext db, CancellationToken ct)
    {
        var delayed = await db.Database.SqlQueryRaw<string>(
            "SELECT delayed_durability_desc AS Value FROM sys.databases WHERE database_id=DB_ID()").SingleAsync(ct);
        if (delayed != "DISABLED")
            throw new StorageUnavailableException("CellBridge requires database delayed durability to be DISABLED.");
    }

    public static bool IsDatabaseException(Exception ex) => ex is SqlException or DbUpdateConcurrencyException ||
        ex.InnerException is not null && IsDatabaseException(ex.InnerException);

    private readonly DbContextOptions<SqlServerDocumentDbContext> options;
    private readonly PooledDbContextFactory<SqlServerDocumentDbContext>? factory;
    internal SqlServerDocumentDatabase(DbContextOptions<SqlServerDocumentDbContext> options)
    {
        this.options = options;
        factory = CreateRuntimeFactory(options);
    }
    // A caller-supplied connection has its own lifetime and open count.
    internal static PooledDbContextFactory<SqlServerDocumentDbContext>? CreateRuntimeFactory(
        DbContextOptions<SqlServerDocumentDbContext> options) =>
        options.Extensions.OfType<RelationalOptionsExtension>().Any(extension => extension.Connection is not null)
            ? null : new(options);
    public SqlServerDocumentDbContext CreateContext() => factory?.CreateDbContext() ?? new(options);
    public IDocumentLocking<SqlServerDocumentDbContext> Locks => this;
    public Task ConfigureAsync(SqlServerDocumentDbContext db, CancellationToken ct) => ConfigureTransactionAsync(db, ct);
    Task IDocumentDatabase<SqlServerDocumentDbContext>.CheckConfigurationAsync(SqlServerDocumentDbContext db, CancellationToken ct) => CheckConfigurationAsync(db, ct);
    bool IDocumentDatabase<SqlServerDocumentDbContext>.IsDatabaseException(Exception ex) => IsDatabaseException(ex);
    public Task ContentAsync(SqlServerDocumentDbContext db, string key, CancellationToken ct) => LockAsync(db, "CellBridge.Content." + key, ct);
    public async Task<bool> InsertObjectAsync(SqlServerDocumentDbContext db, ContentHandle handle, CancellationToken ct)
    {
        if (CanInsertChunksDirectly(db))
        {
            // The caller already owns this key's transaction lock. Persist the
            // principal before inserting chunks directly against its foreign key.
            var inserted = await db.Database.SqlQueryRaw<string>("""
                INSERT INTO [cellbridge_documents].[objects] ([Key], [Length], [Sha256])
                OUTPUT inserted.[Key]
                SELECT @key, @length, @key
                WHERE NOT EXISTS (SELECT 1 FROM [cellbridge_documents].[objects] WHERE [Key]=@key)
                """, new SqlParameter("@key", System.Data.SqlDbType.Char, 64) { Value = handle.Key },
                new SqlParameter("@length", handle.Length)).ToArrayAsync(ct);
            return inserted.Length != 0;
        }
        if (await db.Objects.AnyAsync(row => row.ObjectKey == handle.Key, ct)) return false;
        db.Objects.Add(new ObjectRow { ObjectKey = handle.Key, Length = handle.Length, Sha256 = handle.Sha256 });
        return true;
    }
}
