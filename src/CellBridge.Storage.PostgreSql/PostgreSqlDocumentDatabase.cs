using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Npgsql;

namespace CellBridge.Storage.PostgreSql;

internal sealed partial class PostgreSqlDocumentDatabase : IDocumentDatabase<CellBridgeDbContext>, IDocumentLocking<CellBridgeDbContext>
{
    private readonly DbContextOptions<CellBridgeDbContext> options;
    private readonly PooledDbContextFactory<CellBridgeDbContext>? factory;
    public PostgreSqlDocumentDatabase(DbContextOptions<CellBridgeDbContext> options)
    {
        this.options = options;
        factory = PostgreSqlDatabase.CreateRuntimeFactory(options);
    }
    public CellBridgeDbContext CreateContext() => factory?.CreateDbContext() ?? new(options);
    public IDocumentLocking<CellBridgeDbContext> Locks => this;
    public Task ConfigureAsync(CellBridgeDbContext db, CancellationToken ct) => ConfigureSettingsAsync(db, ct);
    Task IDocumentDatabase<CellBridgeDbContext>.CheckConfigurationAsync(CellBridgeDbContext db, CancellationToken ct) =>
        CheckConfigurationAsync(db, ct);

    internal static async Task CheckConfigurationAsync(CellBridgeDbContext db, CancellationToken ct)
    {
        if (!await ValidateDatabaseConfigurationAsync(db, ct))
            throw new StorageUnavailableException("Storage requires fsync=on and exactly schema version 1.");
    }
    public bool IsDatabaseException(Exception ex) => PostgreSqlDatabase.IsDatabaseException(ex);
    // INSERT ON CONFLICT waits on the exact unique object key. No advisory creation lock is needed.
    public Task ContentAsync(CellBridgeDbContext db, string key, CancellationToken ct) => Task.CompletedTask;
    public async Task<bool> InsertObjectAsync(CellBridgeDbContext db, ContentHandle handle, CancellationToken ct)
    {
        var (connection, transaction) = PostgreSqlDatabase.GetTransaction(db);
        await using var command = new NpgsqlCommand("INSERT INTO cellbridge_objects VALUES ($1,$2,$1) ON CONFLICT DO NOTHING", connection, transaction);
        command.Parameters.AddWithValue(handle.Key);
        command.Parameters.AddWithValue(handle.Length);
        return await command.ExecuteNonQueryAsync(ct) != 0;
    }

    internal static async Task ConfigureTransactionAsync(CellBridgeDbContext context, CancellationToken cancellationToken)
    {
        await CheckConfigurationAsync(context, cancellationToken);
        await ConfigureSettingsAsync(context, cancellationToken);
    }

    internal static async Task CheckSchemaLayoutAsync(CellBridgeDbContext db, CancellationToken ct)
    {
        var (connection, transaction) = PostgreSqlDatabase.GetTransaction(db);
        var tables = db.Model.GetRelationalModel().Tables.ToArray();
        await using var columns = new NpgsqlCommand("""
            SELECT relation.relname, attribute.attname, format_type(attribute.atttypid, attribute.atttypmod), attribute.attnotnull
            FROM unnest($1::text[]) AS expected(name)
            JOIN pg_class relation ON relation.oid = to_regclass(expected.name) AND relation.relkind = 'r'
            JOIN pg_attribute attribute ON attribute.attrelid = relation.oid
                AND attribute.attnum > 0 AND NOT attribute.attisdropped
            """, connection, transaction);
        columns.Parameters.AddWithValue(tables.Select(table => table.Name).ToArray());
        var actual = new Dictionary<(string Table, string Column, string Type), bool>();
        await using (var reader = await columns.ExecuteReaderAsync(ct))
            while (await reader.ReadAsync(ct))
                actual.Add((reader.GetString(0), reader.GetString(1), reader.GetString(2)), reader.GetBoolean(3));
        if (tables.Any(table => table.Columns.Any(column =>
            !actual.TryGetValue((table.Name, column.Name, column.StoreType), out var required) ||
            (table.Name == "cellbridge_repository_revisions" && !column.IsNullable && !required))))
            throw new StorageUnavailableException("The document database does not match the normalized storage schema.");

        await using var constraints = new NpgsqlCommand("""
            SELECT NOT EXISTS (
                SELECT 1 FROM (VALUES
                    ('cellbridge_schema', 'cellbridge_schema_singleton_check'),
                    ('cellbridge_objects', 'cellbridge_objects_length_check'),
                    ('cellbridge_objects', 'cellbridge_objects_object_key_check'),
                    ('cellbridge_objects', 'cellbridge_objects_sha256_check'),
                    ('cellbridge_chunks', 'cellbridge_chunks_ordinal_check'),
                    ('cellbridge_chunks', 'cellbridge_chunks_length_check'),
                    ('cellbridge_repository_revisions', 'CK_repository_revisions_projection')
                ) AS expected(table_name, constraint_name)
                WHERE NOT EXISTS (
                    SELECT 1 FROM pg_constraint
                    WHERE conrelid = to_regclass(expected.table_name) AND conname = expected.constraint_name
                        AND contype = 'c' AND convalidated
                )
            ) AND EXISTS (
                SELECT 1 FROM pg_index index_definition
                JOIN pg_class index_relation ON index_relation.oid = index_definition.indexrelid
                JOIN pg_am access_method ON access_method.oid = index_relation.relam
                JOIN pg_attribute key ON key.attrelid = index_definition.indrelid AND key.attnum = index_definition.indkey[0]
                WHERE index_definition.indrelid = to_regclass('cellbridge_repository_references')
                    AND index_relation.relname = 'IX_repository_references_pending' AND access_method.amname = 'btree'
                    AND index_definition.indisvalid AND index_definition.indisready AND index_definition.indislive
                    AND NOT index_definition.indisunique AND index_definition.indnkeyatts = 1
                    AND key.attname = 'IsPending' AND key.attnotnull AND NOT key.attisdropped AND key.attgenerated = ''
                    AND pg_get_expr(index_definition.indpred, index_definition.indrelid) = '("IsPending" = true)'
            )
            """, connection, transaction);
        if (await constraints.ExecuteScalarAsync(ct) is not true)
            throw new StorageUnavailableException("The document database is missing normalized storage constraints or indexes.");
    }

    internal static async Task ValidateRecoverySchemaAsync(NpgsqlConnection connection,
        NpgsqlTransaction transaction, CancellationToken cancellationToken)
    {
        await using var command = new NpgsqlCommand("""
            SELECT count(*) = 1 AND min(version) = 1 AND max(version) = 1
            FROM cellbridge_recovery_schema
            """, connection, transaction);
        if (await command.ExecuteScalarAsync(cancellationToken) is not true)
            throw new StorageUnavailableException("Unsupported recovery schema; version 1 is required.");
    }

    private static Task ConfigureSettingsAsync(CellBridgeDbContext context, CancellationToken cancellationToken)
    {
        // Every caller owns the transaction and abandons it after a failed save.
        // Savepoints add work but cannot make these transactions reusable.
        context.Database.AutoSavepointsEnabled = false;
        return context.Database.ExecuteSqlRawAsync("SET LOCAL synchronous_commit=on; SET LOCAL lock_timeout='5s'; SET LOCAL statement_timeout='30s'", cancellationToken);
    }

    private static Task<bool> ValidateDatabaseConfigurationAsync(CellBridgeDbContext context,
        CancellationToken cancellationToken) => context.Database.SqlQueryRaw<bool>("""
            SELECT count(*) = 1 AND bool_and(singleton AND version = 1)
                AND current_setting('fsync') = 'on' AS "Value"
            FROM cellbridge_schema
            """).SingleAsync(cancellationToken);
}
