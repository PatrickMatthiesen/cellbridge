using System.Data;
using System.Text;
using System.Text.Json;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.SqlServer.Infrastructure.Internal;

namespace CellBridge.Storage.SqlServer;

internal sealed partial class SqlServerDocumentDatabase
{
    // Atomic saves can supply the state store's context. Check the actual EF
    // model and hooks used by this transaction before using provider SQL.
    private static bool UsesDefaultModel(SqlServerDocumentDbContext db) =>
        db.GetService<IDbContextOptions>().FindExtension<CoreOptionsExtension>() is not
            ({ Model: not null } or { InternalServiceProvider: not null } or { ReplacedServices.Count: > 0 });

    private static bool CanInsertChunksDirectly(SqlServerDocumentDbContext db) => UsesDefaultModel(db) &&
        db.GetService<IInterceptors>().Aggregate<ISaveChangesInterceptor>() is null && !db.ChangeTracker.HasChanges();

    public bool SupportsSequentialChunkReads(SqlServerDocumentDbContext db) =>
        db.Database.GetDbConnection() is SqlConnection;

    // Avoid scans over unrelated uncommitted inserts in concurrent publications.
    private const string ChunkSeek = """
        SELECT c.[Key], c.[Ordinal], c.[Bytes]
        FROM [cellbridge_documents].[chunks] AS c WITH (FORCESEEK)
        """;
    private const string RequestedKeys = """
        SELECT DISTINCT [ObjectKey] COLLATE Latin1_General_100_BIN2 AS [ObjectKey]
        FROM OPENJSON(@keys) WITH ([ObjectKey] char(64) '$')
        """;

    private static SqlParameter KeyParameter(string[] keys) =>
        new("@keys", SqlDbType.NVarChar, -1) { Value = JsonSerializer.Serialize(keys) };

#pragma warning disable EF1001 // The pinned provider's options expose the configured SQL compatibility level.
    private static bool SupportsOpenJson(SqlServerDocumentDbContext db) =>
        db.GetService<ISqlServerSingletonOptions>().SqlServerCompatibilityLevel >= 130;
#pragma warning restore EF1001

    public IQueryable<ChunkRow> ChunksAtKeys(SqlServerDocumentDbContext db, string[] keys)
    {
        if (!UsesDefaultModel(db) || keys.Length == 0) return db.Chunks.AsNoTracking().Where(row => keys.Contains(row.ObjectKey));
        if (!SupportsOpenJson(db))
            return db.Chunks.FromSqlRaw(ChunkSeek).AsNoTracking().Where(row => keys.Contains(row.ObjectKey));

        const string query = ChunkSeek + "\nINNER JOIN (" + RequestedKeys + ") AS requested ON c.[Key] = requested.[ObjectKey]";
        return db.Chunks.FromSqlRaw(query, KeyParameter(keys)).AsNoTracking();
    }

    public ContentBatchQuery ContentAtKeys(SqlServerDocumentDbContext db, string[] keys) =>
        QueryContentAtKeys(db, keys);

    internal static ContentBatchQuery QueryContentAtKeys(SqlServerDocumentDbContext db, string[] keys)
    {
        ArgumentOutOfRangeException.ThrowIfGreaterThan(keys.Length, 64);
        if (!UsesDefaultModel(db)) return new(QueryObjectsAtKeys(db, keys), db.Chunks.AsNoTracking());
        var chunks = db.Chunks.FromSqlRaw(ChunkSeek).AsNoTracking();
        if (!SupportsOpenJson(db)) return new(QueryObjectsAtKeys(db, keys), chunks);

        // The metadata side drives the left join, including objects without chunks.
        const string objects = """
            SELECT [Key], [Length], [Sha256]
            FROM [cellbridge_documents].[objects] WITH (FORCESEEK)
            WHERE [Key] IN (
            """ + RequestedKeys + ")";
        return new(db.Set<ObjectRow>().FromSqlRaw(objects, KeyParameter(keys)).AsNoTracking(), chunks);
    }

    public async Task<bool> TryInsertChunksAsync(SqlServerDocumentDbContext db, IReadOnlyList<ChunkRow> chunks, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (!CanInsertChunksDirectly(db)) return false;
        if (chunks.Count == 0) return true;
        // One statement per bounded batch, using the existing INSERT permission,
        // transaction, EF command timeout and interceptors.
        var sql = new StringBuilder("INSERT INTO [cellbridge_documents].[chunks] ([Key], [Ordinal], [Bytes]) VALUES ");
        var parameters = new List<SqlParameter>(chunks.Count * 3);
        for (var index = 0; index < chunks.Count; index++)
        {
            if (index != 0) sql.Append(',');
            sql.Append($"(@key{index},@ordinal{index},@bytes{index})");
            parameters.Add(new("@key" + index, SqlDbType.Char, 64) { Value = chunks[index].ObjectKey });
            parameters.Add(new("@ordinal" + index, SqlDbType.Int) { Value = chunks[index].Ordinal });
            parameters.Add(new("@bytes" + index, SqlDbType.VarBinary, -1) { Value = chunks[index].Bytes });
        }
        await db.Database.ExecuteSqlRawAsync(sql.ToString(), parameters, ct);
        return true;
    }
}
