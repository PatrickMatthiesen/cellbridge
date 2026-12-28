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

    public IQueryable<ChunkRow> ChunksAtKeys(SqlServerDocumentDbContext db, string[] keys) =>
        QueryChunksAtKeys(db, keys);

    public bool SupportsSequentialChunkReads(SqlServerDocumentDbContext db) =>
        db.Database.GetDbConnection() is SqlConnection;

    internal static IQueryable<ChunkRow> QueryChunksAtKeys(SqlServerDocumentDbContext db, string[] keys)
    {
        if (!UsesDefaultModel(db) || keys.Length == 0) return db.Chunks.AsNoTracking().Where(row => keys.Contains(row.ObjectKey));
        // Avoid scans over unrelated uncommitted chunk inserts in concurrent publications.
        const string seek = """
            SELECT c.[Key], c.[Ordinal], c.[Bytes]
            FROM [cellbridge_documents].[chunks] AS c WITH (FORCESEEK)
            """;
#pragma warning disable EF1001 // The pinned provider's options expose the configured SQL compatibility level.
        if (db.GetService<ISqlServerSingletonOptions>().SqlServerCompatibilityLevel < 130)
#pragma warning restore EF1001
            return db.Chunks.FromSqlRaw(seek).AsNoTracking().Where(row => keys.Contains(row.ObjectKey));

        const string query = seek + "\n" + """
            INNER JOIN (
                SELECT DISTINCT [ObjectKey] COLLATE Latin1_General_100_BIN2 AS [ObjectKey]
                FROM OPENJSON(@keys) WITH ([ObjectKey] char(64) '$')
            ) AS requested ON c.[Key] = requested.[ObjectKey]
            """;
        var parameter = new SqlParameter("@keys", SqlDbType.NVarChar, -1) { Value = JsonSerializer.Serialize(keys) };
        return db.Chunks.FromSqlRaw(query, parameter).AsNoTracking();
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
