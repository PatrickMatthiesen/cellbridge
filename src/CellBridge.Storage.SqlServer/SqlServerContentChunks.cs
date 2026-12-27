using System.Data;
using System.Text;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Microsoft.EntityFrameworkCore.Infrastructure;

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

    public IQueryable<ChunkRow> ChunksAtKeys(SqlServerDocumentDbContext db, string[] keys)
    {
        if (!UsesDefaultModel(db) || keys.Length == 0) return db.Chunks.AsNoTracking().Where(row => keys.Contains(row.ObjectKey));
        // Avoid scans over unrelated uncommitted chunk inserts in concurrent publications.
        var parameters = keys.Select((key, index) => new SqlParameter("@key" + index, SqlDbType.Char, 64)
            { Value = key }).ToArray();
        var names = string.Join(",", parameters.Select(parameter => parameter.ParameterName));
        var query = $"""
            SELECT [Key], [Ordinal], [Bytes]
            FROM [cellbridge_documents].[chunks] WITH (FORCESEEK)
            WHERE [Key] IN ({names})
            """;
        return db.Chunks.FromSqlRaw(query, parameters).AsNoTracking();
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
