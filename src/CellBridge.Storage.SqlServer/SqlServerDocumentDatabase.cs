using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.Data.SqlClient;
using System.Text;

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
        var versions = await db.SchemaVersions.AsNoTracking().Select(row => row.Version).ToListAsync(ct);
        if (versions.Count != 1 || versions[0] != 6)
            throw new StorageUnavailableException("Document schema version 6 is required. Run explicit storage initialization.");
        await CheckDurabilityAsync(db, ct);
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
    private static byte[] PathHash(string key) => System.Security.Cryptography.SHA256.HashData(Encoding.BigEndianUnicode.GetBytes(key));
    public void ValidateNamespaceFields(DocumentRow row, DocumentNamespaceState state)
    {
        if (row.RetiredPathCount != state.RetiredPathKeys.Length || !row.PathHash.AsSpan().SequenceEqual(PathHash(state.PathKey)))
            throw new StorageCorruptionException("The current namespace index disagrees with its snapshot.");
    }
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
