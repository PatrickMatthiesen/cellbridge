using CellBridge.Storage.Abstractions;
using System.Data;
using System.Runtime.CompilerServices;
using System.Xml.Linq;
using Microsoft.EntityFrameworkCore;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Storage;

namespace CellBridge.Storage.SqlServer;

internal sealed class SqlServerRepositoryDatabase(DbContextOptions<SqlServerDocumentDbContext> options) :
    IRepositoryDatabase<SqlServerDocumentDbContext>, IRepositoryControlSnapshotDatabase<SqlServerDocumentDbContext>
{
    private readonly PooledDbContextFactory<SqlServerDocumentDbContext>? factory = SqlServerDocumentDatabase.CreateRuntimeFactory(options);
    public SqlServerDocumentDbContext CreateContext() => factory?.CreateDbContext() ?? new(options);
    public IsolationLevel ReadIsolation => IsolationLevel.Snapshot;
    public IQueryable<ObjectRow> ObjectsAtKeys(SqlServerDocumentDbContext db, IReadOnlyList<string> keys) =>
        SqlServerDocumentDatabase.QueryObjectsAtKeys(db, keys);
    public ContentBatchQuery ContentAtKeys(SqlServerDocumentDbContext db, string[] keys) =>
        SqlServerDocumentDatabase.QueryContentAtKeys(db, keys);
    public IAsyncEnumerable<string> ReadSelectedPartitionElementsAsync(SqlServerDocumentDbContext db, IndexedGraphScope scope,
        long sequence, RepositoryPartitionElementSelector[] selectors) => ReadSelectedPartitionElementsCoreAsync(db, scope, sequence, selectors);

    private static async IAsyncEnumerable<string> ReadSelectedPartitionElementsCoreAsync(SqlServerDocumentDbContext db,
        IndexedGraphScope scope, long sequence, RepositoryPartitionElementSelector[] selectors, [EnumeratorCancellation] CancellationToken ct = default)
    {
        // Shred the XML once in the same command. XML supports compatibility
        // level 120, and materializing selectors keeps the joins from re-parsing it.
        var elementTable = TableName(typeof(RepositoryElementRow));
        var visibilityTable = TableName(typeof(RepositoryVisibilityRow));
        var sql = $$"""
            DECLARE @requested TABLE ([Ordinal] int PRIMARY KEY, [ElementKey] varchar(64) COLLATE {{RepositoryModel.BinaryKeyCollation}} NULL,
                [Namespace] uniqueidentifier NULL, [First] decimal(20,0) NULL, [Last] decimal(20,0) NULL);
            DECLARE @selectors xml = CAST({0} AS xml);
            INSERT INTO @requested ([Ordinal], [ElementKey], [Namespace], [First], [Last])
            SELECT s.[Node].value('(@Ordinal)[1]', 'int'), s.[Node].value('(@Key)[1]', 'varchar(64)'),
                   s.[Node].value('(@Namespace)[1]', 'uniqueidentifier'),
                   s.[Node].value('(@First)[1]', 'decimal(20,0)'), s.[Node].value('(@Last)[1]', 'decimal(20,0)')
            FROM @selectors.nodes('/Selectors/Selector') AS s([Node]);

            WITH matches AS (
                SELECT [ElementKey], [Ordinal] FROM @requested WHERE [ElementKey] IS NOT NULL
                UNION ALL
                SELECT e.[ElementKey], r.[Ordinal]
                FROM @requested AS r
                JOIN {{elementTable}} AS e
                    ON e.[SerialGuid] = r.[Namespace] AND e.[SerialValue] BETWEEN r.[First] AND r.[Last]
                WHERE e.[ResourceId] = {1} AND e.[Lifecycle] = {2} AND e.[Partition] = {3}
            ), first_matches AS (
                SELECT [ElementKey], MIN([Ordinal]) AS [Ordinal] FROM matches GROUP BY [ElementKey]
            )
            SELECT e.[Json]
            FROM first_matches AS m
            JOIN {{elementTable}} AS e ON e.[ElementKey] = m.[ElementKey]
            JOIN {{visibilityTable}} AS v ON v.[ResourceId] = e.[ResourceId] AND v.[Lifecycle] = e.[Lifecycle]
                AND v.[Partition] = e.[Partition] AND v.[ElementKey] = e.[ElementKey]
            WHERE e.[ResourceId] = {1} AND e.[Lifecycle] = {2} AND e.[Partition] = {3}
                AND v.[StartSequence] <= {4} AND (v.[EndSequence] IS NULL OR v.[EndSequence] > {4})
            ORDER BY m.[Ordinal], e.[SerialValue], e.[ElementKey]
            """;
        var rows = db.Database.SqlQueryRaw<EncodedPartitionElement>(sql, EncodeSelectorsXml(selectors),
            scope.ResourceId, scope.LifecycleGeneration, scope.TargetPartition, sequence);
        await foreach (var row in rows.AsAsyncEnumerable().WithCancellation(ct))
            yield return DocumentEncoding.Decode(row.Json);

        string TableName(Type rowType)
        {
            var entity = db.Model.FindEntityType(rowType)!;
            return db.GetService<ISqlGenerationHelper>().DelimitIdentifier(entity.GetTableName()!, entity.GetSchema())
                .Replace("{", "{{", StringComparison.Ordinal).Replace("}", "}}", StringComparison.Ordinal);
        }
    }

    private static string EncodeSelectorsXml(IEnumerable<RepositoryPartitionElementSelector> selectors) =>
        new XElement("Selectors", selectors.Select(selector => new XElement("Selector",
            new XAttribute("Ordinal", selector.Ordinal),
            selector.ElementKey is { } key ? [new XAttribute("Key", key)] : new[]
            {
                new XAttribute("Namespace", selector.Namespace!.Value),
                new XAttribute("First", selector.First!.Value),
                new XAttribute("Last", selector.Last!.Value),
            }))).ToString(SaveOptions.DisableFormatting);

    private sealed class EncodedPartitionElement
    {
        public required byte[] Json { get; set; }
    }

    public Task ConfigureAsync(SqlServerDocumentDbContext db, CancellationToken ct) => SqlServerDocumentDatabase.ConfigureTransactionAsync(db, ct);
    public async Task CheckHealthAsync(SqlServerDocumentDbContext db, CancellationToken ct)
    {
        await SqlServerDocumentDatabase.CheckSchemaLayoutAsync(db, ct);
        await SqlServerDocumentDatabase.CheckConfigurationAsync(db, ct);
        if (await db.Database.SqlQueryRaw<int>("SELECT CAST(snapshot_isolation_state AS int) AS Value FROM sys.databases WHERE database_id=DB_ID()").SingleAsync(ct) != 1)
            throw new CellBridge.Storage.Abstractions.StorageUnavailableException("CellBridge document reads require ALLOW_SNAPSHOT_ISOLATION ON. Run explicit initialization with hosts stopped.");
    }
    public Task<RepositoryHeadRow[]> ReadCatalogAsync(SqlServerDocumentDbContext db, DocumentCatalogKey? after, int offset, int limit, CancellationToken ct)
    {
        // Truncate under the column collation, even when the database default
        // handles surrogate pairs differently. WITH TIES retains the entire last
        // prefix for the full BIN2 and uniqueidentifier comparison.
        const string seek = """
            AND PathPrefix >= CONVERT(nvarchar(384), @path COLLATE Latin1_General_100_BIN2)
            AND (PathKey > @path OR (PathKey = @path AND ResourceId > @id))
            """;
        var sql = $"""
            SELECT * FROM (
                SELECT TOP (@count) WITH TIES * FROM cellbridge_documents.repository_heads
                WHERE IsDeleted = 0 {(after is null ? "" : seek)}
                ORDER BY PathPrefix
            ) candidates
            ORDER BY PathKey, ResourceId OFFSET @offset ROWS FETCH NEXT @limit ROWS ONLY
            """;
        List<object> parameters = [new SqlParameter("count", (long)offset + limit),
            new SqlParameter("limit", limit), new SqlParameter("offset", offset)];
        if (after is not null)
        {
            parameters.Add(new SqlParameter("path", SqlDbType.NVarChar, -1) { Value = after.PathKey });
            parameters.Add(new SqlParameter("id", after.ResourceId));
        }
        return db.Set<RepositoryHeadRow>().FromSqlRaw(sql, parameters.ToArray()).AsNoTracking().ToArrayAsync(ct);
    }

    public Task<RepositoryControlRow[]> ReadControlRowsAsync(SqlServerDocumentDbContext db, Guid id, long lifecycle,
        bool includePartitions, bool includeClock, CancellationToken ct)
    {
        var sql = """
            SELECT 1 AS Kind, CAST(NULL AS nvarchar(max)) AS Json, [Json] AS EncodedJson, CAST(NULL AS uniqueidentifier) AS ClientId, CAST(NULL AS int) AS [Partition], CAST(NULL AS bigint) AS Sequence, CAST(NULL AS datetime2) AS UtcNow
            FROM cellbridge_documents.repository_coordination WHERE ResourceId=@id
            UNION ALL
            SELECT 2, NULL, [Json], ClientId, NULL, NULL, NULL
            FROM cellbridge_documents.repository_editors WHERE ResourceId=@id
            """;
        if (includePartitions) sql += """

            UNION ALL
            SELECT 3, NULL, [Json], NULL, [Partition], Sequence, NULL
            FROM cellbridge_documents.repository_partitions WHERE ResourceId=@id AND Lifecycle=@lifecycle
            """;
        if (includeClock) sql += """

            UNION ALL
            SELECT 0, NULL, NULL, NULL, NULL, NULL, SYSUTCDATETIME()
            """;
        return db.Database.SqlQueryRaw<RepositoryControlRow>(sql, new SqlParameter("id", id),
            new SqlParameter("lifecycle", lifecycle)).TagWith("CellBridge coherent control batch")
            .OrderBy(row => row.Kind).ThenBy(row => row.ClientId).ThenBy(row => row.Partition).ToArrayAsync(ct);
    }
    public async Task<RepositoryControlSnapshot?> ReadControlSnapshotAsync(SqlServerDocumentDbContext db, Guid id, CancellationToken ct)
    {
        // The clock row also carries the head. Keep binary JSON intact and avoid
        // repeating the head payload for every partition and editor.
        const string sql = """
            SELECT c.Kind, c.EncodedJson, c.ClientId, c.[Partition], c.Sequence, c.UtcNow,
                   CASE WHEN c.Kind=0 THEN h.PathKey END AS PathKey,
                   CASE WHEN c.Kind=0 THEN h.PathHash END AS PathHash,
                   h.ResourceId, h.Lifecycle, h.StateVersion, h.IsDeleted, h.PendingDeliveries, h.DeliveryBlocked
            FROM cellbridge_documents.repository_heads h
            CROSS APPLY (
                SELECT 0 AS Kind, h.[Json] AS EncodedJson, CAST(NULL AS uniqueidentifier) AS ClientId,
                       CAST(NULL AS int) AS [Partition], CAST(NULL AS bigint) AS Sequence, SYSUTCDATETIME() AS UtcNow
                UNION ALL
                SELECT 1, [Json], NULL, NULL, NULL, NULL
                FROM cellbridge_documents.repository_coordination WHERE ResourceId=h.ResourceId
                UNION ALL
                SELECT 2, [Json], ClientId, NULL, NULL, NULL
                FROM cellbridge_documents.repository_editors WHERE ResourceId=h.ResourceId
                UNION ALL
                SELECT 3, [Json], NULL, [Partition], Sequence, NULL
                FROM cellbridge_documents.repository_partitions WHERE ResourceId=h.ResourceId AND Lifecycle=h.Lifecycle
            ) c
            WHERE h.ResourceId=@id
            """;
        var records = await db.Database.SqlQueryRaw<ControlRecord>(sql, new SqlParameter("id", id))
            .TagWith("CellBridge coherent control snapshot")
            .OrderBy(row => row.Kind).ThenBy(row => row.ClientId).ThenBy(row => row.Partition).ToArrayAsync(ct);
        if (records.Length == 0) return null;
        return new(records[0].Head(), records.Select(row => new RepositoryControlRow
        {
            Kind = row.Kind, EncodedJson = row.Kind == 0 ? null : row.EncodedJson,
            ClientId = row.ClientId, Partition = row.Partition, Sequence = row.Sequence, UtcNow = row.UtcNow,
        }).ToArray());
    }

    // ALLOW_SNAPSHOT_ISOLATION does not turn on READ_COMMITTED_SNAPSHOT.
    // Scope the isolation level to this statement so a concurrent checkpoint
    // cannot split the grant, file and cursor or block an idle reader.
    public async Task<RepositoryPollRow?> ReadIdlePollAsync(SqlServerDocumentDbContext db, Guid id, CancellationToken ct)
    {
        var records = await db.Database.SqlQuery<PollRecord>($"""
            EXEC sys.sp_executesql N'
                SET TRANSACTION ISOLATION LEVEL SNAPSHOT;
                SELECT h.ResourceId, h.Lifecycle, h.StateVersion, h.IsDeleted, h.PendingDeliveries, h.DeliveryBlocked,
                       h.PathKey, h.PathHash, h.[Json] AS EncodedJson, p.[Json] AS FileJson, p.Sequence,
                       r.Epoch, r.Version, r.Lifecycle AS RoomLifecycle, r.ContentVersion, r.ExpiresUtc
                FROM cellbridge_documents.repository_heads h
                LEFT JOIN cellbridge_documents.repository_collaboration r ON r.ResourceId=h.ResourceId
                LEFT JOIN cellbridge_documents.repository_partitions p ON p.ResourceId=h.ResourceId
                     AND p.Lifecycle=h.Lifecycle AND p.[Partition]=0
                WHERE h.ResourceId=@id', N'@id uniqueidentifier', @id={id}
            """).ToArrayAsync(ct);
        if (records.SingleOrDefault() is not { } row) return null;
        return new()
        {
            Head = row.Head(),
            Room = row.Epoch is { } epoch ? new()
            {
                ResourceId = id, Epoch = epoch, Version = row.Version!.Value, Lifecycle = row.RoomLifecycle!.Value,
                ContentVersion = row.ContentVersion!.Value, ExpiresUtc = row.ExpiresUtc,
            } : null,
            File = row.FileJson is { } file ? new()
            {
                ResourceId = id, Lifecycle = row.Lifecycle, Partition = 0, Sequence = row.Sequence!.Value,
                Json = DocumentEncoding.Decode(file),
            } : null,
        };
    }

    // Ordering by key and page can otherwise make SQL Server read every
    // retained receipt in the room to find even a single new version.
    public IQueryable<RepositoryCollaborationPageRow> CollaborationPagesAfter(SqlServerDocumentDbContext db,
        Guid id, long version) => db.Set<RepositoryCollaborationPageRow>().FromSql($"""
            SELECT * FROM cellbridge_documents.repository_collaboration_pages
            WITH (FORCESEEK(IX_repository_collaboration_pages_version (ResourceId, Version)))
            WHERE ResourceId={id} AND Version>{version}
            """);

    private sealed class PollRecord : HeadRecord
    {
        public byte[]? FileJson { get; set; }
        public long? Sequence { get; set; }
        public Guid? Epoch { get; set; }
        public long? Version { get; set; }
        public long? RoomLifecycle { get; set; }
        public long? ContentVersion { get; set; }
        public DateTime? ExpiresUtc { get; set; }
    }

    private sealed class ControlRecord : HeadRecord
    {
        public int Kind { get; set; }
        public Guid? ClientId { get; set; }
        public int? Partition { get; set; }
        public long? Sequence { get; set; }
        public DateTime? UtcNow { get; set; }
    }

    private class HeadRecord
    {
        public required byte[] EncodedJson { get; set; }
        public string? PathKey { get; set; }
        public string? PathHash { get; set; }
        public Guid ResourceId { get; set; }
        public long Lifecycle { get; set; }
        public long StateVersion { get; set; }
        public bool IsDeleted { get; set; }
        public int PendingDeliveries { get; set; }
        public bool DeliveryBlocked { get; set; }

        internal RepositoryHeadRow Head() => new()
        {
            ResourceId = ResourceId, PathKey = PathKey!, PathHash = PathHash!,
            Lifecycle = Lifecycle, StateVersion = StateVersion, IsDeleted = IsDeleted,
            PendingDeliveries = PendingDeliveries, DeliveryBlocked = DeliveryBlocked,
            Json = DocumentEncoding.Decode(EncodedJson),
        };
    }

    public IQueryable<DateTime> Clock(SqlServerDocumentDbContext db) =>
        db.Database.SqlQueryRaw<DateTime>("SELECT SYSUTCDATETIME() AS Value");
    public IQueryable<RepositoryHeadRow> GuardedHead(SqlServerDocumentDbContext db, Guid id) =>
        db.Set<RepositoryHeadRow>().FromSql($"""
            SELECT * FROM cellbridge_documents.repository_heads WITH (UPDLOCK,ROWLOCK) WHERE ResourceId={id}
            """);
    public Task GuardAsync(SqlServerDocumentDbContext db, Guid id, CancellationToken ct) => db.Database.ExecuteSqlAsync($"""
        SELECT ResourceId FROM cellbridge_documents.repository_heads WITH (UPDLOCK,ROWLOCK) WHERE ResourceId={id}
        """, ct);
    public Task RecoveryGuardAsync(SqlServerDocumentDbContext db, CancellationToken ct) =>
        SqlServerDocumentDatabase.LockAsync(db, "CellBridge.Documents.NormalizedRecovery", ct);
    public bool IsDatabaseException(Exception error) => SqlServerDocumentDatabase.IsDatabaseException(error);
    public bool IsUniqueViolation(Exception error) => error is SqlException { Number: 2601 or 2627 } ||
        error.InnerException is { } inner && IsUniqueViolation(inner);
}
