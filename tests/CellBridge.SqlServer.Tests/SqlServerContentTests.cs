using System.Data;
using System.Security.Cryptography;
using System.Data.Common;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.Shared;
using CellBridge.Storage.SqlServer;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;

namespace CellBridge.SqlServer.Tests;

[Collection("SQL Server")]
public sealed class SqlServerContentTests(SqlServerFixture fixture)
{
    private const string ContentInventorySql = """
        SELECT COALESCE(SUM(Length),0) FROM cellbridge_documents.objects
        """;
    private string database = null!;

    private DbContextOptions<SqlServerDocumentDbContext> Options(string? connection = null) =>
        new DbContextOptionsBuilder<SqlServerDocumentDbContext>().UseSqlServer(connection ?? database,
            sql => sql.MigrationsHistoryTable(SqlServerDocumentDbContext.MigrationsHistoryTable, SqlServerDocumentDbContext.Schema)).Options;

    [Fact]
    public async Task RuntimeContextsResetBetweenLeasesAndLeaveSuppliedConnectionsOpen()
    {
        var runtime = await CreateRuntimeAsync();
        var database = new SqlServerDocumentDatabase(Options(runtime));
        var repository = new SqlServerRepositoryDatabase(Options(runtime));
        foreach (var create in new Func<SqlServerDocumentDbContext>[] { database.CreateContext, repository.CreateContext })
        {
            var first = create();
            var id = first.ContextId;
            first.ChangeTracker.AutoDetectChangesEnabled = false;
            await first.DisposeAsync();
            await using var second = create();
            Assert.Equal(id.InstanceId, second.ContextId.InstanceId);
            Assert.True(second.ChangeTracker.AutoDetectChangesEnabled);
        }

        await using var connection = new SqlConnection(runtime);
        await connection.OpenAsync();
        var options = new DbContextOptionsBuilder<SqlServerDocumentDbContext>().UseSqlServer(connection).Options;
        var store = new SqlServerContentStore(options);
        var handle = await store.WriteAsync(new MemoryStream([1, 2, 3]));
        Assert.Equal(new byte[] { 1, 2, 3 }, await store.ReadVerifiedAsync(handle));
        Assert.Equal(System.Data.ConnectionState.Open, connection.State);
    }

    [Fact]
    public async Task SaveChangesHooksCanRejectTrackedChunksAndRollBackTheBatch()
    {
        var options = new DbContextOptionsBuilder<SqlServerDocumentDbContext>(Options(await CreateRuntimeAsync()))
            .AddInterceptors(new RejectChunks()).Options;
        var store = new SqlServerContentStore(options);
        await Assert.ThrowsAsync<InvalidOperationException>(() => store.WriteManyAsync([new byte[65537]]).AsTask());
        Assert.Equal(0, await ScalarAsync<int>(database, "SELECT COUNT(*) FROM cellbridge_documents.objects"));
    }

    private sealed class RejectChunks : SaveChangesInterceptor
    {
        public override ValueTask<InterceptionResult<int>> SavingChangesAsync(DbContextEventData eventData,
            InterceptionResult<int> result, CancellationToken cancellationToken = default)
        {
            if (eventData.Context!.ChangeTracker.Entries().Any(entry => entry.Metadata.GetTableName() == "chunks"))
                throw new InvalidOperationException("Rejected tracked chunks.");
            return ValueTask.FromResult(result);
        }
    }

    [Fact]
    public async Task ContentWritesRequireExplicitMigrationAndUnknownMigrationHistoryIsRejected()
    {
        database = await fixture.CreateDatabaseAsync();
        var options = Options();
        var store = new SqlServerContentStore(options);
        await using var db = new SqlServerDocumentDbContext(options);
        Assert.Empty(await db.Database.GetAppliedMigrationsAsync());
        Assert.Equal(0, await ScalarAsync<int>(database,
            "SELECT COUNT(*) FROM sys.schemas WHERE name='cellbridge_documents'"));
        await Assert.ThrowsAsync<StorageUnavailableException>(async () =>
            await store.WriteAsync(new MemoryStream([1, 2, 3])));
        Assert.Equal(0, await ScalarAsync<int>(database,
            "SELECT COUNT(*) FROM sys.schemas WHERE name='cellbridge_documents'"));

        var migrator = new SqlServerStorageMigrator(options);
        await Task.WhenAll(migrator.MigrateAsync(), new SqlServerStateStore(options).InitializeAsync());
        await migrator.MigrateAsync();
        await store.WriteAsync(new MemoryStream([1, 2, 3]));
        await db.Database.ExecuteSqlRawAsync("""
            INSERT INTO cellbridge_documents.__CellBridgeDocumentMigrationsHistory VALUES ('20990101000000_Unknown','10.0.13')
            """);
        await Assert.ThrowsAsync<StorageUnavailableException>(() => migrator.MigrateAsync());
    }

    [Fact]
    public async Task MissingNormalizedTableRejectsSetupAndHealthBeforeWrites()
    {
        var documents = await SqlServerDocuments.CreateAsync(fixture);
        var options = documents.Options(admin: true);
        await using var admin = new SqlServerDocumentDbContext(options);
        await admin.Database.ExecuteSqlRawAsync("""
            EXEC sp_rename N'cellbridge_documents.repository_package_indexes', N'unavailable_indexes';
            """);
        await Assert.ThrowsAsync<StorageUnavailableException>(() => new SqlServerStorageMigrator(options).MigrateAsync());
        var provider = documents.Provider();
        await Assert.ThrowsAsync<StorageUnavailableException>(() => provider.CheckHealthAsync().AsTask());
        Assert.Equal(admin.Database.GetMigrations(), await admin.Database.GetAppliedMigrationsAsync());
        Assert.Equal(0, await ScalarAsync<int>(documents.Admin, "SELECT COUNT(*) FROM cellbridge_documents.objects"));
    }

    [Theory]
    [InlineData("UPDATE cellbridge_documents.schema_version SET Version = 3")]
    [InlineData("DELETE FROM cellbridge_documents.schema_version")]
    [InlineData("DROP INDEX IX_repository_references_pending ON cellbridge_documents.repository_references")]
    [InlineData("ALTER TABLE cellbridge_documents.objects DROP CONSTRAINT objects_length")]
    [InlineData("ALTER TABLE cellbridge_documents.chunks DROP CONSTRAINT chunks_ordinal")]
    [InlineData("ALTER TABLE cellbridge_documents.chunks DROP CONSTRAINT chunks_length")]
    [InlineData("ALTER TABLE cellbridge_documents.chunks NOCHECK CONSTRAINT chunks_ordinal")]
    [InlineData("""
        ALTER TABLE cellbridge_documents.chunks NOCHECK CONSTRAINT chunks_length;
        ALTER TABLE cellbridge_documents.chunks CHECK CONSTRAINT chunks_length;
        """)]
    [InlineData("""
        CREATE INDEX IX_repository_references_pending ON cellbridge_documents.repository_references (IsPending)
        WHERE IsPending = 0 WITH (DROP_EXISTING = ON);
        """)]
    [InlineData("""
        CREATE INDEX IX_repository_references_pending ON cellbridge_documents.repository_references (IsPending, ResourceId)
        WHERE IsPending = 1 WITH (DROP_EXISTING = ON);
        """)]
    [InlineData("ALTER INDEX IX_repository_references_pending ON cellbridge_documents.repository_references DISABLE")]
    public async Task InvalidBaselineRejectsHealthAndSetupWithoutEnablingSnapshotIsolation(string change)
    {
        var documents = await SqlServerDocuments.CreateAsync(fixture);
        var options = documents.Options(admin: true);
        var provider = documents.Provider();
        await provider.Documents.CheckHealthAsync();
        await using var admin = new SqlServerDocumentDbContext(options);
        await admin.Database.ExecuteSqlRawAsync(change);
        await Assert.ThrowsAsync<StorageUnavailableException>(() => provider.CheckHealthAsync().AsTask());

        await admin.Database.ExecuteSqlRawAsync("ALTER DATABASE CURRENT SET ALLOW_SNAPSHOT_ISOLATION OFF");
        await Assert.ThrowsAsync<StorageUnavailableException>(() => new SqlServerStorageMigrator(options).MigrateAsync());
        Assert.Equal(0, await ScalarAsync<int>(documents.Admin,
            "SELECT CAST(snapshot_isolation_state AS int) FROM sys.databases WHERE database_id = DB_ID()"));
        Assert.Equal(admin.Database.GetMigrations(), await admin.Database.GetAppliedMigrationsAsync());
        Assert.Equal(0, await ScalarAsync<int>(documents.Admin, "SELECT COUNT(*) FROM cellbridge_documents.objects"));
    }

    [Fact]
    public async Task ConcurrentIdenticalWritesDeduplicateAcrossRestrictedHostsAndReadersReleaseConnections()
    {
        var runtime = await CreateRuntimeAsync();
        var first = new SqlServerContentStore(Options(runtime));
        var second = new SqlServerContentStore(Options(runtime));
        var bytes = RandomNumberGenerator.GetBytes(3 * 65536 + 19);
        var writes = await Task.WhenAll(Enumerable.Range(0, 8).Select(async index =>
            await (index % 2 == 0 ? first : second).WriteAsync(new MemoryStream(bytes))));
        Assert.All(writes, handle => Assert.Equal(writes[0], handle));
        Assert.Equal(1, await ScalarAsync<int>(database, "SELECT COUNT(*) FROM cellbridge_documents.objects"));
        Assert.Equal(bytes.LongLength, await ScalarAsync<long>(database, ContentInventorySql));
        Assert.Equal(bytes, await second.ReadVerifiedAsync(writes[0]));
        var singleConnection = new SqlServerContentStore(Options(new SqlConnectionStringBuilder(runtime) { MaxPoolSize = 1 }.ConnectionString));
        await using (var stream = await singleConnection.OpenReadAsync(writes[0]))
        {
            Assert.False(stream.CanSeek);
            Assert.Equal(1, await stream.ReadAsync(new byte[1]));
        }
        Assert.Equal(bytes, await singleConnection.ReadVerifiedAsync(writes[0]));
        var empty = await first.WriteAsync(new MemoryStream());
        Assert.Empty(await second.ReadVerifiedAsync(empty));
    }

    [Fact]
    public async Task MismatchedObjectKeyAndLengthAreRejected()
    {
        var store = new SqlServerContentStore(Options(await CreateRuntimeAsync()));
        var handle = await store.WriteAsync(new MemoryStream([1, 2, 3]));
        await Assert.ThrowsAsync<StorageCorruptionException>(async () =>
            await store.OpenReadAsync(handle with { Key = handle.Key + " " }));
        await Assert.ThrowsAsync<StorageCorruptionException>(async () =>
            await store.OpenReadAsync(handle with { Length = handle.Length + 1 }));
    }

    [Fact]
    public async Task PrecancelledAndOversizedWritesDoNotPublishObjects()
    {
        var options = Options(await CreateRuntimeAsync());
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
            await new SqlServerContentStore(options).WriteAsync(new MemoryStream([9]), cancelled.Token));
        await Assert.ThrowsAsync<StorageQuotaExceededException>(async () =>
            await new SqlServerContentStore(options, 3).WriteAsync(new MemoryStream([1, 2, 3, 4])));
        Assert.Equal(0, await ScalarAsync<int>(database, "SELECT COUNT(*) FROM cellbridge_documents.objects"));
        Assert.Equal(0, await ScalarAsync<long>(database, ContentInventorySql));
    }

    [Fact]
    public async Task CancellationDuringChunkInsertionRollsBackObjectAndChunks()
    {
        var runtime = await CreateRuntimeAsync();
        using var cancellation = new CancellationTokenSource();
        var interceptor = new CancelChunkInsert(cancellation);
        var interrupted = new SqlServerContentStore(new DbContextOptionsBuilder<SqlServerDocumentDbContext>(Options(runtime))
            .AddInterceptors(interceptor).Options);
        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () => await interrupted.WriteAsync(
            new MemoryStream(RandomNumberGenerator.GetBytes(17 * 65536)), cancellation.Token));
        Assert.True(interceptor.Triggered);
        Assert.Equal(0, await ScalarAsync<int>(database, "SELECT COUNT(*) FROM cellbridge_documents.objects"));
        Assert.Equal(0, await ScalarAsync<int>(database, "SELECT COUNT(*) FROM cellbridge_documents.chunks"));
        Assert.Equal(0, await ScalarAsync<long>(database, ContentInventorySql));
    }

    [Fact]
    public async Task RestrictedRuntimeCanReadContentButCannotChangeSchemaOrMigrate()
    {
        var options = Options(await CreateRuntimeAsync());
        var store = new SqlServerContentStore(options);
        byte[] bytes = [1, 2, 3];
        var handle = await store.WriteAsync(new MemoryStream(bytes));
        await using var db = new SqlServerDocumentDbContext(options);
        await Assert.ThrowsAsync<SqlException>(() => db.Database.ExecuteSqlRawAsync(
            "CREATE TABLE cellbridge_documents.forbidden(id int)"));
        await Assert.ThrowsAsync<StorageUnavailableException>(() => new SqlServerStorageMigrator(options).MigrateAsync());
        Assert.Equal(bytes, await store.ReadVerifiedAsync(handle));
    }

    [Fact]
    public async Task DeduplicationAndVerifiedReadsRejectCorruptStoredChunks()
    {
        var store = new SqlServerContentStore(Options(await CreateRuntimeAsync()));
        var bytes = RandomNumberGenerator.GetBytes(65536 + 19);
        var handle = await store.WriteAsync(new MemoryStream(bytes));
        await using var admin = new SqlServerDocumentDbContext(Options());
        await admin.Database.ExecuteSqlAsync($"""
            UPDATE cellbridge_documents.chunks SET Bytes=0x00 WHERE [Key]={handle.Key} AND Ordinal=0
            """);
        await Assert.ThrowsAsync<StorageCorruptionException>(async () => await store.WriteAsync(new MemoryStream(bytes)));
        await Assert.ThrowsAsync<StorageCorruptionException>(async () => await store.ReadVerifiedAsync(handle));
    }

    [Fact]
    public async Task BatchWritesReadMetadataOnceAndStillVerifyExistingChunksAndMetadata()
    {
        var metadata = new CountBatchMetadataReads();
        var options = new DbContextOptionsBuilder<SqlServerDocumentDbContext>(Options(await CreateRuntimeAsync()))
            .AddInterceptors(metadata).Options;
        var store = new SqlServerContentStore(options);
        ReadOnlyMemory<byte>[] inputs = [new byte[] { 1, 2, 3 }, new byte[] { 4, 5 }, new byte[] { 1, 2, 3 }, ReadOnlyMemory<byte>.Empty];
        var handles = await store.WriteManyAsync(inputs);
        Assert.Equal(1, metadata.Reads);
        Assert.Equal(handles[0], handles[2]);
        for (var index = 0; index < handles.Count; index++)
            Assert.Equal(inputs[index].ToArray(), await store.ReadVerifiedAsync(handles[index]));

        metadata.Reads = metadata.ChunkReads = 0;
        Assert.Equal(handles, await store.WriteManyAsync(inputs));
        Assert.Equal(1, metadata.Reads);
        Assert.Equal(1, metadata.ChunkReads);
        await using var admin = new SqlServerDocumentDbContext(Options());
        await admin.Database.ExecuteSqlAsync($"UPDATE cellbridge_documents.chunks SET Bytes=0x030201 WHERE [Key]={handles[0].Key}");
        await Assert.ThrowsAsync<StorageCorruptionException>(() => store.WriteManyAsync(inputs).AsTask());
        await admin.Database.ExecuteSqlAsync($"UPDATE cellbridge_documents.objects SET Length=1 WHERE [Key]={handles[3].Key}");
        await Assert.ThrowsAsync<StorageCorruptionException>(() => store.WriteManyAsync([ReadOnlyMemory<byte>.Empty]).AsTask());
    }

    [Fact]
    public async Task BatchChunkLookupUsesOneTypedKeySetAcrossBatchSizesAndRetainsLowCompatibilityFallback()
    {
        var runtime = await CreateRuntimeAsync();
        var handles = await new SqlServerContentStore(Options(runtime)).WriteManyAsync([new byte[65537], new byte[] { 1 }]);
        var capture = new CountBatchMetadataReads();
        var options = new DbContextOptionsBuilder<SqlServerDocumentDbContext>(Options(runtime)).AddInterceptors(capture).Options;
        var provider = new SqlServerDocumentDatabase(options);
        var upper = handles[0].Key.ToUpperInvariant();
        Assert.NotEqual(handles[0].Key, upper);
        await using (var context = provider.CreateContext())
        {
            var one = await provider.ChunksAtKeys(context, [handles[0].Key]).OrderBy(row => row.Ordinal).ToArrayAsync();
            Assert.Equal([0, 1], one.Select(row => row.Ordinal));
            var keys = Enumerable.Range(0, 60).Select(index => index.ToString("x64"))
                .Concat([upper, handles[0].Key, handles[0].Key, handles[1].Key]).ToArray();
            var many = await provider.ChunksAtKeys(context, keys).OrderBy(row => row.Ordinal).ToArrayAsync();
            Assert.Equal(3, many.Length);
            Assert.Equal([0, 1], many.Where(row => row.ObjectKey == handles[0].Key).Select(row => row.Ordinal));
            Assert.Single(many, row => row.ObjectKey == handles[1].Key && row.Ordinal == 0);
            var command = Assert.Single(capture.ChunkQueries.Distinct());
            Assert.Equal(2, capture.ChunkQueries.Count);
            Assert.Contains("FORCESEEK", command);
            Assert.Contains("OPENJSON(@keys)", command);
            Assert.All(capture.ChunkParameters, parameters =>
            {
                var parameter = Assert.Single(parameters);
                Assert.Equal(SqlDbType.NVarChar, parameter.SqlDbType);
                Assert.Equal(-1, parameter.Size);
            });
        }

        await using (var admin = new SqlServerDocumentDbContext(Options()))
            await admin.Database.ExecuteSqlRawAsync("ALTER DATABASE CURRENT SET COMPATIBILITY_LEVEL = 120");
        var legacyOptions = new DbContextOptionsBuilder<SqlServerDocumentDbContext>(options)
            .UseSqlServer(sql => sql.UseCompatibilityLevel(120)).Options;
        var legacy = new SqlServerDocumentDatabase(legacyOptions);
        await using var legacyContext = legacy.CreateContext();
        var fallback = await legacy.ChunksAtKeys(legacyContext, [upper, handles[0].Key, handles[0].Key])
            .OrderBy(row => row.Ordinal).ToArrayAsync();
        Assert.Equal([0, 1], fallback.Select(row => row.Ordinal));
        Assert.Contains("FORCESEEK", capture.ChunkQueries[^1]);
        Assert.DoesNotContain("OPENJSON", capture.ChunkQueries[^1]);

        var contents = await new SqlServerContentStore(legacyOptions).ReadManyAsync(handles);
        Assert.Equal(new byte[65537], contents[handles[0].Key]);
        Assert.Equal(new byte[] { 1 }, contents[handles[1].Key]);
        Assert.Contains("LEFT JOIN", capture.ChunkQueries[^1]);
        Assert.Contains("FORCESEEK", capture.ChunkQueries[^1]);
        Assert.DoesNotContain("OPENJSON", capture.ChunkQueries[^1]);
    }

    [Fact]
    public async Task PublicAndMigrationBatchReadsUseTheSameTypedChunkSeek()
    {
        var runtime = await CreateRuntimeAsync();
        var bytes = RandomNumberGenerator.GetBytes(65536 + 19);
        var handles = await new SqlServerContentStore(Options(runtime)).WriteManyAsync([bytes, ReadOnlyMemory<byte>.Empty]);
        var capture = new CountBatchMetadataReads();
        var options = new DbContextOptionsBuilder<SqlServerDocumentDbContext>(Options(runtime)).AddInterceptors(capture).Options;

        var content = new SqlServerContentStore(options);
        Assert.Equal(bytes, (await content.ReadManyAsync([handles[0]]))[handles[0].Key]);

        var repository = new SqlServerRepositoryDatabase(options);
        await using var db = repository.CreateContext();
        await using var transaction = await db.Database.BeginTransactionAsync();
        var migration = new RepositoryContentReader<SqlServerDocumentDbContext>(db, null, new StorageLimits().MaxObjectBytes, repository);
        var migrated = await migration.ReadManyAsync(handles);
        Assert.Equal(bytes, migrated[handles[0].Key]);
        Assert.Empty(migrated[handles[1].Key]);
        Assert.Same(transaction, db.Database.CurrentTransaction);
        Assert.Equal(ConnectionState.Open, db.Database.GetDbConnection().State);

        Assert.Equal(2, capture.Reads);
        Assert.Equal(2, capture.ChunkQueries.Count);
        var sql = Assert.Single(capture.ChunkQueries.Distinct());
        Assert.Contains("WITH (FORCESEEK)", sql);
        Assert.Contains("OPENJSON(@keys) WITH ([ObjectKey] char(64) '$')", sql);
        Assert.All(capture.ChunkParameters, parameters =>
        {
            var parameter = Assert.Single(parameters);
            Assert.Equal("@keys", parameter.ParameterName);
            Assert.Equal(SqlDbType.NVarChar, parameter.SqlDbType);
            Assert.Equal(-1, parameter.Size);
        });
    }

    private sealed class CountBatchMetadataReads : DbCommandInterceptor
    {
        public int Reads, ChunkReads;
        public List<string> ChunkQueries { get; } = [];
        public List<SqlParameter[]> ChunkParameters { get; } = [];
        public override ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command,
            CommandEventData eventData, InterceptionResult<DbDataReader> result, CancellationToken cancellationToken = default)
        {
            if (command.CommandText.TrimStart().StartsWith("SELECT", StringComparison.Ordinal) &&
                command.CommandText.Contains("[cellbridge_documents].[objects]", StringComparison.Ordinal) &&
                command.CommandText.Contains("[Length]", StringComparison.Ordinal) &&
                command.CommandText.Contains("[Sha256]", StringComparison.Ordinal)) Reads++;
            if (command.CommandText.Contains("[cellbridge_documents].[chunks]", StringComparison.Ordinal))
            {
                ChunkReads++;
                ChunkQueries.Add(command.CommandText);
                ChunkParameters.Add(command.Parameters.Cast<SqlParameter>().ToArray());
            }
            return ValueTask.FromResult(result);
        }
    }

    [Fact]
    public async Task ReversedOverlappingBatchesDeduplicateWithoutDeadlocksOrExtraQuotaCharges()
    {
        var runtime = await CreateRuntimeAsync();
        var first = new SqlServerContentStore(Options(runtime));
        var second = new SqlServerContentStore(Options(runtime));
        var a = RandomNumberGenerator.GetBytes(65537);
        var b = RandomNumberGenerator.GetBytes(65538);
        var outcomes = await Task.WhenAll(
            first.WriteManyAsync(new ReadOnlyMemory<byte>[] { a, b, ReadOnlyMemory<byte>.Empty }).AsTask(),
            second.WriteManyAsync(new ReadOnlyMemory<byte>[] { b, ReadOnlyMemory<byte>.Empty, a }).AsTask())
            .WaitAsync(TimeSpan.FromSeconds(15));
        Assert.Equal(outcomes[0][0], outcomes[1][2]);
        Assert.Equal(outcomes[0][1], outcomes[1][0]);
        Assert.Equal(outcomes[0][2], outcomes[1][1]);
        Assert.Equal(a, await first.ReadVerifiedAsync(outcomes[0][0]));
        Assert.Equal(b, await second.ReadVerifiedAsync(outcomes[0][1]));
        Assert.Empty(await second.ReadVerifiedAsync(outcomes[0][2]));
        Assert.Equal(3, await ScalarAsync<int>(database, "SELECT COUNT(*) FROM cellbridge_documents.objects"));
        Assert.Equal(4, await ScalarAsync<int>(database, "SELECT COUNT(*) FROM cellbridge_documents.chunks"));
        Assert.Equal(a.LongLength + b.LongLength, await ScalarAsync<long>(database, ContentInventorySql));
    }

    [Fact]
    public void RetryingExecutionStrategiesAreRejectedWithoutConnecting()
    {
        var options = new DbContextOptionsBuilder<SqlServerDocumentDbContext>()
            .UseSqlServer("Server=unreachable;Database=test;Integrated Security=true", sql => sql.EnableRetryOnFailure()).Options;
        Assert.Throws<ArgumentException>(() => new SqlServerContentStore(options));
        Assert.Throws<ArgumentException>(() => new SqlServerStorageMigrator(options));
        Assert.Throws<ArgumentException>(() => new SqlServerStateStore(options));
        Assert.Throws<ArgumentException>(() => new StorageMaintenance(options));
    }

    private async Task<string> CreateRuntimeAsync()
    {
        database = await fixture.CreateDatabaseAsync();
        await new SqlServerStorageMigrator(Options()).MigrateAsync();
        var name = "cb_content_" + Guid.NewGuid().ToString("N");
        var password = "Cb!" + Convert.ToHexString(RandomNumberGenerator.GetBytes(24));
        await using var connection = new SqlConnection(database);
        await connection.OpenAsync();
        // The generated identifiers and password contain no user input.
        await using var command = new SqlCommand($"""
            CREATE LOGIN [{name}] WITH PASSWORD='{password}';
            CREATE USER [{name}] FOR LOGIN [{name}];
            GRANT SELECT,INSERT ON cellbridge_documents.objects TO [{name}];
            GRANT SELECT,INSERT ON cellbridge_documents.chunks TO [{name}];
            GRANT SELECT ON cellbridge_documents.schema_version TO [{name}];
            """, connection);
        await command.ExecuteNonQueryAsync();
        var result = new SqlConnectionStringBuilder(database)
        { UserID = name, Password = password, Pooling = true };
        Assert.Equal(0, await ScalarAsync<int>(result.ConnectionString, "SELECT HAS_PERMS_BY_NAME(DB_NAME(),'DATABASE','CONTROL')"));
        Assert.Equal(0, await ScalarAsync<int>(result.ConnectionString, "SELECT IS_SRVROLEMEMBER('sysadmin')"));
        return result.ConnectionString;
    }

    internal static async Task<T> ScalarAsync<T>(string connectionString, string sql)
    {
        await using var connection = new SqlConnection(connectionString);
        await connection.OpenAsync();
        await using var command = new SqlCommand(sql, connection);
        return (T)(await command.ExecuteScalarAsync())!;
    }

    private sealed class CancelChunkInsert(CancellationTokenSource cancellation) : DbCommandInterceptor
    {
        public bool Triggered { get; private set; }
        public override ValueTask<int> NonQueryExecutedAsync(DbCommand command, CommandExecutedEventData eventData,
            int result, CancellationToken cancellationToken = default)
        {
            if (command.CommandText.StartsWith("INSERT INTO [cellbridge_documents].[chunks]", StringComparison.Ordinal))
            {
                Assert.NotNull(command.Transaction);
                Assert.Equal(16, result);
                Assert.Equal(48, command.Parameters.Count);
                Triggered = true;
                cancellation.Cancel();
            }
            return ValueTask.FromResult(result);
        }
    }
}
