using System.Data;
using System.Data.Common;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.Storage.PostgreSql;
using CellBridge.TestFixtures;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;
using Npgsql;

namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
public sealed class EfPostgreSqlMigrationTests
{
    [Fact]
    public void EfModelMatchesItsVersionedSnapshot()
    {
        using var context = new CellBridgeDbContext(new DbContextOptionsBuilder<CellBridgeDbContext>()
            .UseNpgsql("Host=localhost;Database=model_inspection;Username=model_inspection",
                postgres => postgres.MigrationsHistoryTable("__CellBridgeDocumentMigrationsHistory"))
            .Options);
        Assert.False(context.Database.HasPendingModelChanges());
        Assert.Equal(["20261227120000_InitialNormalizedDocumentStorage", "20261229064851_AddRepositoryCollaboration"],
            context.Database.GetMigrations());
    }

    [Fact]
    public void RetryingEfStrategiesAreRejectedBeforeDatabaseAccess()
    {
        var options = new DbContextOptionsBuilder<CellBridgeDbContext>()
            .UseNpgsql("Host=localhost;Database=unused;Username=unused", postgres => postgres.EnableRetryOnFailure()).Options;
        Assert.Throws<ArgumentException>(() => new PostgreSqlStorageMigrator(options));
        Assert.Throws<ArgumentException>(() => new PostgreSqlStateStore(options));
        Assert.Throws<ArgumentException>(() => new PostgreSqlContentStore(options));
        Assert.Throws<ArgumentException>(() => new StorageMaintenance(options));
        Assert.Throws<ArgumentException>(() => new PostgreSqlFileSystemContentStore(options, Path.GetTempPath()));
    }

    [PostgreSqlFact]
    public Task FutureMigrationHistoryIsPreservedAndRejected() => WithEmptyDatabase(async source =>
    {
        var migrator = new PostgreSqlStorageMigrator(source);
        await migrator.MigrateAsync();
        await using (var future = source.CreateCommand("""
            INSERT INTO "__CellBridgeDocumentMigrationsHistory" VALUES ('20990101000000_Future','99.0.0')
            """))
            await future.ExecuteNonQueryAsync();
        await Assert.ThrowsAsync<StorageUnavailableException>(() => migrator.MigrateAsync());
        await using var count = source.CreateCommand("SELECT count(*) FROM \"__CellBridgeDocumentMigrationsHistory\"");
        Assert.Equal(3L, await count.ExecuteScalarAsync());
    });

    [PostgreSqlFact]
    public Task EmptyDatabaseRequiresExplicitInitialization() => WithEmptyDatabase(async source =>
    {
        var store = new PostgreSqlStateStore(source);
        _ = new StorageProvider(store, new PostgreSqlContentStore(source));
        await Assert.ThrowsAsync<StorageUnavailableException>(() => ((IDocumentRepository)store).CheckHealthAsync().AsTask());
        await using (var absent = source.CreateCommand("SELECT to_regclass('cellbridge_repository_heads') IS NULL"))
            Assert.Equal(true, await absent.ExecuteScalarAsync());

        await store.InitializeAsync();
        await ((IDocumentRepository)store).CheckHealthAsync();
        await using (var history = source.CreateCommand("SELECT count(*) FROM \"__CellBridgeDocumentMigrationsHistory\""))
            Assert.Equal(2L, await history.ExecuteScalarAsync());
        var service = new CellBridgeDocumentService(new(store, new PostgreSqlContentStore(source)));
        var created = (await service.CreateAsync("/empty-ef.docx", MinimalDocx.Create("EF"), TestActor.Value))!;
        await store.InitializeAsync();
        Assert.Equal(JsonSerializer.Serialize(created),
            JsonSerializer.Serialize(await ((IDocumentRepository)store).FindAsync(new DocumentIdentity.Resource(created.ResourceId))));
    });

    [PostgreSqlFact]
    public Task InitialNormalizedStorageUpgradesInPlace() => WithEmptyDatabase(async source =>
    {
        var options = new DbContextOptionsBuilder<CellBridgeDbContext>()
            .UseNpgsql(source, pg => pg.MigrationsHistoryTable("__CellBridgeDocumentMigrationsHistory")).Options;
        await using var context = new CellBridgeDbContext(options);
        await context.GetService<IMigrator>().MigrateAsync("20261227120000_InitialNormalizedDocumentStorage");
        await using (var seed = source.CreateCommand("""
            INSERT INTO cellbridge_objects VALUES (repeat('a',64), 2, repeat('a',64));
            INSERT INTO cellbridge_chunks VALUES (repeat('a',64), 0, decode('0102','hex'));
            """))
            await seed.ExecuteNonQueryAsync();

        var migrator = new PostgreSqlStorageMigrator(options);
        await migrator.MigrateAsync();
        await migrator.MigrateAsync();
        Assert.Empty(await context.Database.GetPendingMigrationsAsync());
        await using var check = source.CreateCommand("""
            SELECT (SELECT version FROM cellbridge_schema) = 2 AND
                (SELECT length FROM cellbridge_objects WHERE object_key = repeat('a',64)) = 2 AND
                (SELECT bytes FROM cellbridge_chunks WHERE object_key = repeat('a',64)) = decode('0102','hex')
            """);
        Assert.Equal(true, await check.ExecuteScalarAsync());
    });

    [PostgreSqlFact]
    public Task ContentReadObservesCancellationSuppliedAfterOpeningTheStream() =>
        WithInitializedDatabaseAsync(new(), async source =>
        {
            var content = new PostgreSqlContentStore(source);
            using var input = new MemoryStream(new byte[2 * 65536]);
            var handle = await content.WriteAsync(input);
            await using var stream = await content.OpenReadAsync(handle, CancellationToken.None);
            using var cancellation = new CancellationTokenSource();
            cancellation.Cancel();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                stream.ReadAsync(new byte[65536].AsMemory(), cancellation.Token).AsTask());
        });

    [PostgreSqlFact]
    public Task ConsumerConfiguredOptionsSupportAtomicPublicationAndExplicitMigrations() => WithEmptyDatabase(async source =>
    {
        var interceptor = new LeaseTrackingInterceptor();
        var options = new DbContextOptionsBuilder<CellBridgeDbContext>()
            .UseNpgsql(source, postgres => postgres.CommandTimeout(45)).EnableDetailedErrors()
            .UseQueryTrackingBehavior(QueryTrackingBehavior.NoTracking)
            .AddInterceptors(interceptor).Options;
        Assert.Equal(QueryTrackingBehavior.NoTracking, options.FindExtension<CoreOptionsExtension>()!.QueryTrackingBehavior);
        var limits = new StorageLimits();
        await new PostgreSqlStorageMigrator(options, limits).MigrateAsync();
        var store = new PostgreSqlStateStore(options, limits);
        var content = new PostgreSqlContentStore(options, limits.MaxObjectBytes);
        var provider = new StorageProvider(store, content, limits);
        await provider.CheckHealthAsync();
        var service = new CellBridgeDocumentService(provider);
        var bytes = MinimalDocx.Create("configured");
        var state = (await service.CreateAsync(
            "/configured-ef.docx", bytes, TestActor.Value))!;
        Assert.Equal(bytes, await StorageTestDocuments.PackageAsync(provider, state.Package));
        Assert.Equal(JsonSerializer.Serialize(state),
            JsonSerializer.Serialize(await provider.Documents.FindAsync(new DocumentIdentity.Resource(state.ResourceId))));

        var savedBytes = MinimalDocx.Create("configured save");
        var result = await service.ExecuteAsync(state.ResourceId, DocumentPartitionKind.FileContents,
            await StorageTestDocuments.SaveRequestAsync(service, state, savedBytes), new Dictionary<string, string>(), TestActor.Value);
        Assert.False(Assert.Single(result.Response.SubResponses).Status);
        Assert.True(result.State.StateVersion > state.StateVersion);
        var persisted = (await provider.Documents.FindAsync(new DocumentIdentity.Resource(state.ResourceId)))!;
        Assert.Equal(JsonSerializer.Serialize(result.State), JsonSerializer.Serialize(persisted));
        var graph = await StorageTestDocuments.GraphAsync(service, persisted);
        Assert.Equal(savedBytes, graph.Materialize());

        Assert.NotEmpty(interceptor.CommandTimeouts);
        Assert.All(interceptor.CommandTimeouts, timeout => Assert.Equal(45, timeout));
        await using var context = new CellBridgeDbContext(options);
        Assert.Equal(45, context.Database.GetCommandTimeout());
        Assert.Equal(QueryTrackingBehavior.NoTracking, context.ChangeTracker.QueryTrackingBehavior);
        Assert.Equal(QueryTrackingBehavior.NoTracking, options.FindExtension<CoreOptionsExtension>()!.QueryTrackingBehavior);
    });

    [PostgreSqlFact]
    public Task RuntimePoolReusesContextsAfterCancellationAndFailure() => WithEmptyDatabase(async source =>
    {
        await new PostgreSqlStorageMigrator(source).MigrateAsync();
        var interceptor = new LeaseTrackingInterceptor();
        var options = new DbContextOptionsBuilder<CellBridgeDbContext>()
            .UseNpgsql(source).AddInterceptors(interceptor).Options;
        var store = new PostgreSqlStateStore(options);
        var missing = Guid.NewGuid();

        interceptor.FailNext(new OperationCanceledException("Injected cancellation."));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            ((IDocumentRepository)store).FindAsync(new DocumentIdentity.Resource(missing)).AsTask());
        var context = Assert.Single(interceptor.Contexts.Distinct());

        interceptor.Clear();
        Assert.Null(await ((IDocumentRepository)store).FindAsync(new DocumentIdentity.Resource(missing)));
        Assert.Same(context, Assert.Single(interceptor.Contexts.Distinct()));

        interceptor.Clear();
        interceptor.FailNext(new InvalidOperationException("Injected command failure."));
        await Assert.ThrowsAsync<InvalidOperationException>(() =>
            ((IDocumentRepository)store).FindAsync(new DocumentIdentity.Resource(missing)).AsTask());
        Assert.Same(context, Assert.Single(interceptor.Contexts.Distinct()));

        interceptor.Clear();
        Assert.Null(await ((IDocumentRepository)store).FindAsync(new DocumentIdentity.Resource(missing)));
        Assert.Same(context, Assert.Single(interceptor.Contexts.Distinct()));
    });

    [PostgreSqlFact]
    public Task ExplicitConnectionOptionsStayUnpooledAndKeepCallerOwnership() => WithEmptyDatabase(async source =>
    {
        await new PostgreSqlStorageMigrator(source).MigrateAsync();
        await using var connection = await source.OpenConnectionAsync();
        var interceptor = new LeaseTrackingInterceptor();
        var options = new DbContextOptionsBuilder<CellBridgeDbContext>()
            .UseNpgsql(connection).AddInterceptors(interceptor).Options;
        var store = new PostgreSqlStateStore(options);
        var content = new PostgreSqlContentStore(options);

        Assert.Null(await ((IDocumentRepository)store).FindAsync(new DocumentIdentity.Resource(Guid.NewGuid())));
        var first = Assert.Single(interceptor.Contexts.Distinct());
        interceptor.Clear();
        Assert.Null(await ((IDocumentRepository)store).FindAsync(new DocumentIdentity.Resource(Guid.NewGuid())));
        var second = Assert.Single(interceptor.Contexts.Distinct());

        Assert.NotSame(first, second);
        Assert.Equal(ConnectionState.Open, connection.State);
        var handle = await content.WriteAsync(new MemoryStream(new byte[] { 1, 2, 3 }, writable: false));
        Assert.Equal(new byte[] { 1, 2, 3 }, await content.ReadVerifiedAsync(handle));
        Assert.Equal(ConnectionState.Open, connection.State);
    });

    [PostgreSqlFact]
    public Task PartialStreamDisposalIsIdempotentAndReturnsFailedEnumeratorLease() =>
        WithInitializedDatabaseAsync(new(), async source =>
        {
            var interceptor = new LeaseTrackingInterceptor();
            var options = new DbContextOptionsBuilder<CellBridgeDbContext>()
                .UseNpgsql(source).AddInterceptors(interceptor).Options;
            var content = new PostgreSqlContentStore(options);
            var bytes = Enumerable.Range(0, 2 * 65536).Select(index => (byte)(index * 31)).ToArray();
            var handle = await content.WriteAsync(new MemoryStream(bytes, writable: false));

            foreach (var disposeSynchronously in new[] { false, true })
            {
                interceptor.Clear();
                var first = await content.OpenReadAsync(handle);
                Assert.Equal(17, await first.ReadAsync(new byte[17].AsMemory()));
                var leasedContext = Assert.Single(interceptor.Contexts.Distinct());
                var disposalFailure = interceptor.DelayNextReaderDisposeFailure();
                var firstDisposal = disposeSynchronously
                    ? Task.Run(first.Dispose)
                    : Task.Run(async () => await first.DisposeAsync());
                await disposalFailure.Started;
                var concurrentDisposal = disposeSynchronously
                    ? first.DisposeAsync().AsTask()
                    : Task.Run(first.Dispose);
                Assert.False(firstDisposal.IsCompleted);
                Assert.False(concurrentDisposal.IsCompleted);
                disposalFailure.Release();
                await Assert.ThrowsAsync<InvalidOperationException>(() => firstDisposal);
                await Assert.ThrowsAsync<InvalidOperationException>(() => concurrentDisposal);
                Assert.False(first.CanRead);
                Assert.Throws<ObjectDisposedException>(() => first.Read(new byte[1], 0, 1));
                await Assert.ThrowsAsync<ObjectDisposedException>(() =>
                    first.ReadAsync(new byte[1].AsMemory()).AsTask());

                interceptor.Clear();
                await using var second = await content.OpenReadAsync(handle);
                Assert.Same(leasedContext, Assert.Single(interceptor.Contexts.Distinct()));
                Assert.Throws<InvalidOperationException>(first.Dispose);
                await Assert.ThrowsAsync<InvalidOperationException>(() => first.DisposeAsync().AsTask());
                using var copy = new MemoryStream();
                await second.CopyToAsync(copy);
                Assert.Equal(bytes, copy.ToArray());
                Assert.All(interceptor.Contexts, context => Assert.Same(leasedContext, context));
            }
        });

    [PostgreSqlFact]
    public Task StreamDisposalWaitsForActiveReadBeforeReturningContextLease() =>
        WithInitializedDatabaseAsync(new(), async source =>
        {
            var interceptor = new LeaseTrackingInterceptor();
            var options = new DbContextOptionsBuilder<CellBridgeDbContext>()
                .UseNpgsql(source).AddInterceptors(interceptor).Options;
            var content = new PostgreSqlContentStore(options);
            var bytes = Enumerable.Range(0, 2 * 65536).Select(index => (byte)(index * 17)).ToArray();
            var handle = await content.WriteAsync(new MemoryStream(bytes, writable: false));

            foreach (var disposeSynchronously in new[] { false, true })
            {
                interceptor.Clear();
                var delay = interceptor.DelayNextChunkReader();
                var first = await content.OpenReadAsync(handle);
                var leasedContext = Assert.Single(interceptor.Contexts.Distinct());
                var read = first.ReadAsync(new byte[17].AsMemory()).AsTask();
                await delay.Started;

                var firstDisposal = disposeSynchronously
                    ? Task.Run(first.Dispose)
                    : first.DisposeAsync().AsTask();
                var concurrentDisposal = disposeSynchronously
                    ? first.DisposeAsync().AsTask()
                    : Task.Run(first.Dispose);
                await delay.CancellationObserved;
                Assert.False(firstDisposal.IsCompleted);
                Assert.False(concurrentDisposal.IsCompleted);
                await Assert.ThrowsAsync<ObjectDisposedException>(() =>
                    first.ReadAsync(new byte[1].AsMemory()).AsTask());

                await using var second = await content.OpenReadAsync(handle);
                var contextsWhileReadIsActive = interceptor.Contexts.Distinct().ToArray();
                Assert.Equal(2, contextsWhileReadIsActive.Length);
                Assert.Same(leasedContext, contextsWhileReadIsActive[0]);
                Assert.NotSame(leasedContext, contextsWhileReadIsActive[1]);

                delay.Release();
                await Assert.ThrowsAnyAsync<OperationCanceledException>(() => read);
                await Task.WhenAll(firstDisposal, concurrentDisposal);

                interceptor.Clear();
                await using var returnedLease = await content.OpenReadAsync(handle);
                Assert.Same(leasedContext, Assert.Single(interceptor.Contexts.Distinct()));
            }
        });

    internal static Task WithInitializedDatabaseAsync(StorageLimits limits, Func<NpgsqlDataSource, Task> test) =>
        WithEmptyDatabase(async source =>
        {
            await new PostgreSqlStorageMigrator(source, limits).MigrateAsync();
            await test(source);
        });

    internal static async Task WithEmptyDatabase(Func<NpgsqlDataSource, Task> test)
    {
        var connectionString = Environment.GetEnvironmentVariable("ConnectionStrings__cellbridge")!;
        await using var admin = NpgsqlDataSource.Create(connectionString);
        var database = "cellbridge_ef_upgrade_" + Guid.NewGuid().ToString("N");
        await using (var create = admin.CreateCommand($"CREATE DATABASE {database}")) await create.ExecuteNonQueryAsync();
        try
        {
            await using var source = NpgsqlDataSource.Create(new NpgsqlConnectionStringBuilder(connectionString) { Database = database }.ConnectionString);
            await test(source);
        }
        finally
        {
            await using var drop = admin.CreateCommand($"DROP DATABASE {database} WITH (FORCE)");
            await drop.ExecuteNonQueryAsync();
        }
    }

    private sealed class LeaseTrackingInterceptor : DbCommandInterceptor
    {
        private Exception? _nextFailure;
        private DelayedDisposeFailure? _nextReaderDisposeFailure;
        private DelayedReader? _nextChunkReaderDelay;
        public List<DbContext> Contexts { get; } = [];
        public List<int?> CommandTimeouts { get; } = [];

        public void Clear()
        {
            Contexts.Clear();
            CommandTimeouts.Clear();
        }
        public void FailNext(Exception exception) => _nextFailure = exception;
        public DelayedDisposeFailure DelayNextReaderDisposeFailure()
        {
            var failure = new DelayedDisposeFailure();
            if (Interlocked.CompareExchange(ref _nextReaderDisposeFailure, failure, null) is not null)
                throw new InvalidOperationException("A reader disposal failure is already pending.");
            return failure;
        }
        public DelayedReader DelayNextChunkReader()
        {
            var delay = new DelayedReader();
            if (Interlocked.CompareExchange(ref _nextChunkReaderDelay, delay, null) is not null)
                throw new InvalidOperationException("A chunk reader delay is already pending.");
            return delay;
        }

        public override async ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command,
            CommandEventData eventData, InterceptionResult<DbDataReader> result,
            CancellationToken cancellationToken = default)
        {
            if (eventData.Context is { } context)
            {
                Contexts.Add(context);
                CommandTimeouts.Add(context.Database.GetCommandTimeout());
            }
            var failure = Interlocked.Exchange(ref _nextFailure, null);
            if (failure is not null) throw failure;
            if (command.CommandText.Contains("cellbridge_chunks", StringComparison.OrdinalIgnoreCase) &&
                Interlocked.Exchange(ref _nextChunkReaderDelay, null) is { } delay)
                await delay.WaitAsync(cancellationToken).ConfigureAwait(false);
            return result;
        }

        public override InterceptionResult DataReaderDisposing(DbCommand command,
            DataReaderDisposingEventData eventData, InterceptionResult result)
        {
            Interlocked.Exchange(ref _nextReaderDisposeFailure, null)?.WaitAndThrow();
            return result;
        }
    }

    private sealed class DelayedDisposeFailure
    {
        private readonly TaskCompletionSource _started =
            new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource _release =
            new(TaskCreationOptions.RunContinuationsAsynchronously);

        public Task Started => _started.Task;
        public void Release() => _release.TrySetResult();

        public void WaitAndThrow()
        {
            _started.TrySetResult();
            _release.Task.GetAwaiter().GetResult();
            throw new InvalidOperationException("Injected reader disposal failure.");
        }
    }

    private sealed class DelayedReader
    {
        private readonly TaskCompletionSource _started =
            new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource _cancellationObserved =
            new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource _release =
            new(TaskCreationOptions.RunContinuationsAsynchronously);

        public Task Started => _started.Task;
        public Task CancellationObserved => _cancellationObserved.Task;
        public void Release() => _release.TrySetResult();

        public async Task WaitAsync(CancellationToken cancellationToken)
        {
            _started.TrySetResult();
            try { await _release.Task.WaitAsync(cancellationToken).ConfigureAwait(false); }
            catch (OperationCanceledException)
            {
                _cancellationObserved.TrySetResult();
                await _release.Task.ConfigureAwait(false);
                throw;
            }
        }
    }
}
