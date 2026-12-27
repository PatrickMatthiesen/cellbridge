using System.Data.Common;
using System.Security.Cryptography;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.FileSystem;
using CellBridge.Storage.PostgreSql;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Npgsql;

namespace CellBridge.Storage.Tests;

public sealed class FileSystemContentWriteTests
{
    [Fact]
    public async Task ConcurrentWritersPublishOneVerifiedFilePerDigest()
    {
        using var files = new PortabilityTests.TemporaryFiles();
        var root = files.Path("objects");
        var stores = new[] { new FileSystemContentStore(root), new FileSystemContentStore(root) };
        var inputs = new[] { RandomNumberGenerator.GetBytes(131073), RandomNumberGenerator.GetBytes(131073) };
        var start = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var writes = inputs.Select(bytes => Task.WhenAll(Enumerable.Range(0, 6).Select(i =>
            stores[i % 2].WriteAsync(new PausedInput(bytes, start.Task)).AsTask()))).ToArray();
        int staged = Directory.GetFiles(root, "*.tmp").Length;
        start.SetResult();
        var handles = await Task.WhenAll(writes);
        Assert.Equal(12, staged);
        Assert.Equal(2, Directory.GetFiles(root).Length);
        for (int i = 0; i < inputs.Length; ++i)
        {
            var digest = Convert.ToHexStringLower(SHA256.HashData(inputs[i]));
            var expected = new ContentHandle(digest, inputs[i].Length, digest);
            Assert.All(handles[i], handle => Assert.Equal(expected, handle));
            Assert.Equal(inputs[i], await stores[i].ReadVerifiedAsync(expected));
        }
    }

    [Theory]
    [InlineData(2)]
    [InlineData(3)]
    public async Task CollisionDoesNotReplaceOrAcceptCorruptContent(int length)
    {
        using var files = new PortabilityTests.TemporaryFiles();
        var root = files.Path("objects");
        var store = new FileSystemContentStore(root);
        byte[] bytes = [1, 2, 3];
        var handle = await store.WriteAsync(new MemoryStream(bytes));
        var path = Path.Combine(root, handle.Key + ".blob");
        var corrupt = new byte[length];
        await File.WriteAllBytesAsync(path, corrupt);
        await Assert.ThrowsAsync<StorageCorruptionException>(() => store.WriteAsync(new MemoryStream(bytes)).AsTask());
        await Assert.ThrowsAsync<StorageCorruptionException>(() =>
            ((IContentStore)store).WritePreparedAsync([new(bytes)], default).AsTask());
        await Assert.ThrowsAsync<StorageCorruptionException>(() => store.OpenReadAsync(handle).AsTask());
        Assert.Equal(path, Assert.Single(Directory.GetFiles(root)));
        Assert.Equal(corrupt, await File.ReadAllBytesAsync(path));
    }

    [Fact]
    public async Task PreparedBuffersPublishOnceAndRespectObjectLimits()
    {
        using var files = new PortabilityTests.TemporaryFiles();
        var root = files.Path("objects");
        IContentStore store = new FileSystemContentStore(root, maxObjectBytes: 65537);
        Assert.IsAssignableFrom<IPreparedContentWriter>(store);
        var item = new PreparedContent(RandomNumberGenerator.GetBytes(65537));
        await store.WritePreparedAsync([item, item], default);
        Assert.Equal(item.Bytes, await store.ReadVerifiedAsync(item.Handle));
        await Assert.ThrowsAsync<StorageQuotaExceededException>(() =>
            store.WritePreparedAsync([new(new byte[65538])], default).AsTask());
        Assert.Single(Directory.GetFiles(root));
    }

    [Fact]
    public async Task InputFailureRemovesPartialFile()
    {
        using var files = new PortabilityTests.TemporaryFiles();
        var root = files.Path("objects");
        var store = new FileSystemContentStore(root);
        await Assert.ThrowsAsync<IOException>(() => store.WriteAsync(new FailedInput()).AsTask());
        Assert.Empty(Directory.GetFiles(root));
    }

    private sealed class PausedInput(byte[] bytes, Task start) : MemoryStream(bytes)
    {
        public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            await start;
            return await base.ReadAsync(buffer, cancellationToken);
        }
    }

    private sealed class FailedInput() : MemoryStream(new byte[65536])
    {
        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default) =>
            Position == Length ? throw new IOException("Injected input failure.") : base.ReadAsync(buffer, cancellationToken);
    }
}

[Collection("PostgreSQL")]
public sealed class PostgreSqlFileSystemContentWriteTests
{
    [Theory]
    [InlineData(true, false)]
    [InlineData(false, false)]
    [InlineData(true, true)]
    [InlineData(false, true)]
    public Task InterruptedCommitLeavesOnlyReservationAndRetryPublishes(bool cancel, bool prepared) =>
        RepositoryTestDatabase.WithDatabase(new(), async source =>
        {
            using var files = new PortabilityTests.TemporaryFiles();
            var root = files.Path("objects");
            var bytes = RandomNumberGenerator.GetBytes(65537);
            var digest = Convert.ToHexStringLower(SHA256.HashData(bytes));
            using var cancellation = new CancellationTokenSource();
            var options = new DbContextOptionsBuilder<CellBridgeDbContext>().UseNpgsql(source)
                .AddInterceptors(new AfterCommit(() =>
                {
                    var path = Assert.Single(Directory.GetFiles(root));
                    Assert.EndsWith(".tmp", path);
                    Assert.Equal(bytes.Length, new FileInfo(path).Length);
                    if (cancel) cancellation.Cancel();
                    else throw new NpgsqlException("Lost reservation commit reply.");
                })).Options;
            var store = new PostgreSqlFileSystemContentStore(options, root);
            Assert.IsAssignableFrom<IPreparedContentWriter>(store);
            var item = new PreparedContent(bytes);
            Task write = prepared ? store.WritePreparedAsync([item], cancellation.Token).AsTask()
                : store.WriteAsync(new MemoryStream(bytes), cancellation.Token).AsTask();
            if (cancel) await Assert.ThrowsAnyAsync<OperationCanceledException>(() => write);
            else await Assert.ThrowsAsync<StorageUnavailableException>(() => write);
            Assert.Empty(Directory.GetFiles(root));
            await using (var query = source.CreateCommand("SELECT object_key, length, sha256 FROM cellbridge_objects"))
            await using (var reader = await query.ExecuteReaderAsync())
            {
                Assert.True(await reader.ReadAsync());
                Assert.Equal(digest, reader.GetString(0));
                Assert.Equal(bytes.Length, reader.GetInt64(1));
                Assert.Equal(digest, reader.GetString(2));
                Assert.False(await reader.ReadAsync());
            }
            var retry = new PostgreSqlFileSystemContentStore(source, root);
            if (prepared) await retry.WritePreparedAsync([item], default);
            var handle = await retry.WriteAsync(new MemoryStream(bytes));
            Assert.Equal(new ContentHandle(digest, bytes.Length, digest), handle);
            Assert.Equal(bytes, await retry.ReadVerifiedAsync(handle));
            Assert.Single(Directory.GetFiles(root));
        });

    [PostgreSqlFact]
    public Task QuotaPrecedesReservationAndInvalidReservationPreventsPublication() =>
        RepositoryTestDatabase.WithDatabase(new(), async source =>
        {
            using var files = new PortabilityTests.TemporaryFiles();
            var root = files.Path("objects");
            var store = new PostgreSqlFileSystemContentStore(source, root, maxObjectBytes: 65536);
            await Assert.ThrowsAsync<StorageQuotaExceededException>(() => store.WriteAsync(new MemoryStream(new byte[65537])).AsTask());
            Assert.Empty(Directory.GetFiles(root));
            await using (var count = source.CreateCommand("SELECT count(*) FROM cellbridge_objects"))
                Assert.Equal(0L, await count.ExecuteScalarAsync());

            var bytes = new byte[65536];
            await using (var insert = source.CreateCommand("INSERT INTO cellbridge_objects VALUES ($1,0,$1)"))
            {
                insert.Parameters.AddWithValue(Convert.ToHexStringLower(SHA256.HashData(bytes)));
                await insert.ExecuteNonQueryAsync();
            }
            await Assert.ThrowsAsync<StorageCorruptionException>(() => store.WriteAsync(new MemoryStream(bytes)).AsTask());
            await Assert.ThrowsAsync<StorageCorruptionException>(() =>
                store.WritePreparedAsync([new(bytes)], default).AsTask());
            Assert.Empty(Directory.GetFiles(root));
        });

    private sealed class AfterCommit(Action action) : DbTransactionInterceptor
    {
        public override Task TransactionCommittedAsync(DbTransaction transaction, TransactionEndEventData eventData,
            CancellationToken cancellationToken = default)
        {
            action();
            return Task.CompletedTask;
        }
    }
}
