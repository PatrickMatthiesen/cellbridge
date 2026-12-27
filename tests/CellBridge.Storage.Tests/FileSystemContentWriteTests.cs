using System.Collections.Concurrent;
using System.ComponentModel;
using System.Data.Common;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.FileSystem;
using CellBridge.Storage.PostgreSql;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Microsoft.Win32.SafeHandles;
using Npgsql;

namespace CellBridge.Storage.Tests;

public sealed class FileSystemContentWriteTests
{
    [Theory]
    [InlineData(6)]
    [InlineData(16)]
    public async Task ConcurrentWritersPublishOneVerifiedFilePerDigest(int writersPerDigest)
    {
        using var files = new PortabilityTests.TemporaryFiles();
        var root = files.Path("objects");
        var stores = new[] { new FileSystemContentStore(root), new FileSystemContentStore(root) };
        var inputs = new[] { RandomNumberGenerator.GetBytes(131073), RandomNumberGenerator.GetBytes(131073) };
        var start = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var writes = inputs.Select(bytes => Task.WhenAll(Enumerable.Range(0, writersPerDigest).Select(i =>
            stores[i % 2].WriteAsync(new PausedInput(bytes, start.Task)).AsTask()))).ToArray();
        int staged = Directory.GetFiles(root, "*.tmp").Length;
        start.SetResult();
        var handles = await Task.WhenAll(writes);
        Assert.Equal(inputs.Length * writersPerDigest, staged);
        Assert.Equal(2, Directory.GetFiles(root).Length);
        for (int i = 0; i < inputs.Length; ++i)
        {
            var digest = Convert.ToHexStringLower(SHA256.HashData(inputs[i]));
            var expected = new ContentHandle(digest, inputs[i].Length, digest);
            Assert.All(handles[i], handle => Assert.Equal(expected, handle));
            Assert.Equal(inputs[i], await stores[i].ReadVerifiedAsync(expected));
        }
    }

    [Fact]
    public async Task WindowsCollisionVerifiesWhilePublishedFileHasDeleteAccess()
    {
        if (!OperatingSystem.IsWindows()) return;

        using var files = new PortabilityTests.TemporaryFiles();
        var root = files.Path("objects");
        var store = new FileSystemContentStore(root);
        var bytes = RandomNumberGenerator.GetBytes(65537);
        using var input = new MemoryStream(bytes);
        var handle = await store.WriteAsync(input);
        var path = Path.Combine(root, handle.Key + ".blob");

        // Hold the access used by a rename after the destination name becomes visible.
        const uint deleteAccess = 0x00010000;
        using var renameHandle = CreateFileW(path, deleteAccess, FileShare.ReadWrite | FileShare.Delete,
            IntPtr.Zero, FileMode.Open, 0, IntPtr.Zero);
        if (renameHandle.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error());

        input.Position = 0;
        Assert.Equal(handle, await store.WriteAsync(input));
        Assert.Equal(path, Assert.Single(Directory.GetFiles(root)));

        await using var read = await store.OpenReadAsync(handle);
        Assert.False(read.CanWrite);
        Assert.Throws<IOException>(() =>
        {
            using var write = File.Open(path, FileMode.Open, FileAccess.Write, FileShare.ReadWrite | FileShare.Delete);
        });
        var actual = new byte[bytes.Length];
        await read.ReadExactlyAsync(actual);
        Assert.Equal(bytes, actual);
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
        await Assert.ThrowsAsync<StorageCorruptionException>(() =>
            ((IImmutableFileContentSource)store).OpenVerifiedFileAsync(handle, default).AsTask());
        Assert.Equal(path, Assert.Single(Directory.GetFiles(root)));
        Assert.Equal(corrupt, await File.ReadAllBytesAsync(path));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(3)]
    [InlineData(65537)]
    public async Task VerifiedFileReadReturnsRewoundBlob(int length)
    {
        using var files = new PortabilityTests.TemporaryFiles();
        var root = files.Path("objects");
        IContentStore store = new FileSystemContentStore(root);
        var item = new PreparedContent(RandomNumberGenerator.GetBytes(length));
        var source = Assert.IsAssignableFrom<IImmutableFileContentSource>(store);
        await Assert.ThrowsAsync<StorageCorruptionException>(() => source.OpenVerifiedFileAsync(item.Handle, default).AsTask());
        await store.WritePreparedAsync([item], default);

        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            source.OpenVerifiedFileAsync(item.Handle, cancellation.Token).AsTask());

        await using var file = await source.OpenVerifiedFileAsync(item.Handle, default);
        Assert.Equal(Path.Combine(root, item.Handle.Key + ".blob"), file.Name);
        Assert.Equal(0, file.Position);
        Assert.False(file.CanWrite);
        var replay = new byte[length];
        await file.ReadExactlyAsync(replay);
        Assert.Equal(item.Bytes, replay);
    }

    [Fact]
    public async Task PreparedHitChecksQuotaAndCancellationWithoutCreatingTemporaryFiles()
    {
        using var files = new PortabilityTests.TemporaryFiles();
        var root = files.Path("objects");
        IContentStore store = new FileSystemContentStore(root);
        var item = new PreparedContent([1, 2, 3]);
        await store.WritePreparedAsync([item], default);
        IContentStore limited = new FileSystemContentStore(root, maxObjectBytes: 2);

        var created = new ConcurrentQueue<string>();
        var sentinelCreated = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        const string sentinel = "sentinel.tmp";
        using var watcher = new FileSystemWatcher(root, "*.tmp") { NotifyFilter = NotifyFilters.FileName };
        watcher.Created += (_, args) =>
        {
            if (args.Name == sentinel) sentinelCreated.TrySetResult();
            else created.Enqueue(args.FullPath);
        };
        watcher.EnableRaisingEvents = true;

        await store.WritePreparedAsync([item, item], default);
        await Assert.ThrowsAsync<StorageQuotaExceededException>(() => limited.WritePreparedAsync([item], default).AsTask());
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            store.WritePreparedAsync([item], new CancellationToken(canceled: true)).AsTask());

        // Wait for the watcher to process events through a known creation after the writes.
        await File.WriteAllBytesAsync(Path.Combine(root, sentinel), []);
        await sentinelCreated.Task.WaitAsync(TimeSpan.FromSeconds(10));
        Assert.Empty(created);
        Assert.Equal(item.Bytes, await store.ReadVerifiedAsync(item.Handle));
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
    public async Task WindowsCollisionPropagatesIncompatibleSharing()
    {
        if (!OperatingSystem.IsWindows()) return;

        using var files = new PortabilityTests.TemporaryFiles();
        var root = files.Path("objects");
        var store = new FileSystemContentStore(root);
        byte[] bytes = [1, 2, 3];
        using var input = new MemoryStream(bytes);
        var handle = await store.WriteAsync(input);
        var path = Path.Combine(root, handle.Key + ".blob");

        using (File.Open(path, FileMode.Open, FileAccess.Write, FileShare.Read | FileShare.Delete))
        {
            input.Position = 0;
            var error = await Assert.ThrowsAsync<IOException>(() => store.WriteAsync(input).AsTask());
            Assert.Equal(unchecked((int)0x80070020), error.HResult); // ERROR_SHARING_VIOLATION
            Assert.Equal(path, Assert.Single(Directory.GetFiles(root)));
        }
        Assert.Equal(bytes, await store.ReadVerifiedAsync(handle));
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

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
    private static extern SafeFileHandle CreateFileW(string path, uint access, FileShare share,
        IntPtr securityAttributes, FileMode creationDisposition, uint flags, IntPtr templateFile);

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

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task PreparedHitReservesWithoutStagingAndChecksCancellationAfterCommit(bool cancel) =>
        RepositoryTestDatabase.WithDatabase(new(), async source =>
        {
            using var files = new PortabilityTests.TemporaryFiles();
            var root = files.Path("objects");
            var item = new PreparedContent([1, 2, 3]);
            IContentStore filesystem = new FileSystemContentStore(root);
            await filesystem.WritePreparedAsync([item], default);
            var path = Path.Combine(root, item.Handle.Key + ".blob");

            using var cancellation = new CancellationTokenSource();
            var options = new DbContextOptionsBuilder<CellBridgeDbContext>().UseNpgsql(source)
                .AddInterceptors(new AfterCommit(() =>
                {
                    Assert.Equal(path, Assert.Single(Directory.GetFiles(root)));
                    if (cancel) cancellation.Cancel();
                })).Options;
            IContentStore store = new PostgreSqlFileSystemContentStore(options, root);
            if (cancel)
                await Assert.ThrowsAnyAsync<OperationCanceledException>(() => store.WritePreparedAsync([item], cancellation.Token).AsTask());
            else
                await store.WritePreparedAsync([item], cancellation.Token);

            await using (var query = source.CreateCommand("SELECT object_key, length, sha256 FROM cellbridge_objects"))
            await using (var reader = await query.ExecuteReaderAsync())
            {
                Assert.True(await reader.ReadAsync());
                Assert.Equal(item.Handle.Key, reader.GetString(0));
                Assert.Equal(item.Handle.Length, reader.GetInt64(1));
                Assert.Equal(item.Handle.Sha256, reader.GetString(2));
                Assert.False(await reader.ReadAsync());
            }
            var verifier = Assert.IsAssignableFrom<IImmutableFileContentSource>(store);
            await using var replay = await verifier.OpenVerifiedFileAsync(item.Handle, default);
            Assert.Equal(path, replay.Name);
            Assert.Equal(0, replay.Position);
            var bytes = new byte[item.Bytes.Length];
            await replay.ReadExactlyAsync(bytes);
            Assert.Equal(item.Bytes, bytes);
        });

    [PostgreSqlFact]
    public Task PreparedHitRejectsCorruptBlobAndConflictingReservation() =>
        RepositoryTestDatabase.WithDatabase(new(), async source =>
        {
            using var files = new PortabilityTests.TemporaryFiles();
            var root = files.Path("objects");
            var item = new PreparedContent([1, 2, 3]);
            IContentStore filesystem = new FileSystemContentStore(root);
            await filesystem.WritePreparedAsync([item], default);
            var path = Path.Combine(root, item.Handle.Key + ".blob");
            IContentStore store = new PostgreSqlFileSystemContentStore(source, root);

            byte[] corrupt = [3, 2, 1];
            await File.WriteAllBytesAsync(path, corrupt);
            await Assert.ThrowsAsync<StorageCorruptionException>(() => store.WritePreparedAsync([item], default).AsTask());
            await Assert.ThrowsAsync<StorageCorruptionException>(() =>
                ((IImmutableFileContentSource)store).OpenVerifiedFileAsync(item.Handle, default).AsTask());
            Assert.Equal(corrupt, await File.ReadAllBytesAsync(path));
            await using (var count = source.CreateCommand("SELECT count(*) FROM cellbridge_objects"))
                Assert.Equal(0L, await count.ExecuteScalarAsync());

            await File.WriteAllBytesAsync(path, item.Bytes);
            await using (var insert = source.CreateCommand("INSERT INTO cellbridge_objects VALUES ($1,$2,$3)"))
            {
                insert.Parameters.AddWithValue(item.Handle.Key);
                insert.Parameters.AddWithValue(item.Handle.Length);
                insert.Parameters.AddWithValue(new string('0', 64));
                await insert.ExecuteNonQueryAsync();
            }
            await Assert.ThrowsAsync<StorageCorruptionException>(() => store.WritePreparedAsync([item], default).AsTask());
            Assert.Equal(path, Assert.Single(Directory.GetFiles(root)));
            Assert.Equal(item.Bytes, await File.ReadAllBytesAsync(path));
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
