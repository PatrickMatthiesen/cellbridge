using System.Security.Cryptography;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.FileSystem;
using CellBridge.Storage.PostgreSql;
using Npgsql;

namespace CellBridge.Storage.Tests;

public sealed class FileSystemContentReadTests
{
    [Theory]
    [InlineData(0)]
    [InlineData(65536)]
    [InlineData(131073)]
    public async Task VerifiedReadsThroughTheStoreInterfaceRejectCorruption(int length)
    {
        using var files = new PortabilityTests.TemporaryFiles();
        var root = files.Path("objects");
        IContentStore store = new FileSystemContentStore(root);
        var bytes = RandomNumberGenerator.GetBytes(length);
        using var input = new MemoryStream(bytes);
        var handle = await store.WriteAsync(input);

        Assert.Equal(bytes, await store.ReadVerifiedAsync(handle));
        var batch = await store.ReadManyVerifiedAsync([handle, handle]);
        Assert.Single(batch);
        Assert.Equal(bytes, batch[handle.Key]);
        await Assert.ThrowsAsync<StorageCorruptionException>(() =>
            store.ReadManyVerifiedAsync([handle, handle with { Length = length + 1 }]).AsTask());

        var path = Path.Combine(root, handle.Key + ".blob");
        if (length != 0)
        {
            bytes[^1] ^= 0xff;
            await File.WriteAllBytesAsync(path, bytes);
        }
        else handle = handle with { Sha256 = new string('0', 64) };
        await AssertCorruptAsync(store, handle);

        File.Delete(path);
        await AssertCorruptAsync(store, handle);
    }

    [Fact]
    public async Task PostgreSqlFilesystemAdapterUsesTheSharedVerificationPath()
    {
        using var files = new PortabilityTests.TemporaryFiles();
        var root = files.Path("objects");
        var bytes = RandomNumberGenerator.GetBytes(65537);
        using var input = new MemoryStream(bytes);
        var handle = await new FileSystemContentStore(root).WriteAsync(input);
        await using var dataSource = NpgsqlDataSource.Create("Host=localhost");
        IContentStore store = new PostgreSqlFileSystemContentStore(dataSource, root);

        Assert.IsAssignableFrom<IContentVerificationSource>(store);
        Assert.Equal(bytes, await store.ReadVerifiedAsync(handle));
        Assert.Equal(bytes, (await store.ReadManyVerifiedAsync([handle]))[handle.Key]);

        bytes[^1] ^= 0xff;
        await File.WriteAllBytesAsync(Path.Combine(root, handle.Key + ".blob"), bytes);
        await AssertCorruptAsync(store, handle);
    }

    [Theory]
    [InlineData(17, 16)]
    [InlineData(17, 18)]
    [InlineData(131073, 131072)]
    [InlineData(131073, 131074)]
    public async Task AllReadPathsRejectPhysicalLengthMismatches(int length, int physicalLength)
    {
        using var files = new PortabilityTests.TemporaryFiles();
        var root = files.Path("objects");
        IContentStore store = new FileSystemContentStore(root);
        using var input = new MemoryStream(new byte[length]);
        var handle = await store.WriteAsync(input);

        await File.WriteAllBytesAsync(Path.Combine(root, handle.Key + ".blob"), new byte[physicalLength]);

        await AssertCorruptAsync(store, handle);
    }

    [Theory]
    [InlineData(65536, false)]
    [InlineData(65537, true)]
    [InlineData(131073, true)]
    public async Task DirectReadsSupportSeekingAndAsyncReadsWithBoundedMemory(int length, bool fileBacked)
    {
        using var files = new PortabilityTests.TemporaryFiles();
        var root = files.Path("objects");
        IContentStore store = new FileSystemContentStore(root);
        var bytes = RandomNumberGenerator.GetBytes(length);
        using var input = new MemoryStream(bytes);
        var handle = await store.WriteAsync(input);

        await using var stream = await store.OpenReadAsync(handle);

        if (fileBacked) Assert.IsType<FileStream>(stream);
        else
        {
            Assert.IsType<MemoryStream>(stream);
            // The returned stream owns the verified snapshot, even after the backing file changes.
            await File.WriteAllBytesAsync(Path.Combine(root, handle.Key + ".blob"), new byte[length]);
        }
        Assert.True(stream.CanSeek);
        Assert.False(stream.CanWrite);
        Assert.Equal(length, stream.Length);
        Assert.Equal(0, stream.Position);
        var tail = new byte[8];
        Assert.Equal(length - tail.Length, stream.Seek(-tail.Length, SeekOrigin.End));
        await stream.ReadExactlyAsync(tail);
        Assert.Equal(bytes[^tail.Length..], tail);
        stream.Position = 0;
        Assert.Equal(bytes[0], stream.ReadByte());
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => stream.ReadAsync(tail.AsMemory(), new(true)).AsTask());
    }

    [Fact]
    public async Task CancellationAndQuotasAreCheckedBeforeAccessingFiles()
    {
        using var files = new PortabilityTests.TemporaryFiles();
        IContentStore store = new FileSystemContentStore(files.Path("objects"));
        var emptyKey = new string('0', 64);
        var nonemptyKey = new string('1', 64);
        var empty = new ContentHandle(emptyKey, 0, emptyKey);
        var nonempty = new ContentHandle(nonemptyKey, 2, nonemptyKey);
        var canceled = new CancellationToken(canceled: true);

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => store.OpenReadAsync(empty, canceled).AsTask());
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => store.OpenReadAsync(nonempty with { Length = 65537 }, canceled).AsTask());
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => store.ReadVerifiedAsync(empty, cancellationToken: canceled).AsTask());
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => store.ReadManyVerifiedAsync([empty], cancellationToken: canceled).AsTask());
        await Assert.ThrowsAsync<StorageQuotaExceededException>(() => store.ReadVerifiedAsync(nonempty, maxBytes: 1).AsTask());
        await Assert.ThrowsAsync<StorageQuotaExceededException>(() => store.ReadManyVerifiedAsync([empty, nonempty], maxBytes: 1).AsTask());
    }

    private static async Task AssertCorruptAsync(IContentStore store, ContentHandle handle)
    {
        await Assert.ThrowsAsync<StorageCorruptionException>(() => store.OpenReadAsync(handle).AsTask());
        await Assert.ThrowsAsync<StorageCorruptionException>(() => store.ReadVerifiedAsync(handle).AsTask());
        await Assert.ThrowsAsync<StorageCorruptionException>(() => store.ReadManyVerifiedAsync([handle]).AsTask());
    }
}
