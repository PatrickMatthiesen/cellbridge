using System.Buffers;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Storage.FileSystem;

/// <summary>
/// Immutable content on a local Windows/Linux filesystem. Published objects are
/// never deleted. Shared must only be enabled for a backend whose flush and rename
/// guarantees have been verified by the operator; it does not enable file sharing.
/// </summary>
public sealed class FileSystemContentStore : IContentStore, IContentVerificationSource, IImmutableFileContentSource, IPreparedContentWriter
{
    private const int BlockSize = 64 * 1024;
    private static readonly ArrayPool<byte> Buffers = ArrayPool<byte>.Create(BlockSize, maxArraysPerBucket: 4);
    private readonly string _root;
    private readonly long _maxObjectBytes;
    public bool Durable => true;
    public bool Shared { get; }
    public FileSystemContentStore(string root, long maxObjectBytes = 512L * 1024 * 1024, bool shared = false)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(root);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxObjectBytes);
        if (!OperatingSystem.IsWindows() && !OperatingSystem.IsLinux())
            throw new PlatformNotSupportedException("Filesystem content storage is supported on Windows and Linux.");
        _root = Path.GetFullPath(root);
        _maxObjectBytes = maxObjectBytes;
        Shared = shared;
        var missing = new Stack<string>();
        for (var path = _root; !Directory.Exists(path); path = Path.GetDirectoryName(path)!)
            missing.Push(path);
        while (missing.TryPop(out var path))
        {
            ConfidentialFileSystem.CreateDirectory(path);
            FlushDirectory(Path.GetDirectoryName(path)!);
        }
        FlushDirectory(_root);
    }

    public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default) =>
        WriteAsync(source, reserve: null, cancellationToken);

    internal ValueTask<ContentHandle> WriteAsync(Stream source,
        Func<ContentHandle, CancellationToken, Task>? reserve, CancellationToken cancellationToken) =>
        WriteCoreAsync(output => StageAsync(source, output, cancellationToken), reserve, cancellationToken);

    async ValueTask IPreparedContentWriter.WritePreparedAsync(PreparedContent[] batch, CancellationToken cancellationToken)
    {
        foreach (var item in batch) await WritePreparedAsync(item, null, cancellationToken);
    }

    internal async ValueTask<ContentHandle> WritePreparedAsync(PreparedContent item,
        Func<ContentHandle, CancellationToken, Task>? reserve, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        var handle = item.Handle;
        StorageLimits.Check("object bytes", handle.Length, _maxObjectBytes);
        if (File.Exists(ObjectPath(handle.Key)))
        {
            await using var existing = await OpenVerifiedFileAsync(handle, ct);
            if (reserve is not null)
            {
                ct.ThrowIfCancellationRequested();
                await reserve(handle, ct);
            }
            ct.ThrowIfCancellationRequested();
            // The writer that published this file may still be about to sync the directory.
            FlushDirectory(_root);
            ct.ThrowIfCancellationRequested();
            return handle;
        }

        return await WriteCoreAsync(async output =>
        {
            await output.WriteAsync(item.Bytes, ct);
            return handle;
        }, reserve, ct);
    }

    private async ValueTask<ContentHandle> WriteCoreAsync(Func<Stream, ValueTask<ContentHandle>> stage,
        Func<ContentHandle, CancellationToken, Task>? reserve, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var temporary = Path.Combine(_root, Guid.NewGuid().ToString("N") + ".tmp");
        var output = ConfidentialFileSystem.CreateFile(temporary, FileAccess.Write, bufferSize: 4096);
        var published = false;
        try
        {
            ContentHandle handle;
            await using (output)
            {
                handle = await stage(output);
                await output.FlushAsync(cancellationToken);
                output.Flush(flushToDisk: true);
                if (reserve is not null)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    await reserve(handle, cancellationToken);
                }
            }

            // A cancelled or unconfirmed reservation may leave a row but must never publish a file.
            cancellationToken.ThrowIfCancellationRequested();
            var destination = ObjectPath(handle.Key);
            if (OperatingSystem.IsWindows())
            {
                const uint moveFileWriteThrough = 8;
                const int errorFileExists = 80;
                const int errorAlreadyExists = 183;
                published = MoveFileEx(temporary, destination, moveFileWriteThrough);
                if (!published)
                {
                    var error = Marshal.GetLastWin32Error();
                    if (error is not (errorFileExists or errorAlreadyExists))
                        throw new IOException("Saving file content failed.", Marshal.GetHRForLastWin32Error());
                }
            }
            else
            {
                try
                {
                    File.Move(temporary, destination, overwrite: false);
                    published = true;
                }
                catch (IOException) when (File.Exists(destination)) { }
                // A concurrent winner may still be about to sync the directory.
                FlushDirectory(_root);
            }
            if (!published)
            {
                // Our digest only covers the bytes we supplied. Verify a concurrent winner separately.
                await using var existing = OpenObject(handle, cancellationToken);
                await VerifyStreamAsync(existing, handle, cancellationToken);
            }
            return handle;
        }
        finally { if (!published) File.Delete(temporary); }
    }

    private async ValueTask<ContentHandle> StageAsync(Stream source, Stream output, CancellationToken cancellationToken)
    {
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var buffer = Buffers.Rent(BlockSize);
        try
        {
            long length = 0;
            int read;
            while ((read = await source.ReadAsync(buffer.AsMemory(0, BlockSize), cancellationToken)) != 0)
            {
                length = checked(length + read);
                StorageLimits.Check("object bytes", length, _maxObjectBytes);
                hash.AppendData(buffer.AsSpan(0, read));
                await output.WriteAsync(buffer.AsMemory(0, read), cancellationToken);
            }
            var digest = Convert.ToHexStringLower(hash.GetHashAndReset());
            return new ContentHandle(digest, length, digest);
        }
        finally { Buffers.Return(buffer, clearArray: true); }
    }

    public async ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default)
    {
        if (handle.Length <= BlockSize)
            return new MemoryStream(await this.ReadVerifiedAsync(handle, cancellationToken: cancellationToken), writable: false);

        return await OpenVerifiedFileAsync(handle, cancellationToken);
    }

    ValueTask<FileStream> IImmutableFileContentSource.OpenVerifiedFileAsync(ContentHandle handle, CancellationToken cancellationToken) =>
        OpenVerifiedFileAsync(handle, cancellationToken);

    private async ValueTask<FileStream> OpenVerifiedFileAsync(ContentHandle handle, CancellationToken cancellationToken)
    {
        var stream = OpenObject(handle, cancellationToken);
        try
        {
            await VerifyStreamAsync(stream, handle, cancellationToken);
            stream.Position = 0;
            return stream;
        }
        catch { await stream.DisposeAsync(); throw; }
    }

    ValueTask<Stream> IContentVerificationSource.OpenReadForVerificationAsync(ContentHandle handle, CancellationToken cancellationToken) =>
        ValueTask.FromResult<Stream>(OpenObject(handle, cancellationToken));

    private FileStream OpenObject(ContentHandle handle, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        // MoveFileEx can expose the published name while its handle still has DELETE access.
        var share = OperatingSystem.IsWindows() ? FileShare.Read | FileShare.Delete : FileShare.Read;
        FileStream stream;
        try { stream = new FileStream(ObjectPath(handle.Key), FileMode.Open, FileAccess.Read, share, 4096, FileOptions.Asynchronous); }
        catch (FileNotFoundException ex) { throw new StorageCorruptionException("Referenced content is missing.", ex); }
        try
        {
            if (stream.Length != handle.Length)
                throw new StorageCorruptionException("Referenced content does not match its integrity metadata.");
            return stream;
        }
        catch { stream.Dispose(); throw; }
    }

    private static async ValueTask VerifyStreamAsync(FileStream stream, ContentHandle handle, CancellationToken cancellationToken)
    {
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var buffer = Buffers.Rent((int)Math.Clamp(handle.Length, 1, BlockSize));
        try
        {
            long remaining = handle.Length;
            while (remaining != 0)
            {
                int read = await stream.ReadAsync(buffer.AsMemory(0, (int)Math.Min(remaining, BlockSize)), cancellationToken);
                if (read == 0)
                    throw new StorageCorruptionException("Referenced content is shorter than its declared length.");
                hash.AppendData(buffer.AsSpan(0, read));
                remaining -= read;
            }
            if (await stream.ReadAsync(buffer.AsMemory(0, 1), cancellationToken) != 0 ||
                Convert.ToHexStringLower(hash.GetHashAndReset()) != handle.Sha256)
                throw new StorageCorruptionException("Referenced content does not match its integrity metadata.");
            cancellationToken.ThrowIfCancellationRequested();
        }
        finally { Buffers.Return(buffer, clearArray: true); }
    }

    private string ObjectPath(string key)
    {
        if (key.Length != 64 || key.Any(c => !char.IsAsciiHexDigit(c)) || key != key.ToLowerInvariant())
            throw new StorageCorruptionException("Invalid content key.");
        return Path.Combine(_root, key + ".blob");
    }
    /// <summary>Only for maintenance with every reader and writer stopped.</summary>
    public static void DeleteQuiescentObject(string root, string key)
    {
        if (!OperatingSystem.IsLinux()) throw new PlatformNotSupportedException("Content cleanup is supported on Linux only.");
        if (key.Length != 64 || key.Any(c => !char.IsAsciiHexDigit(c)) || key != key.ToLowerInvariant())
            throw new StorageCorruptionException("Invalid content key.");
        File.Delete(Path.Combine(root, key + ".blob"));
        FlushDirectory(Path.GetFullPath(root));
    }
    private static void FlushDirectory(string path)
    {
        if (!OperatingSystem.IsLinux()) return;
        int descriptor = Open(path, 0x10000);
        if (descriptor < 0) throw new IOException("Cannot open the content directory for synchronization.");
        try { if (Fsync(descriptor) != 0) throw new IOException("Content directory synchronization failed."); }
        finally { Close(descriptor); }
    }
    [DllImport("libc", EntryPoint = "open", SetLastError = true)] private static extern int Open(string path, int flags);
    [DllImport("libc", EntryPoint = "fsync", SetLastError = true)] private static extern int Fsync(int descriptor);
    [DllImport("libc", EntryPoint = "close")] private static extern int Close(int descriptor);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)] private static extern bool MoveFileEx(string existing, string target, uint flags);
}
