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
public sealed class FileSystemContentStore : IContentStore
{
    private const int BlockSize = 64 * 1024;
    private static readonly ArrayPool<byte> WriteBuffers = ArrayPool<byte>.Create(BlockSize, maxArraysPerBucket: 4);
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

    internal async ValueTask<ContentHandle> WriteAsync(Stream source,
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
                handle = await StageAsync(source, output, cancellationToken);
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
                published = MoveFileEx(temporary, destination, 8); // MOVEFILE_WRITE_THROUGH
                if (!published)
                {
                    var error = Marshal.GetLastWin32Error();
                    if (!File.Exists(destination)) throw new IOException("Saving file content failed.", error);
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
                // Only our own file was hashed as it was written.
                await using var verified = await OpenReadAsync(handle, cancellationToken);
            }
            return handle;
        }
        finally { if (!published) File.Delete(temporary); }
    }

    private async ValueTask<ContentHandle> StageAsync(Stream source, Stream output, CancellationToken cancellationToken)
    {
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var buffer = WriteBuffers.Rent(BlockSize);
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
        finally { WriteBuffers.Return(buffer, clearArray: true); }
    }

    public async ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default)
    {
        FileStream stream;
        try { stream = new FileStream(ObjectPath(handle.Key), FileMode.Open, FileAccess.Read, FileShare.Read, 4096, FileOptions.Asynchronous); }
        catch (FileNotFoundException ex) { throw new StorageCorruptionException("Referenced content is missing.", ex); }
        try
        {
            if (stream.Length != handle.Length ||
                Convert.ToHexStringLower(await SHA256.HashDataAsync(stream, cancellationToken)) != handle.Sha256)
                throw new StorageCorruptionException("Referenced content does not match its integrity metadata.");
            stream.Position = 0;
            return stream;
        }
        catch { await stream.DisposeAsync(); throw; }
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
