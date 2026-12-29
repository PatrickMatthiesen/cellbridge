using System.Security.Cryptography;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using Microsoft.Win32.SafeHandles;

namespace CellBridge.Admin;

/// <summary>Explicit flat-directory import. Existing saved revisions always take precedence.</summary>
public static class DocumentImports
{
    public static async Task<(int Imported, int Skipped)> ImportDirectoryAsync(
        CellBridgeDocumentService service, string directory, SubjectIdentity owner,
        CancellationToken cancellationToken = default, string? resumeDirectory = null)
    {
        if (!Directory.Exists(directory))
            throw new DirectoryNotFoundException($"Import directory does not exist: {directory}");
        if (resumeDirectory is not null)
        {
            try
            {
                directory = ResumableFileTransfer.ResolveDirectory(directory);
                resumeDirectory = ResumableFileTransfer.ResolveDirectory(resumeDirectory);
            }
            catch (IOException error) { throw new UsageException(error.Message); }
            if (Path.GetRelativePath(directory, resumeDirectory) == ".")
                throw new UsageException("Choose a private --resume-directory separate from --directory.");
        }
        var importer = new CellBridgeActor(new SubjectIdentity("system:imports", "imports", "Document imports"), CanCreate: true);
        // Only hash existing paths when a previous run may have left checkpoints.
        bool hasCheckpoints = resumeDirectory is not null && Directory.Exists(resumeDirectory) &&
            Directory.EnumerateFiles(resumeDirectory).Any(file => Path.GetExtension(file) is ".part" or ".blocks");
        int imported = 0, skipped = 0;
        foreach (var file in Directory.EnumerateFiles(directory).Order(StringComparer.OrdinalIgnoreCase))
        {
            if (Path.GetFileName(file).StartsWith("~$", StringComparison.Ordinal)) continue;
            var path = "/shared/" + Uri.EscapeDataString(Path.GetFileName(file));
            if (!hasCheckpoints && await service.Provider.Documents.FindAsync(
                new DocumentIdentity.Path(StorageIds.PathKey(DocumentStore.NormalizeUrl(path))), cancellationToken) is not null)
            {
                skipped++;
                continue;
            }
            var limit = service.Provider.Limits.MaxDocumentBytes;
            DocumentHead? result;
            if (resumeDirectory is not null)
            {
                if (File.GetAttributes(file).HasFlag(FileAttributes.ReparsePoint))
                    throw new UsageException("Use regular files without symbolic links when resuming.");
                using var handle = File.OpenHandle(file, options: FileOptions.Asynchronous | FileOptions.SequentialScan);
                var transfer = await PrepareTransferAsync(handle, resumeDirectory, limit, cancellationToken);
                result = await service.ImportResumableAsync(path, transfer, owner, importer, cancellationToken);
            }
            else
            {
                await using var stream = File.OpenRead(file);
                result = stream.Length > FsshttpdChunker.DefaultChunkSize
                    ? await service.ImportStreamAsync(path, stream, owner, importer, cancellationToken)
                    : await service.ImportAsync(path, await ReadDocumentAsync(stream,
                        Math.Min(limit, FsshttpdChunker.DefaultChunkSize), cancellationToken), owner, importer, cancellationToken);
            }
            if (result is null) skipped++;
            else imported++;
        }
        return (imported, skipped);
    }

    internal static async Task<ResumableFileTransfer> PrepareTransferAsync(SafeFileHandle handle,
        string directory, long maxDocumentBytes, CancellationToken ct)
    {
        var length = RandomAccess.GetLength(handle);
        StorageLimits.Check("document bytes", length, maxDocumentBytes);
        var modified = File.GetLastWriteTimeUtc(handle);
        using var source = new BufferedStream(new FileRange(handle, 0, length, modified), 65536);
        var digest = await SHA256.HashDataAsync(source, ct);
        return new(directory, new Guid(digest.AsSpan(0, 16)), length, Convert.ToHexStringLower(digest), (offset, token) =>
        {
            token.ThrowIfCancellationRequested();
            ArgumentOutOfRangeException.ThrowIfNegative(offset);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(offset, length);
            return ValueTask.FromResult<Stream>(new FileRange(handle, offset, length, modified));
        });
    }

    // Keep the file open across hashing and transfer. Each reader has its own
    // offset on the same handle, even if the path is replaced between reads.
    private sealed class FileRange(SafeFileHandle handle, long offset, long length, DateTime modified) : Stream
    {
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int start, int count) => throw new NotSupportedException();

        public override int Read(byte[] buffer, int start, int count) =>
            Advance(count, RandomAccess.Read(handle, buffer.AsSpan(start, Count(count)), offset));

        public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default) =>
            Advance(buffer.Length, await RandomAccess.ReadAsync(handle, buffer[..Count(buffer.Length)], offset, cancellationToken));

        private int Count(int requested) => (int)Math.Min(requested, length - offset);

        private int Advance(int requested, int read)
        {
            offset += read;
            if ((read == 0 && requested != 0 && offset != length) ||
                (offset == length && (RandomAccess.GetLength(handle) != length || File.GetLastWriteTimeUtc(handle) != modified)))
                throw new IOException("The document changed while being imported.");
            return read;
        }
    }

    internal static async Task<byte[]> ReadDocumentAsync(Stream stream, long maxDocumentBytes, CancellationToken ct)
    {
        var length = stream.Length;
        var limit = Math.Min(maxDocumentBytes, Array.MaxLength);
        StorageLimits.Check("document bytes", length, limit);
        // Keep the allocation bounded by the checked length. Reject a changing file
        // instead of importing a truncated snapshot or growing the buffer.
        var bytes = new byte[(int)length];
        await stream.ReadExactlyAsync(bytes, ct);
        if (await stream.ReadAsync(new byte[1], ct) != 0)
        {
            StorageLimits.Check("document bytes", length + 1, limit);
            throw new IOException("The document grew while being imported.");
        }
        return bytes;
    }
}
