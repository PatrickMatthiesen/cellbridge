using System.Buffers;
using System.Security.Cryptography;
using System.Text.Json;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Logging;

namespace CellBridge.AspNetCore;

/// <summary>
/// A host-owned transfer of one immutable file. OpenRead receives the absolute byte offset
/// of the first missing block and returns a stream ending at Length. The service disposes it.
/// Use a private, persistent directory and a stable transfer id across retries.
/// </summary>
public sealed record ResumableFileTransfer(string Directory, Guid TransferId, long Length, string Sha256,
    Func<long, CancellationToken, ValueTask<Stream>> OpenRead)
{
    internal const int BlockSize = 4 << 20;

    internal Checkpoint Bind(long limit, string[] binding, ILogger? logger)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(Directory);
        ArgumentNullException.ThrowIfNull(OpenRead);
        if (TransferId == Guid.Empty) throw new ArgumentException("Supply a transfer id.", nameof(TransferId));
        StorageLimits.Check("document bytes", Length, limit);
        if (Sha256 is not { Length: 64 } || !Sha256.All(char.IsAsciiHexDigit))
            throw new ArgumentException("Supply the SHA-256 of the complete file.", nameof(Sha256));
        var digest = Sha256.ToLowerInvariant();
        // Reception and replay must lease exactly the same subject, source, destination and operation.
        var key = Convert.ToHexStringLower(SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(
            new { TransferId, Length, digest, binding })));
        return new(this, key, digest, logger);
    }

    /// <summary>Resolve trusted parent aliases (such as macOS /var) without accepting a linked directory itself.</summary>
    public static string ResolveDirectory(string directory)
    {
        var root = new DirectoryInfo(Path.TrimEndingDirectorySeparator(Path.GetFullPath(directory)));
        RejectLink(root);
        var path = root.FullName;
        for (var parent = root.Parent; parent is not null; parent = parent.Parent)
        {
            if (parent.LinkTarget is null && (!parent.Exists || !parent.Attributes.HasFlag(FileAttributes.ReparsePoint)))
                continue;
            if (parent.ResolveLinkTarget(returnFinalTarget: true) is not DirectoryInfo { Exists: true } target)
                throw new IOException("The parent directory link does not resolve to a directory.");
            path = Path.Combine(target.FullName, Path.GetRelativePath(parent.FullName, path));
            parent = target;
        }
        return path;
    }

    internal sealed class Checkpoint(ResumableFileTransfer transfer, string key, string digest, ILogger? logger)
    {
        internal string Sha256 => digest;

        internal void TryCleanup() => TryCleanup(null);

        private void TryCleanup(FileStream? heldLease)
        {
            try
            {
                var root = ResolveDirectory(transfer.Directory);
                if (!System.IO.Directory.Exists(root)) return;
                RequirePrivate(root);
                var path = Path.Combine(root, key);
                // A parent alias may have changed since reception acquired its lease.
                if (heldLease is not null && heldLease.Name != path + ".lock") return;
                using var lease = heldLease is null ? OpenPrivate(path + ".lock", FileOptions.DeleteOnClose) : null;
                DeleteFiles(path);
            }
            catch (Exception error) when (error is IOException or UnauthorizedAccessException)
            {
                // Publication already succeeded. A matching retry can clean up later.
                logger?.LogWarning("Could not remove a committed transfer checkpoint ({ErrorType}).", error.GetType().Name);
            }
        }

        internal async ValueTask<T> ReceiveAsync<T>(Func<FileStream, string, ValueTask<T>> publish, CancellationToken ct)
        {
            ct.ThrowIfCancellationRequested();
            var root = ResolveDirectory(transfer.Directory);
            ConfidentialFileSystem.CreateDirectory(root);
            RejectLink(new DirectoryInfo(root));
            RequirePrivate(root);
            var path = Path.Combine(root, key);
            using var lease = OpenPrivate(path + ".lock", FileOptions.DeleteOnClose);
            T result;
            await using (var file = OpenPrivate(path + ".part"))
            await using (var journal = OpenPrivate(path + ".blocks"))
            {
                await transfer.ReceiveBlocksAsync(file, journal, digest, ct);
                file.Position = 0;
                result = await publish(file, digest);
            }
            // A null create result may mean another import won the path with different bytes.
            if (result is not null) TryCleanup(lease);
            return result;
        }

        private static void DeleteFiles(string path)
        {
            RejectLink(new FileInfo(path + ".part"));
            RejectLink(new FileInfo(path + ".blocks"));
            File.Delete(path + ".part");
            File.Delete(path + ".blocks");
        }
    }

    private static void RejectLink(FileSystemInfo entry)
    {
        if (entry.LinkTarget is not null || (entry.Exists && entry.Attributes.HasFlag(FileAttributes.ReparsePoint)))
            throw new IOException("Use a private transfer directory without symbolic links or reparse points.");
    }

    private static void RequirePrivate(string path)
    {
        const UnixFileMode shared = UnixFileMode.GroupRead | UnixFileMode.GroupWrite | UnixFileMode.GroupExecute |
            UnixFileMode.OtherRead | UnixFileMode.OtherWrite | UnixFileMode.OtherExecute;
        if (!OperatingSystem.IsWindows() && (File.GetUnixFileMode(path) & shared) != 0)
            throw new UnauthorizedAccessException("Use owner-only permissions for transfer files and directories.");
    }

    private static FileStream OpenPrivate(string path, FileOptions options = FileOptions.Asynchronous)
    {
        RejectLink(new FileInfo(path));
        if (!File.Exists(path)) return ConfidentialFileSystem.CreateFile(path, options: options);
        RequirePrivate(path);
        return new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None, 65536, options);
    }

    private async Task ReceiveBlocksAsync(FileStream file, FileStream journal, string expected, CancellationToken ct)
    {
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var bytes = ArrayPool<byte>.Shared.Rent(BlockSize);
        var savedDigest = new byte[SHA256.HashSizeInBytes];
        try
        {
            long offset = 0;
            // A crash can leave a data tail or a torn journal record. Trust only the
            // contiguous prefix whose bytes still match its flushed block hashes.
            while (offset < Length && journal.Length - journal.Position >= savedDigest.Length)
            {
                int count = (int)Math.Min(Length - offset, BlockSize);
                if (file.Length - offset < count) break;
                var block = bytes.AsMemory(0, count);
                await journal.ReadExactlyAsync(savedDigest, ct);
                await file.ReadExactlyAsync(block, ct);
                if (!SHA256.HashData(block.Span).AsSpan().SequenceEqual(savedDigest)) break;
                hash.AppendData(block.Span);
                offset += count;
            }
            var records = offset / BlockSize + (offset % BlockSize == 0 ? 0 : 1);
            journal.SetLength(records * savedDigest.Length);
            journal.Position = journal.Length;
            file.SetLength(offset);
            file.Position = offset;
            if (offset < Length || Length == 0)
            {
                await using var source = await OpenRead(offset, ct);
                if (Length == 0 && await source.ReadAsync(new byte[1], ct) != 0)
                    throw new InvalidDataException("The transfer exceeds its advertised length.");
                while (offset < Length)
                {
                    int count = (int)Math.Min(Length - offset, BlockSize);
                    var block = bytes.AsMemory(0, count);
                    await source.ReadExactlyAsync(block, ct);
                    if (offset + count == Length && await source.ReadAsync(new byte[1], ct) != 0)
                        throw new InvalidDataException("The transfer exceeds its advertised length.");
                    hash.AppendData(block.Span);
                    await file.WriteAsync(block, ct);
                    file.Flush(flushToDisk: true);
                    await journal.WriteAsync(SHA256.HashData(block.Span), ct);
                    journal.Flush(flushToDisk: true);
                    offset += count;
                }
            }
            if (Convert.ToHexStringLower(hash.GetHashAndReset()) != expected)
            {
                // No trusted information identifies which source block was incorrect.
                journal.SetLength(0);
                file.SetLength(0);
                throw new InvalidDataException("The transfer does not match the expected SHA-256.");
            }
        }
        finally { ArrayPool<byte>.Shared.Return(bytes, clearArray: true); }
    }
}

public sealed partial class CellBridgeDocumentService
{
    /// <summary>Resumes an import from verified local blocks. Existing paths are preserved.</summary>
    public async ValueTask<DocumentHead?> ImportResumableAsync(string escapedPath, ResumableFileTransfer transfer,
        SubjectIdentity owner, CellBridgeActor importer, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(transfer);
        ArgumentNullException.ThrowIfNull(owner);
        ArgumentNullException.ThrowIfNull(importer);
        if (!importer.CanCreate) throw new UnauthorizedAccessException("Document import denied.");
        var path = DocumentStore.NormalizeUrl(escapedPath);
        var checkpoint = transfer.Bind(WholeFileLimit(path, provider.Limits),
            ["import", importer.Identity.Subject, owner.Subject, path], logger);
        var destination = new DocumentIdentity.Path(StorageIds.PathKey(path));
        var existing = await provider.Documents.FindAsync(destination, cancellationToken);
        if (existing is null)
        {
            var created = await checkpoint.ReceiveAsync((file, digest) =>
                CreateOwnedAsync(escapedPath, DocumentSecurity.Create(owner, importer.Identity),
                    cancellationToken, null, null, (id, normalized, security, collectIds) =>
                        IndexedDocumentPublicationBuilder.CreateFromSnapshotAsync(id, normalized, file, digest, security,
                            provider.Content, provider.Limits, cancellationToken, collectIds)), cancellationToken);
            if (created is not null) return created;
            existing = await provider.Documents.FindAsync(destination, cancellationToken);
        }
        if (existing?.Package.ContentSha256 == checkpoint.Sha256 && existing.Package.Length == transfer.Length)
            checkpoint.TryCleanup();
        return null;
    }

    /// <summary>Resumes a conditional whole-file save. Retries must use the same operation key.</summary>
    public ValueTask<WholeFileSaveResult> SaveResumableAsync(Guid resourceId, ResumableFileTransfer transfer,
        string operationKey, CellBridgeActor actor, long expectedLifecycleGeneration, ulong expectedRevision,
        string? hostLockToken = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(transfer);
        return SaveWholeFileCoreAsync(resourceId, null, operationKey, actor,
            (expectedLifecycleGeneration, expectedRevision), hostLockToken, cancellationToken, transfer: transfer);
    }
}
