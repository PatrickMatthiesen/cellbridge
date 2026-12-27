using System.Diagnostics;
using System.Text.Json;
using CellBridge.Editors.AspNetCore;
using Microsoft.AspNetCore.DataProtection;

namespace CellBridge.WebDemo;

internal sealed record DiscussionStorageDirectory(string Root, string WebRoot);

internal sealed class FileEditorDiscussionStore : IEditorDiscussionStore
{
    private const int MaxStoreBytes = 16 * 1024 * 1024;
    private const int MaxDocuments = 256;
    private static readonly JsonSerializerOptions Json = new(JsonSerializerOptions.Web) { MaxDepth = 16 };
    private readonly string snapshotPath;
    private readonly string lockPath;
    private readonly string temporaryPath;
    private readonly IDataProtector protector;

    public FileEditorDiscussionStore(DiscussionStorageDirectory directory, IDataProtectionProvider protection)
    {
        var comparison = OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        var webRoot = Path.TrimEndingDirectorySeparator(Path.GetFullPath(directory.WebRoot));
        if (Path.GetPathRoot(directory.Root) == directory.Root || directory.Root.Equals(webRoot, comparison) ||
            directory.Root.StartsWith(webRoot + Path.DirectorySeparatorChar, comparison))
            throw new InvalidOperationException("The discussion directory must be private and outside the web root.");
        EnsurePrivateDirectory(directory.Root);
        snapshotPath = Path.Combine(directory.Root, "discussions.bin");
        lockPath = Path.Combine(directory.Root, "discussions.lock");
        temporaryPath = Path.Combine(directory.Root, "discussions.tmp");
        protector = protection.CreateProtector("CellBridge.WebDemo.EditorDiscussions.v1");
    }

    public async ValueTask<EditorDiscussionSnapshot?> ReadAsync(EditorDiscussionKey key, CancellationToken cancellationToken) =>
        (await ReadStoreAsync(cancellationToken)).FirstOrDefault(entry => entry.Key == key)?.Snapshot;

    public async ValueTask<IReadOnlyList<EditorDiscussionInboxDocument>> ReadInboxAsync(string subject, CancellationToken cancellationToken)
    {
        var entries = await ReadStoreAsync(cancellationToken);
        var inbox = new List<EditorDiscussionInboxDocument>();
        foreach (var entry in entries)
        {
            var notices = Array.FindAll(entry.Snapshot.Notices, notice => notice.Subject == subject);
            if (notices.Length != 0) inbox.Add(new(entry.Key, notices));
        }
        return inbox;
    }

    public async ValueTask<EditorDiscussionCommit> TryCommitAsync(EditorDiscussionKey key, long expectedVersion,
        EditorDiscussionSnapshot snapshot, Func<CancellationToken, ValueTask> authorizeCommit, CancellationToken cancellationToken)
    {
        if (snapshot.Version != checked(expectedVersion + 1)) throw new ArgumentException("Invalid discussion version.");
        var authorizing = false;
        try
        {
            await using var lease = await AcquireAsync(cancellationToken);
            var entries = await ReadStoreAsync(cancellationToken);
            var index = entries.FindIndex(entry => entry.Key == key);
            if ((index < 0 ? 0 : entries[index].Snapshot.Version) != expectedVersion)
                return EditorDiscussionCommit.Conflict;
            if (index < 0)
            {
                if (entries.Count >= MaxDocuments) return EditorDiscussionCommit.Full;
                entries.Add(new(key, snapshot));
            }
            else entries[index] = new(key, snapshot);

            var bytes = protector.Protect(JsonSerializer.SerializeToUtf8Bytes(entries, Json));
            if (bytes.Length > MaxStoreBytes) return EditorDiscussionCommit.Full;
            try
            {
                await using (var stream = new FileStream(temporaryPath, FileMode.Create, FileAccess.Write, FileShare.None,
                    4096, FileOptions.Asynchronous))
                {
                    await stream.WriteAsync(bytes, cancellationToken);
                    stream.Flush(flushToDisk: true);
                }
                authorizing = true;
                await authorizeCommit(cancellationToken);
                authorizing = false;
                cancellationToken.ThrowIfCancellationRequested();
                File.Move(temporaryPath, snapshotPath, overwrite: true);
                return EditorDiscussionCommit.Saved;
            }
            finally
            {
                File.Delete(temporaryPath);
            }
        }
        catch (UnauthorizedAccessException) when (!authorizing)
        {
            throw new IOException("The discussion store is unavailable.");
        }
    }

    private async ValueTask<List<StoredDiscussion>> ReadStoreAsync(CancellationToken cancellationToken)
    {
        try
        {
            await using var stream = new FileStream(snapshotPath, FileMode.Open, FileAccess.Read,
                FileShare.Read | FileShare.Delete, 4096, FileOptions.Asynchronous | FileOptions.SequentialScan);
            if (stream.Length is <= 0 or > MaxStoreBytes) throw new IOException("Invalid discussion store size.");
            var bytes = new byte[stream.Length];
            await stream.ReadExactlyAsync(bytes, cancellationToken);
            return JsonSerializer.Deserialize<List<StoredDiscussion>>(protector.Unprotect(bytes), Json)
                ?? throw new IOException("Invalid discussion store.");
        }
        catch (FileNotFoundException)
        {
            return [];
        }
        catch (Exception exception) when (exception is JsonException or UnauthorizedAccessException)
        {
            throw new IOException("The discussion store is unavailable.");
        }
    }

    private async ValueTask<FileStream> AcquireAsync(CancellationToken cancellationToken)
    {
        // Keep the lock file in place. Unlinking it could let two processes lock different inodes.
        var timer = Stopwatch.StartNew();
        while (true)
        {
            cancellationToken.ThrowIfCancellationRequested();
            try
            {
                return new FileStream(lockPath, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
            }
            catch (IOException) when (timer.Elapsed < TimeSpan.FromSeconds(3))
            {
                await Task.Delay(TimeSpan.FromMilliseconds(40), cancellationToken);
            }
        }
    }

    private static void EnsurePrivateDirectory(string root)
    {
        var directory = new DirectoryInfo(root);
        for (var parent = directory; parent is not null; parent = parent.Parent)
        {
            if (parent.LinkTarget is not null || parent.Exists && parent.Attributes.HasFlag(FileAttributes.ReparsePoint))
                throw new InvalidOperationException("The discussion directory must not traverse a symbolic link.");
        }
        if (OperatingSystem.IsWindows())
        {
            Directory.CreateDirectory(root);
            return;
        }
        const UnixFileMode owner = UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute;
        const UnixFileMode other = UnixFileMode.GroupRead | UnixFileMode.GroupWrite | UnixFileMode.GroupExecute |
            UnixFileMode.OtherRead | UnixFileMode.OtherWrite | UnixFileMode.OtherExecute;
        Directory.CreateDirectory(root, owner);
        if ((File.GetUnixFileMode(root) & other) != 0)
            throw new InvalidOperationException("The discussion directory must be accessible only to its service account.");
    }

    private sealed record StoredDiscussion(EditorDiscussionKey Key, EditorDiscussionSnapshot Snapshot);
}
