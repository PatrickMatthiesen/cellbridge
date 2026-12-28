using System.Diagnostics;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Microsoft.AspNetCore.DataProtection;

namespace CellBridge.WebDemo;

internal sealed record DocumentFollowKey(Guid ResourceId, long LifecycleGeneration);
internal sealed record DocumentFollow(DocumentFollowKey Key, ulong ReadThrough);
internal sealed record DocumentFollowDirectory(string Root, string WebRoot, string Scope);

internal sealed class DocumentFollowStore
{
    internal const int Limit = 32;
    private const int MaxBytes = 16 * 1024;
    private readonly string directory;
    private readonly IDataProtector protection;

    public DocumentFollowStore(DocumentFollowDirectory settings, IDataProtectionProvider provider)
    {
        var comparison = OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        var webRoot = Path.TrimEndingDirectorySeparator(Path.GetFullPath(settings.WebRoot));
        directory = Path.Combine(settings.Root, Fingerprint(settings.Scope));
        if (Path.GetPathRoot(settings.Root) == settings.Root || directory.Equals(webRoot, comparison) ||
            directory.StartsWith(webRoot + Path.DirectorySeparatorChar, comparison))
            throw new InvalidOperationException("The follow directory must be private and outside the web root.");

        EnsurePrivateDirectory(settings.Root);
        EnsurePrivateDirectory(directory);
        protection = provider.CreateProtector("CellBridge.WebDemo.DocumentFollows.v1", settings.Scope);
    }

    internal IDataProtector ProtectActions(string subject) => protection.CreateProtector("actions", subject);

    internal ValueTask<DocumentFollow[]> ReadAsync(string subject, CancellationToken ct) =>
        ReadAsync(FilePrefix(subject) + ".bin", ProtectState(subject), ct);

    internal async ValueTask<FollowResult> UpdateAsync(string subject,
        Func<List<DocumentFollow>, CancellationToken, ValueTask<FollowResult>> update,
        Func<CancellationToken, ValueTask<bool>> stillAuthorized, CancellationToken ct)
    {
        var prefix = FilePrefix(subject);
        var snapshot = prefix + ".bin";
        var temporary = prefix + ".tmp";
        var protector = ProtectState(subject);
        await using var lease = await AcquireAsync(prefix + ".lock", ct);
        var follows = (await ReadAsync(snapshot, protector, ct)).ToList();
        var result = await update(follows, ct);
        if (result != FollowResult.Changed)
            return await stillAuthorized(ct) ? result : FollowResult.Hidden;

        var bytes = protector.Protect(JsonSerializer.SerializeToUtf8Bytes(follows));
        if (follows.Count > Limit || bytes.Length > MaxBytes)
            throw new IOException("The follow state exceeds its storage limits.");
        try
        {
            await using (var stream = new FileStream(temporary, FileMode.Create, FileAccess.Write, FileShare.None,
                4096, FileOptions.Asynchronous))
            {
                await stream.WriteAsync(bytes, ct);
                stream.Flush(flushToDisk: true);
            }
            if (!await stillAuthorized(ct)) return FollowResult.Hidden;
            ct.ThrowIfCancellationRequested();
            File.Move(temporary, snapshot, overwrite: true);
            return result;
        }
        finally
        {
            File.Delete(temporary);
        }
    }

    private string FilePrefix(string subject) => Path.Combine(directory, Fingerprint(subject));
    private IDataProtector ProtectState(string subject) => protection.CreateProtector("state", subject);
    private static string Fingerprint(string value) => Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(value)));

    private static async ValueTask<DocumentFollow[]> ReadAsync(string snapshot, IDataProtector protector, CancellationToken ct)
    {
        try
        {
            await using var stream = new FileStream(snapshot, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete,
                4096, FileOptions.Asynchronous | FileOptions.SequentialScan);
            if (stream.Length is <= 0 or > MaxBytes) throw new IOException("Invalid follow state size.");
            var bytes = new byte[stream.Length];
            await stream.ReadExactlyAsync(bytes, ct);
            var follows = JsonSerializer.Deserialize<DocumentFollow[]>(protector.Unprotect(bytes));
            if (follows is null || follows.Length > Limit || follows.Any(follow => follow is not
                    { Key: { ResourceId: var id, LifecycleGeneration: > 0 }, ReadThrough: > 0 } || id == Guid.Empty) ||
                follows.Select(follow => follow.Key.ResourceId).Distinct().Count() != follows.Length)
                throw new IOException("Invalid follow state.");
            return follows;
        }
        catch (FileNotFoundException)
        {
            return [];
        }
    }

    private static async ValueTask<FileStream> AcquireAsync(string path, CancellationToken ct)
    {
        // Keep the lock file in place so every writer locks the same file.
        var timer = Stopwatch.StartNew();
        while (true)
        {
            ct.ThrowIfCancellationRequested();
            try { return new FileStream(path, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None); }
            catch (IOException) when (timer.Elapsed < TimeSpan.FromSeconds(3))
            {
                await Task.Delay(TimeSpan.FromMilliseconds(40), ct);
            }
        }
    }

    private static void EnsurePrivateDirectory(string root)
    {
        for (var directory = new DirectoryInfo(root); directory is not null; directory = directory.Parent)
        {
            if (directory.LinkTarget is not null || directory.Exists && directory.Attributes.HasFlag(FileAttributes.ReparsePoint))
                throw new InvalidOperationException("The follow directory must not traverse a symbolic link.");
        }
        if (OperatingSystem.IsWindows())
        {
            Directory.CreateDirectory(root);
            return;
        }
        const UnixFileMode owner = UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute;
        Directory.CreateDirectory(root, owner);
        if ((File.GetUnixFileMode(root) & (UnixFileMode.GroupRead | UnixFileMode.GroupWrite | UnixFileMode.GroupExecute |
            UnixFileMode.OtherRead | UnixFileMode.OtherWrite | UnixFileMode.OtherExecute)) != 0)
            throw new InvalidOperationException("The follow directory must be accessible only to its service account.");
    }
}
