using CellBridge.AspNetCore;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Admin;

/// <summary>Explicit flat-directory import. Existing saved revisions always take precedence.</summary>
public static class DocumentImports
{
    public static async Task<(int Imported, int Skipped)> ImportDirectoryAsync(
        CellBridgeDocumentService service, string directory, SubjectIdentity owner,
        CancellationToken cancellationToken = default)
    {
        if (!Directory.Exists(directory))
            throw new DirectoryNotFoundException($"Import directory does not exist: {directory}");
        var importer = new CellBridgeActor(new SubjectIdentity("system:imports", "imports", "Document imports"), CanCreate: true);
        int imported = 0, skipped = 0;
        foreach (var file in Directory.EnumerateFiles(directory).Order(StringComparer.OrdinalIgnoreCase))
        {
            if (Path.GetFileName(file).StartsWith("~$", StringComparison.Ordinal)) continue;
            var path = "/shared/" + Uri.EscapeDataString(Path.GetFileName(file));
            if (await service.Provider.Documents.FindAsync(new DocumentIdentity.Path(StorageIds.PathKey(DocumentStore.NormalizeUrl(path))), cancellationToken) is not null)
            {
                skipped++;
                continue;
            }
            byte[] bytes;
            await using (var stream = File.OpenRead(file))
                bytes = await ReadDocumentAsync(stream, service.Provider.Limits.MaxDocumentBytes, cancellationToken);
            if (await service.ImportAsync(path, bytes, owner, importer, cancellationToken) is null) skipped++;
            else imported++;
        }
        return (imported, skipped);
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
