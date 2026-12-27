using System.Security.Cryptography;
using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.Shared;

internal sealed class RepositoryContentReader<TContext>(TContext db, IContentStore? external, long maximum,
    IRepositoryDatabase<TContext> database) : IContentStore, IContentBatchReader where TContext : DbContext
{
    public bool Durable => true;
    public bool Shared => true;
    public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException("Repository content verification reads immutable content and does not rewrite it.");
    public async ValueTask<IReadOnlyDictionary<string, byte[]>> ReadManyAsync(IReadOnlyCollection<ContentHandle> handles,
        CancellationToken cancellationToken = default)
    {
        var unique = DocumentContentBatchReader.ValidateHandles(handles, maximum, cancellationToken);
        if (unique.Length == 0) return new Dictionary<string, byte[]>(StringComparer.Ordinal);
        try
        {
            if (external is null)
            {
                await db.Database.OpenConnectionAsync(cancellationToken);
                try
                {
                    return await DocumentContentBatchReader.ReadAsync(keys => database.ObjectsAtKeys(db, keys),
                        keys => database.ChunksAtKeys(db, keys), unique, cancellationToken);
                }
                finally { await db.Database.CloseConnectionAsync(); }
            }
            var result = new Dictionary<string, byte[]>(unique.Length, StringComparer.Ordinal);
            foreach (var batch in unique.Chunk(64))
            {
                await DocumentContentBatchReader.ValidateMetadataAsync(keys => database.ObjectsAtKeys(db, keys), batch, cancellationToken);
                var payloads = await external.ReadManyVerifiedAsync(batch, maximum, cancellationToken);
                foreach (var handle in batch) result.Add(handle.Key, payloads[handle.Key]);
            }
            cancellationToken.ThrowIfCancellationRequested();
            return result;
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { throw; }
        catch (Exception error) when (database.IsDatabaseException(error))
        { throw new StorageUnavailableException("Repository content batch read failed.", error); }
    }
    public async ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default)
    {
        StorageLimits.Check("object bytes", handle.Length, maximum);
        var metadata = await db.Set<ObjectRow>().AsNoTracking().SingleOrDefaultAsync(row => row.ObjectKey == handle.Key, cancellationToken);
        if (metadata is null || metadata.Length != handle.Length || metadata.Sha256 != handle.Sha256)
            throw new StorageCorruptionException("Content metadata disagrees with its immutable handle.");
        if (external is not null) return await external.OpenReadAsync(handle, cancellationToken);
        var options = new FileStreamOptions { Mode = FileMode.CreateNew, Access = FileAccess.ReadWrite, Share = FileShare.None,
            Options = FileOptions.Asynchronous | FileOptions.DeleteOnClose, BufferSize = 65536 };
        if (!OperatingSystem.IsWindows()) options.UnixCreateMode = UnixFileMode.UserRead | UnixFileMode.UserWrite;
        var stream = new FileStream(Path.Combine(Path.GetTempPath(), "cellbridge-content-verify-" + Guid.NewGuid().ToString("N")), options);
        try
        {
            int ordinal = 0;
            await foreach (var chunk in db.Set<ChunkRow>().AsNoTracking().Where(row => row.ObjectKey == handle.Key).OrderBy(row => row.Ordinal)
                .AsAsyncEnumerable().WithCancellation(cancellationToken))
            {
                if (chunk.Ordinal != ordinal++ || chunk.Bytes.Length == 0 || chunk.Bytes.Length > 65536 || chunk.Bytes.Length > handle.Length - stream.Length)
                    throw new StorageCorruptionException("Invalid immutable content chunk sequence.");
                await stream.WriteAsync(chunk.Bytes, cancellationToken);
            }
            if (stream.Length != handle.Length)
                throw new StorageUnavailableException("The database payload is incomplete. Check content integrity or supply the matching filesystem content reader and Storage:ContentRoot.");
            stream.Position = 0;
            if (Convert.ToHexStringLower(await SHA256.HashDataAsync(stream, cancellationToken)) != handle.Sha256)
                throw new StorageCorruptionException("Immutable content digest is corrupt.");
            stream.Position = 0; return stream;
        }
        catch { await stream.DisposeAsync(); throw; }
    }
}
