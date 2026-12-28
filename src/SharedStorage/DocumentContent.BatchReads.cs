using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Microsoft.EntityFrameworkCore.Infrastructure;

namespace CellBridge.Storage.Shared;

internal sealed partial class DocumentContent<TContext> : IContentBatchReader where TContext : DbContext
{
    public ValueTask<IReadOnlyDictionary<string, byte[]>> ReadManyAsync(IReadOnlyCollection<ContentHandle> handles,
        CancellationToken cancellationToken = default) => ReadBatchAsync(handles, null, cancellationToken);

    internal async ValueTask StageAsync(IReadOnlyCollection<ContentHandle> handles, ContentBatchStaging staging, CancellationToken ct) =>
        await ReadBatchAsync(handles, staging, ct);

    private async ValueTask<IReadOnlyDictionary<string, byte[]>> ReadBatchAsync(IReadOnlyCollection<ContentHandle> handles,
        ContentBatchStaging? staging, CancellationToken cancellationToken)
    {
        var unique = DocumentContentBatchReader.ValidateHandles(handles, _maxObjectBytes, cancellationToken);
        foreach (var handle in unique)
        {
            if (handle.Key.Length != 64 || handle.Key.Any(c => c is not (>= '0' and <= '9' or >= 'a' and <= 'f')) ||
                handle.Key != handle.Sha256)
                throw new StorageCorruptionException("Invalid content handle.");
        }
        if (unique.Length == 0) return new Dictionary<string, byte[]>(StringComparer.Ordinal);
        try
        {
            await using var context = CreateContext();
            await context.Database.OpenConnectionAsync(cancellationToken);
            try
            {
                return await DocumentContentBatchReader.ReadAsync(keys => database.ObjectsAtKeys(context, keys),
                    keys => database.ChunksAtKeys(context, keys), unique, cancellationToken, staging,
                    staging is not null && CanReadChunksSequentially(context));
            }
            finally { await context.Database.CloseConnectionAsync(); }
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { throw; }
        catch (Exception ex) when (database.IsDatabaseException(ex))
        { throw new StorageUnavailableException("Content batch read failed.", ex); }
    }

    private bool CanReadChunksSequentially(TContext context)
    {
        var options = context.GetService<IDbContextOptions>();
        // The sequential reader expects the default projection and executes the
        // generated command directly. Keep EF execution for custom services and hooks.
        if (options.FindExtension<CoreOptionsExtension>() is
            { Model: not null } or { InternalServiceProvider: not null } or { ReplacedServices.Count: > 0 }
            || RelationalOptionsExtension.Extract(options).ExecutionStrategyFactory is not null
            || !database.SupportsSequentialChunkReads(context))
            return false;
        var interceptors = context.GetService<IInterceptors>();
        return interceptors.Aggregate<IDbCommandInterceptor>() is null
            && interceptors.Aggregate<IDbConnectionInterceptor>() is null
            && interceptors.Aggregate<IQueryExpressionInterceptor>() is null;
    }
}
