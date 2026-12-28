using CellBridge.Storage.Abstractions;
using CellBridge.Storage.FileSystem;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Npgsql;

namespace CellBridge.Storage.PostgreSql;

/// <summary>Registers immutable filesystem objects in PostgreSQL before publication.</summary>
public sealed class PostgreSqlFileSystemContentStore : IContentStore, IContentVerificationSource, IImmutableFileContentSource, IPreparedContentWriter
{
    private readonly DbContextOptions<CellBridgeDbContext> _options;
    private readonly PooledDbContextFactory<CellBridgeDbContext>? _contextFactory;
    private readonly FileSystemContentStore _files;
    private readonly SemaphoreSlim _writers = new(4);
    public bool Durable => true;
    public bool Shared => _files.Shared;

    public PostgreSqlFileSystemContentStore(NpgsqlDataSource source, string root,
        long maxObjectBytes = 512L * 1024 * 1024, bool shared = false)
        : this(PostgreSqlDatabase.CreateOptions(source), root, maxObjectBytes, shared) { }

    public PostgreSqlFileSystemContentStore(DbContextOptions<CellBridgeDbContext> options, string root,
        long maxObjectBytes = 512L * 1024 * 1024, bool shared = false)
    {
        _options = PostgreSqlDatabase.NormalizeOptions(options);
        _contextFactory = PostgreSqlDatabase.CreateRuntimeFactory(_options);
        _files = new(root, maxObjectBytes, shared);
    }

    public async ValueTask<ContentHandle> WriteAsync(Stream input, CancellationToken cancellationToken = default)
    {
        await _writers.WaitAsync(cancellationToken);
        try { return await _files.WriteAsync(input, ReserveAsync, cancellationToken); }
        finally { _writers.Release(); }
    }

    async ValueTask IPreparedContentWriter.WritePreparedAsync(PreparedContent[] batch, CancellationToken cancellationToken)
    {
        foreach (var item in batch)
        {
            await _writers.WaitAsync(cancellationToken);
            try { await _files.WritePreparedAsync(item, ReserveAsync, cancellationToken); }
            finally { _writers.Release(); }
        }
    }

    private async Task ReserveAsync(ContentHandle handle, CancellationToken cancellationToken)
    {
        try
        {
            await using var context = CreateContext();
            await using var databaseTransaction = await context.Database.BeginTransactionAsync(cancellationToken);
            await PostgreSqlStateStore.ConfigureTransactionAsync(context, cancellationToken);
            var (connection, transaction) = PostgreSqlDatabase.GetTransaction(context);
            int inserted;
            // The reservation must be conflict-tolerant across hosts.
            await using (var insert = new NpgsqlCommand(
                "INSERT INTO cellbridge_objects VALUES ($1,$2,$1) ON CONFLICT DO NOTHING", connection, transaction))
            {
                insert.Parameters.AddWithValue(handle.Key);
                insert.Parameters.AddWithValue(handle.Length);
                inserted = await insert.ExecuteNonQueryAsync(cancellationToken);
            }
            if (inserted == 0)
            {
                var metadata = await context.Objects.AsNoTracking().SingleOrDefaultAsync(
                    row => row.ObjectKey == handle.Key, cancellationToken);
                if (metadata is null || metadata.Length != handle.Length || metadata.Sha256 != handle.Sha256)
                    throw new StorageCorruptionException("Invalid reserved filesystem object metadata.");
            }
            await context.SaveChangesAsync(cancellationToken);
            await databaseTransaction.CommitAsync(CancellationToken.None);
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { throw; }
        catch (Exception ex) when (PostgreSqlDatabase.IsDatabaseException(ex))
        { throw new StorageUnavailableException("Content reservation failed or its outcome is unknown.", ex); }
    }

    public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default) =>
        _files.OpenReadAsync(handle, cancellationToken);

    ValueTask<Stream> IContentVerificationSource.OpenReadForVerificationAsync(ContentHandle handle, CancellationToken cancellationToken) =>
        ((IContentVerificationSource)_files).OpenReadForVerificationAsync(handle, cancellationToken);

    ValueTask<FileStream> IImmutableFileContentSource.OpenVerifiedFileAsync(ContentHandle handle, CancellationToken cancellationToken) =>
        ((IImmutableFileContentSource)_files).OpenVerifiedFileAsync(handle, cancellationToken);

    private CellBridgeDbContext CreateContext() =>
        _contextFactory?.CreateDbContext() ?? new CellBridgeDbContext(_options);
}
