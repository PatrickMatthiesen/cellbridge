using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.PostgreSql;

/// <summary>Immutable SHA-256 content in bounded database chunks.</summary>
public sealed class PostgreSqlContentStore : IContentStore, IContentBatchReader, IContentBatchWriter, IPreparedContentWriter, IContentBatchStager
{
    internal readonly DocumentContent<CellBridgeDbContext> content;
    internal string DatabaseIdentity { get; }
    public PostgreSqlContentStore(Npgsql.NpgsqlDataSource dataSource, long maxObjectBytes = 512L * 1024 * 1024)
        : this(PostgreSqlDatabase.CreateOptions(dataSource), maxObjectBytes) { }
    public PostgreSqlContentStore(DbContextOptions<CellBridgeDbContext> options, long maxObjectBytes = 512L * 1024 * 1024)
    {
        options = PostgreSqlDatabase.NormalizeOptions(options);
        using var identityContext = new CellBridgeDbContext(options);
        DatabaseIdentity = identityContext.Database.GetConnectionString() ?? "";
        content = new(new PostgreSqlDocumentDatabase(options), maxObjectBytes);
    }
    public bool Durable => content.Durable;
    public bool Shared => content.Shared;
    public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default) => content.WriteAsync(source, cancellationToken);
    public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default) => content.OpenReadAsync(handle, cancellationToken);
    public ValueTask<IReadOnlyDictionary<string, byte[]>> ReadManyAsync(IReadOnlyCollection<ContentHandle> handles,
        CancellationToken cancellationToken = default) => content.ReadManyAsync(handles, cancellationToken);
    ValueTask IContentBatchStager.StageAsync(IReadOnlyCollection<ContentHandle> handles, ContentBatchStaging staging, CancellationToken ct) =>
        content.StageAsync(handles, staging, ct);
    public ValueTask<IReadOnlyList<ContentHandle>> WriteManyAsync(IReadOnlyList<ReadOnlyMemory<byte>> contents,
        CancellationToken cancellationToken = default) => content.WriteManyAsync(contents, cancellationToken);
    async ValueTask IPreparedContentWriter.WritePreparedAsync(PreparedContent[] batch, CancellationToken cancellationToken) =>
        await content.WriteManyAsync(new PreparedContentBatch(batch), cancellationToken);
}
