using CellBridge.Storage.Abstractions;
using CellBridge.Storage.Tests;

namespace CellBridge.WebDemo.Tests;

internal sealed class MetadataReadRepository(IDocumentRepository inner) : RepositoryTestProxy(inner)
{
    private Func<Task>? _afterNextRead;
    private int _metadataReads;
    private int _packageReads;

    public int MetadataReads => Volatile.Read(ref _metadataReads);
    public int PackageReads => Volatile.Read(ref _packageReads);

    public override ValueTask<PartitionRead?> ReadPartitionAsync(Guid id, PartitionReadRequest request,
        CancellationToken ct = default)
    {
        if (request is { PartitionKind: 0, IncludeBindings: true, StorageIndex: not null })
            Interlocked.Increment(ref _packageReads);
        return base.ReadPartitionAsync(id, request, ct);
    }

    public void AfterNextRead(Func<Task> action) => Interlocked.Exchange(ref _afterNextRead, action);

    public override async ValueTask<DocumentHead?> FindAsync(DocumentIdentity identity, CancellationToken ct = default)
    {
        Interlocked.Increment(ref _metadataReads);
        var afterRead = Interlocked.Exchange(ref _afterNextRead, null);
        var head = await Inner.FindAsync(identity, ct);
        if (afterRead is not null) await afterRead();
        return head;
    }
}
