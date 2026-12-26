using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Storage.Tests;

public sealed class SharedDocumentAccessRecheckTests
{
    private static readonly CellBridgeActor Owner = new(new("presence:owner", "owner", "Owner"), CanCreate: true);
    private static readonly CellBridgeActor Peer = new(new("presence:peer", "peer", "Peer"));
    private const DocumentAccess ReadWrite = DocumentAccess.Read | DocumentAccess.Write;

    [Fact]
    public async Task BrowserPresenceReadsOneHeadForTheSenderAndPeersAndObservesRevocationOnTheNextRead()
    {
        var (storage, repository) = CountingStorage();
        var service = new CellBridgeDocumentService(storage);
        var created = Assert.IsType<DocumentHead>(await service.CreateAsync("/presence-read.docx", [], Owner));
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await service.SetRecipientGrantAsync(created.ResourceId,
            created.LifecycleGeneration, created.AuthorityGeneration, Owner, Peer.Identity, ReadWrite));
        var fencedPeer = Peer with
        {
            AccessLimit = new(created.ResourceId, DocumentAccess.Read) { LifecycleGeneration = created.LifecycleGeneration },
        };

        var before = repository.MetadataReads;
        var (head, access) = await service.ReadBrowserPresenceAsync(created.ResourceId, fencedPeer, default);
        Assert.NotNull(access);
        Assert.Equal(DocumentAccess.Read, access(fencedPeer));
        Assert.Equal(ReadWrite, access(Owner));
        Assert.Equal(before + 1, repository.MetadataReads);

        Assert.Equal(DocumentSharingUpdateStatus.Applied, await service.SetRecipientGrantAsync(head.ResourceId,
            head.LifecycleGeneration, head.AuthorityGeneration, Owner, Peer.Identity, DocumentAccess.None));
        before = repository.MetadataReads;
        var (_, afterRevoke) = await service.ReadBrowserPresenceAsync(created.ResourceId, Owner, default);
        Assert.NotNull(afterRevoke);
        Assert.Equal(DocumentAccess.None, afterRevoke(fencedPeer));
        Assert.Equal(before + 1, repository.MetadataReads);
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() =>
            service.ReadBrowserPresenceAsync(created.ResourceId, fencedPeer, default).AsTask());
        Assert.Equal(before + 2, repository.MetadataReads);
    }

    [Fact]
    public async Task RecheckReadsOnceForMultipleActorsAndReselectsGrantsOnTheNextOperation()
    {
        var (storage, repository) = CountingStorage();
        var service = new CellBridgeDocumentService(storage);
        var created = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared-recheck.docx", [], Owner));
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await service.SetRecipientGrantAsync(created.ResourceId,
            created.LifecycleGeneration, created.AuthorityGeneration, Owner, Peer.Identity, ReadWrite));
        var observed = await service.GetDocumentMetadataAsync(created.ResourceId, Owner);
        var limitedPeer = Peer with
        {
            AccessLimit = new(created.ResourceId, DocumentAccess.Read) { LifecycleGeneration = created.LifecycleGeneration },
        };

        var before = repository.MetadataReads;
        var check = await service.PrepareSharedAccessRecheckAsync(observed, default);
        Assert.NotNull(check);
        Assert.Equal(ReadWrite, check(Owner));
        Assert.Equal(ReadWrite, check(Peer));
        Assert.Equal(DocumentAccess.Read, check(limitedPeer));
        Assert.Equal(before + 1, repository.MetadataReads);

        Assert.Equal(DocumentSharingUpdateStatus.Applied, await service.SetRecipientGrantAsync(observed.ResourceId,
            observed.LifecycleGeneration, observed.AuthorityGeneration, Owner, Peer.Identity, DocumentAccess.None));
        before = repository.MetadataReads;
        var afterRevoke = await service.PrepareSharedAccessRecheckAsync(observed, default);
        Assert.NotNull(afterRevoke);
        Assert.Equal(ReadWrite, afterRevoke(Owner));
        Assert.Equal(DocumentAccess.None, afterRevoke(limitedPeer));
        Assert.Equal(before + 1, repository.MetadataReads);

        var wrongGeneration = await service.PrepareSharedAccessRecheckAsync(
            observed with { LifecycleGeneration = observed.LifecycleGeneration + 1 }, default);
        Assert.NotNull(wrongGeneration);
        Assert.Equal(DocumentAccess.None, wrongGeneration(Owner));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task RecheckDefersToIndividualAccessChecksForAsyncAuthoritiesAndLegacyEvaluators(bool useAsyncAuthority)
    {
        var (storage, repository) = CountingStorage();
        var service = useAsyncAuthority
            ? new CellBridgeDocumentService(storage, documentAuthorizationProvider: new ExternalPolicy())
            : new CellBridgeDocumentService(storage, accessEvaluator: new StoredDocumentAccessEvaluator());
        var observed = Assert.IsType<DocumentHead>(useAsyncAuthority
            ? await service.ImportExternalAsync(Guid.NewGuid(), "/shared-recheck.docx", [], new("tenant", "workspace"),
                Owner.Identity, Owner)
            : await service.CreateAsync("/shared-recheck.docx", [], Owner));

        var before = repository.MetadataReads;
        Assert.Null(await service.PrepareSharedAccessRecheckAsync(observed, default));
        Assert.Equal(before, repository.MetadataReads);

        var (_, snapshotAccess) = await service.ReadBrowserPresenceAsync(observed.ResourceId, Owner, default);
        Assert.Null(snapshotAccess);
        Assert.Equal(before + 2, repository.MetadataReads);
    }

    private static (StorageProvider Storage, CountingRepository Repository) CountingStorage()
    {
        var memory = StorageTestDocuments.Memory();
        var repository = new CountingRepository(memory.Documents);
        return (new StorageProvider(repository, memory.Content, memory.Limits), repository);
    }

    private sealed class CountingRepository(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        public int MetadataReads { get; private set; }

        public override ValueTask<DocumentHead?> FindAsync(DocumentIdentity identity, CancellationToken ct = default)
        {
            MetadataReads++;
            return Inner.FindAsync(identity, ct);
        }
    }

    private sealed class ExternalPolicy : IDocumentAuthorizationProvider
    {
        public string PolicyDomain => "tests:presence";

        public ValueTask<DocumentAuthorizationDecision> AuthorizeAsync(DocumentAuthorizationRequest request,
            CancellationToken cancellationToken = default) => ValueTask.FromResult(new DocumentAuthorizationDecision(true));
    }
}
