using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using CellBridge.Tests;

namespace CellBridge.Storage.Tests;

public sealed class DocumentChangeFeedTests
{
    private static readonly CellBridgeActor Owner = TestActor.Value;
    private static readonly CellBridgeActor Reader = new(new("feed:reader", "reader", "Reader"));

    [Fact]
    public async Task LargeBacklogUsesOneBoundedSeekPerPageAndIgnoresHeadGrowth()
    {
        var storage = StorageTestDocuments.Memory();
        var writer = new CellBridgeDocumentService(storage);
        var head = (await writer.CreateAsync("/feed.docx", MinimalDocx.Create(), Owner))!;
        var repository = new FeedRepository(storage.Documents);
        var content = new CountingContent(storage.Content);
        var reader = new CellBridgeDocumentService(new(repository, content));
        var baseline = await reader.ReadDocumentChangesAsync(head.ResourceId, Owner);
        Assert.Empty(baseline.Changes);
        Assert.False(baseline.HasMore);
        Assert.Equal(2, repository.HeadReads);
        Assert.Empty(repository.HistoryQueries);

        for (var revision = 2; revision <= 205; revision++)
            head = await RevisionHistoryTests.Save(writer, head, $"revision {revision}");
        repository.OnHistory = async () => head = await RevisionHistoryTests.Save(writer, head, "concurrent save");

        var first = await reader.ReadDocumentChangesAsync(head.ResourceId, Owner, baseline.Checkpoint);
        var second = await reader.ReadDocumentChangesAsync(head.ResourceId, Owner, first.Checkpoint, 100);
        var third = await reader.ReadDocumentChangesAsync(head.ResourceId, Owner, second.Checkpoint);
        var fourth = await reader.ReadDocumentChangesAsync(head.ResourceId, Owner, third.Checkpoint);
        Assert.True(first.HasMore);
        Assert.True(second.HasMore);
        Assert.True(third.HasMore);
        Assert.False(fourth.HasMore);
        Assert.Equal(new[] { (0, 50, 52UL), (0, 100, 152UL), (0, 50, 202UL), (0, 5, 207UL) }, repository.HistoryQueries);
        Assert.Equal(10, repository.HeadReads);
        var changes = first.Changes.Concat(second.Changes).Concat(third.Changes).Concat(fourth.Changes).ToArray();
        Assert.Equal(Enumerable.Range(2, 205).Select(number => (ulong?)number), changes.Select(change => change.Revision));
        Assert.All(changes, change =>
        {
            Assert.Equal(DocumentChangeKind.Saved, change.Kind);
            Assert.Equal(DateTimeKind.Utc, change.CreatedUtc!.Value.Kind);
        });
        Assert.Equal(206UL, fourth.Checkpoint!.RevisionNumber);
        Assert.Equal(0, content.Reads);
        Assert.Equal(0, content.Writes);
    }

    [Fact]
    public async Task SaveAfterSelectingTheLastRevisionKeepsContinuationOpen()
    {
        var storage = StorageTestDocuments.Memory();
        var writer = new CellBridgeDocumentService(storage);
        var head = (await writer.CreateAsync("/last-page.docx", MinimalDocx.Create(), Owner))!;
        var baseline = await writer.ReadDocumentChangesAsync(head.ResourceId, Owner);
        head = await RevisionHistoryTests.Save(writer, head, "first unread revision");
        var repository = new FeedRepository(storage.Documents)
        {
            OnHistory = async () => head = await RevisionHistoryTests.Save(writer, head, "arrives during the last page"),
        };
        var reader = new CellBridgeDocumentService(new(repository, storage.Content));

        var page = await reader.ReadDocumentChangesAsync(head.ResourceId, Owner, baseline.Checkpoint);
        Assert.True(page.HasMore);
        Assert.Equal(2UL, Assert.Single(page.Changes).Revision);
        var next = await reader.ReadDocumentChangesAsync(head.ResourceId, Owner, page.Checkpoint);
        Assert.Equal(3UL, Assert.Single(next.Changes).Revision);
        Assert.False(next.HasMore);
    }

    [Fact]
    public async Task BaselineAndIdlePollSkipHistoryAndExpiredPresenceEvenAfterNoOpSave()
    {
        var storage = StorageTestDocuments.Memory();
        var writer = new CellBridgeDocumentService(storage);
        var package = MinimalDocx.Create("same content");
        var head = (await writer.CreateAsync("/idle.docx", package, Owner))!;
        await using var savedPackage = await storage.Packages.OpenReadAsync(head.Package);
        var repository = new FeedRepository(storage.Documents) { ReportExpiredPresence = true };
        var reader = new CellBridgeDocumentService(new(repository, storage.Content));
        var baseline = await reader.ReadDocumentChangesAsync(head.ResourceId, Owner);

        Assert.True((await new SharedDocumentLocks(writer).ApplyAsync(head.ResourceId, HostLockOperation.Acquire, "no-op", Owner)).Success);
        var saved = await writer.SaveWholeFileAsync(head.ResourceId, savedPackage, "no-op", Owner, "no-op");
        Assert.Equal(head.LatestRevisionNumber, saved.Revision.RevisionNumber);
        var polled = await reader.ReadDocumentChangesAsync(head.ResourceId, Owner, baseline.Checkpoint);

        Assert.Empty(polled.Changes);
        Assert.Equal(baseline.Checkpoint, polled.Checkpoint);
        Assert.False(polled.HasMore);
        Assert.False(polled.ResetRequired);
        Assert.Empty(repository.HistoryQueries);
        Assert.Equal(4, repository.HeadReads);
    }

    [Fact]
    public async Task GrantAndRenameInvalidationDoesNotAdvanceTheRevisionWhenItFillsThePage()
    {
        var storage = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(storage);
        var head = (await service.CreateAsync("/original.docx", MinimalDocx.Create(), Owner))!;
        head = await SetGrant(storage, head, DocumentAccess.Read);
        var baseline = await service.ReadDocumentChangesAsync(head.ResourceId, Reader);

        head = await service.RenameDocumentAsync(head.ResourceId, "Original.docx", Owner);
        var rename = await service.ReadDocumentChangesAsync(head.ResourceId, Reader, baseline.Checkpoint);
        Assert.Equal(new DocumentChange(DocumentChangeKind.Invalidated, null, null), Assert.Single(rename.Changes));

        head = await SetGrant(storage, head, DocumentAccess.Read | DocumentAccess.Write);
        head = await RevisionHistoryTests.Save(service, head, "saved after grant");
        var grant = await service.ReadDocumentChangesAsync(head.ResourceId, Reader, rename.Checkpoint, 1);
        Assert.Equal(new DocumentChange(DocumentChangeKind.Invalidated, null, null), Assert.Single(grant.Changes));
        Assert.Equal(1UL, grant.Checkpoint!.RevisionNumber);
        Assert.True(grant.HasMore);

        var page = await service.ReadDocumentChangesAsync(head.ResourceId, Reader, grant.Checkpoint, 1);
        Assert.Equal(2UL, Assert.Single(page.Changes).Revision);
        Assert.False(page.HasMore);
    }

    [Fact]
    public async Task RevocationAfterRevisionSelectionDiscardsThePage()
    {
        var storage = StorageTestDocuments.Memory();
        var writer = new CellBridgeDocumentService(storage);
        var head = (await writer.CreateAsync("/revoked.docx", MinimalDocx.Create(), Owner))!;
        head = await SetGrant(storage, head, DocumentAccess.Read);
        var baseline = await writer.ReadDocumentChangesAsync(head.ResourceId, Reader);
        head = await RevisionHistoryTests.Save(writer, head, "private after revoke");
        var repository = new FeedRepository(storage.Documents)
        {
            OnHistory = async () => head = await SetGrant(storage, head, DocumentAccess.None),
        };
        var reader = new CellBridgeDocumentService(new(repository, storage.Content));

        await Assert.ThrowsAsync<UnauthorizedAccessException>(() =>
            reader.ReadDocumentChangesAsync(head.ResourceId, Reader, baseline.Checkpoint).AsTask());
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() =>
            reader.ReadDocumentChangesAsync(head.ResourceId, Reader, baseline.Checkpoint).AsTask());
        Assert.Single(repository.HistoryQueries);
        Assert.Equal(3, repository.HeadReads);
    }

    [Fact]
    public async Task ExternalAuthorityIsRefreshedAfterSelectionAndCheckpointIsScopedToCurrentTenant()
    {
        var storage = StorageTestDocuments.Memory();
        var authority = new ExternalAuthority();
        var writer = new CellBridgeDocumentService(storage, documentAuthorizationProvider: authority);
        var head = (await writer.CreateExternalAsync(Guid.NewGuid(), "/external.docx", MinimalDocx.Create(),
            new("tenant-a", "workspace"), Owner))!;
        var baseline = await writer.ReadDocumentChangesAsync(head.ResourceId, Reader);
        await using var nextPackage = new MemoryStream(MinimalDocx.Create("updated"));
        Assert.True((await new SharedDocumentLocks(writer).ApplyAsync(head.ResourceId, HostLockOperation.Acquire, "save", Owner)).Success);
        await writer.SaveWholeFileAsync(head.ResourceId, nextPackage, "save", Owner, "save");
        var repository = new FeedRepository(storage.Documents)
        {
            OnHistory = () => { authority.Allowed = false; return Task.CompletedTask; },
        };
        var reader = new CellBridgeDocumentService(new(repository, storage.Content), documentAuthorizationProvider: authority);

        await Assert.ThrowsAsync<UnauthorizedAccessException>(() =>
            reader.ReadDocumentChangesAsync(head.ResourceId, Reader, baseline.Checkpoint).AsTask());
        Assert.Single(repository.HistoryQueries);

        authority.Allowed = true;
        head = (await storage.Documents.FindAsync(new DocumentIdentity.Resource(head.ResourceId)))!;
        Assert.True(await writer.BindExternalAuthorizationAsync(head.ResourceId, head.StateVersion,
            head.Security.AuthorizationPolicy, new("tenant-b", "workspace")));
        await Assert.ThrowsAsync<ArgumentException>(() =>
            reader.ReadDocumentChangesAsync(head.ResourceId, Reader, baseline.Checkpoint).AsTask());
        Assert.Single(repository.HistoryQueries);
        Assert.Empty((await reader.ReadDocumentChangesAsync(head.ResourceId, Reader)).Changes);
    }

    [Fact]
    public async Task ResetDetectsPruningDuringSelectionAndRejectsAnOldLifecycle()
    {
        var storage = StorageTestDocuments.Memory(limits: new() { RetainLatestRevisions = 1 });
        var writer = new CellBridgeDocumentService(storage);
        var head = (await writer.CreateAsync("/pruned.docx", MinimalDocx.Create(), Owner))!;
        var baseline = await writer.ReadDocumentChangesAsync(head.ResourceId, Owner);
        head = await RevisionHistoryTests.Save(writer, head, "retained revision");
        var repository = new FeedRepository(storage.Documents)
        {
            OnHistory = async () => head = await RevisionHistoryTests.Save(writer, head, "prunes unread revision"),
        };
        var reader = new CellBridgeDocumentService(new(repository, storage.Content));

        AssertReset(await reader.ReadDocumentChangesAsync(head.ResourceId, Owner, baseline.Checkpoint));
        AssertReset(await reader.ReadDocumentChangesAsync(head.ResourceId, Owner, baseline.Checkpoint));
        var latest = await reader.ReadDocumentChangesAsync(head.ResourceId, Owner);
        AssertReset(await reader.ReadDocumentChangesAsync(head.ResourceId, Owner,
            latest.Checkpoint! with { LifecycleGeneration = head.LifecycleGeneration + 1 }));
        Assert.Single(repository.HistoryQueries);
    }

    private static void AssertReset(DocumentChangePage page)
    {
        Assert.True(page.ResetRequired);
        Assert.False(page.HasMore);
        Assert.Empty(page.Changes);
        Assert.Null(page.Checkpoint);
    }

    private static async Task<DocumentHead> SetGrant(StorageProvider storage, DocumentHead head, DocumentAccess access)
    {
        var grants = access == DocumentAccess.None ? head.Security.Grants.Remove(Reader.Identity.Subject) :
            head.Security.Grants.SetItem(Reader.Identity.Subject, access);
        var changed = await storage.Documents.ExecuteControlAsync(new DocumentControlCommand.SetPermissions(head.ResourceId,
            StorageTestDocuments.Admission(head), head.Security with { Grants = grants }, head.AuthorityGeneration));
        Assert.True(changed.Changed);
        return changed.Current.Head;
    }

    private sealed class ExternalAuthority : IDocumentAuthorizationProvider
    {
        public string PolicyDomain => "test-feed";
        public bool Allowed { get; set; } = true;

        public ValueTask<DocumentAuthorizationDecision> AuthorizeAsync(DocumentAuthorizationRequest request,
            CancellationToken cancellationToken = default)
        {
            var now = DateTimeOffset.UtcNow;
            return ValueTask.FromResult(new DocumentAuthorizationDecision(Allowed, now, now.AddMinutes(1)));
        }
    }

    private sealed class CountingContent(IContentStore inner) : IContentStore
    {
        public int Reads { get; private set; }
        public int Writes { get; private set; }
        public bool Durable => inner.Durable;
        public bool Shared => inner.Shared;

        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default)
        {
            Reads++;
            return inner.OpenReadAsync(handle, cancellationToken);
        }

        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default)
        {
            Writes++;
            return inner.WriteAsync(source, cancellationToken);
        }
    }

    private sealed class FeedRepository(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        public List<(int Offset, int Size, ulong Before)> HistoryQueries { get; } = [];
        public int HeadReads { get; private set; }
        public bool ReportExpiredPresence { get; init; }
        public Func<Task>? OnHistory { get; set; }

        public override async ValueTask<DocumentHead?> FindAsync(DocumentIdentity identity, CancellationToken ct = default)
        {
            Assert.IsType<DocumentIdentity.Resource>(identity);
            HeadReads++;
            var head = await base.FindAsync(identity, ct);
            return ReportExpiredPresence && head is not null ? head with { ActiveEditors = 1, NextEditorExpiryUtc = DateTime.UnixEpoch } : head;
        }

        public override async ValueTask<DocumentRevisionPage?> ReadRevisionsAsync(Guid id, int offset, int limit,
            ulong? beforeRevision = null, CancellationToken ct = default)
        {
            HistoryQueries.Add((offset, limit, Assert.IsType<ulong>(beforeRevision)));
            var page = await base.ReadRevisionsAsync(id, offset, limit, beforeRevision, ct);
            if (OnHistory is { } callback)
            {
                OnHistory = null;
                await callback();
            }
            return page;
        }

        public override ValueTask<DocumentControlRead?> ReadControlAsync(Guid id, CancellationToken ct = default) =>
            throw new InvalidOperationException("The feed must not read control state.");

        public override ValueTask<PartitionRead?> ReadPartitionAsync(Guid id, PartitionReadRequest request, CancellationToken ct = default) =>
            throw new InvalidOperationException("The feed must not read partition state.");

        public override ValueTask<ControlResult> ExecuteControlAsync(DocumentControlCommand command, CancellationToken ct = default) =>
            throw new InvalidOperationException("The feed must not execute a control command.");

        public override ValueTask<PublicationResult> PublishAsync(PreparedDocumentPublication publication, CancellationToken ct = default) =>
            throw new InvalidOperationException("The feed must not publish changes.");
    }
}
