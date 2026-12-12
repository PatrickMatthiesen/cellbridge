using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;
using CellBridge.TestFixtures;
using CellBridge.Tests;

namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
public sealed class PostgreSqlRevisionPublicationTests
{
    [PostgreSqlFact]
    public Task PublicationChecksRevisionLockAndAuthorityBeforeWritingAReceipt() =>
        RepositoryTestDatabase.WithDatabase(new(), async source =>
        {
            var content = new PostgreSqlContentStore(source);
            var provider = new StorageProvider(new PostgreSqlStateStore(source, validationContent: content), content);
            var repository = provider.Documents;
            var service = new CellBridgeDocumentService(provider);
            var actor = TestActor.Value;
            var initial = Assert.IsType<DocumentHead>(await service.CreateAsync("/revision-fence.docx", MinimalDocx.Create(), actor));
            var metadata = StorageTestDocuments.MetadataRequest(new GraphFixture([1], blob: true));
            var saved = await service.ExecuteAsync(initial.ResourceId, DocumentPartitionKind.Metadata, metadata,
                new Dictionary<string, string>(), actor);
            Assert.False(Assert.Single(saved.Response.SubResponses).Status);
            Assert.Equal(initial.Package.Root, saved.State.Package.Root);
            Assert.Equal(initial.ContentVersion, saved.State.ContentVersion);
            Assert.Equal(initial.LatestRevisionNumber + 1, saved.State.LatestRevisionNumber);

            var locks = new SharedDocumentLocks(service);
            Assert.True((await locks.ApplyAsync(initial.ResourceId, HostLockOperation.Acquire, "host", actor)).Success);
            var current = Assert.IsType<DocumentControlRead>(await repository.ReadControlAsync(initial.ResourceId));
            var receipt = RepositoryTestPublications.Receipt(current, actor, "host");
            var ready = receipt with { Fence = receipt.Fence with { ExpectedRevisionNumber = current.Head.LatestRevisionNumber } };
            var before = await SnapshotAsync();

            await RejectAsync(ready with { Fence = ready.Fence with { ExpectedRevisionNumber = initial.LatestRevisionNumber } }, "CoherencyFailure");
            await RejectAsync(ready with { HostLockToken = "other" }, "InvalidCoauthSession");
            Assert.Equal(before, await SnapshotAsync());

            var accepted = await repository.PublishAsync(ready);
            Assert.Equal(PublicationStatus.Accepted, accepted.Status);
            Assert.Equal(current.Head.Counters.WholeFileSaveReceipts + 1, accepted.Current.Counters.WholeFileSaveReceipts);
            Assert.Equal(ready.Receipt, (await repository.ReadReceiptAsync(initial.ResourceId, ready.Receipt.Operation))?.Receipt);
            Assert.Equal(current.Head.Package, accepted.Current.Package);

            var permissions = new DocumentControlCommand.SetPermissions(initial.ResourceId, StorageTestDocuments.Admission(accepted.Current),
                accepted.Current.Security with { Owner = "replacement-owner" }, accepted.Current.AuthorityGeneration);
            Assert.True((await repository.ExecuteControlAsync(permissions)).Changed);
            var afterRevocation = await SnapshotAsync();
            await RejectAsync(ready, "FileUnauthorizedAccess");
            Assert.Equal(afterRevocation, await SnapshotAsync());

            async Task<string> SnapshotAsync() => PortabilityTests.CanonicalSnapshots(
                [Assert.IsType<NormalizedDocumentSnapshot>(await repository.ExportDocumentAsync(initial.ResourceId))]);

            async Task RejectAsync(PreparedDocumentPublication publication, string errorCode)
            {
                var result = await repository.PublishAsync(publication);
                Assert.Equal(PublicationStatus.ProtocolError, result.Status);
                Assert.Equal(errorCode, result.ErrorCode);
                Assert.Null(result.Receipt);
            }
        });
}
