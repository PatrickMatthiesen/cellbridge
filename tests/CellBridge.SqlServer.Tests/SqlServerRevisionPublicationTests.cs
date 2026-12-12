using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using CellBridge.Tests;

namespace CellBridge.SqlServer.Tests;

[Collection("SQL Server")]
public sealed class SqlServerRevisionPublicationTests(SqlServerFixture fixture)
{
    [Fact]
    public async Task PublicationChecksRevisionLockAndAuthorityBeforeWritingAReceipt()
    {
        var database = await SqlServerDocuments.CreateAsync(fixture);
        var provider = database.Provider();
        var repository = provider.Documents;
        var service = new CellBridgeDocumentService(provider);
        var actor = SqlServerDocuments.Actor;
        var initial = Assert.IsType<DocumentHead>(await service.CreateAsync("/revision-fence.docx", MinimalDocx.Create(), actor));
        var graph = new GraphFixture([1], blob: true);
        var metadata = new FsshttpbCellRequest
        {
            DataElementPackage = new(),
            SubRequests = { new(RequestTypes.PutChanges) { RequestId = 1, Data = new PutChangesSubRequestData { StorageIndex = graph.Index } } },
        };
        metadata.DataElementPackage.DataElements.AddRange(graph.Elements);
        var saved = await service.ExecuteAsync(initial.ResourceId, DocumentPartitionKind.Metadata, metadata,
            new Dictionary<string, string>(), actor);
        Assert.False(Assert.Single(saved.Response.SubResponses).Status);
        Assert.Equal(initial.Package.Root, saved.State.Package.Root);
        Assert.Equal(initial.ContentVersion, saved.State.ContentVersion);
        Assert.Equal(initial.LatestRevisionNumber + 1, saved.State.LatestRevisionNumber);

        var locks = new SharedDocumentLocks(service);
        Assert.True((await locks.ApplyAsync(initial.ResourceId, HostLockOperation.Acquire, "host", actor)).Success);
        var current = Assert.IsType<DocumentControlRead>(await repository.ReadControlAsync(initial.ResourceId));
        var head = current.Head;
        var ready = new PreparedDocumentPublication(head.ResourceId, SqlServerDocuments.Admit(head),
            new(head.LifecycleGeneration, head.AuthorityGeneration, current.Coordination.Generation, head.StateVersion, head.ContentVersion, [])
            { ExpectedRevisionNumber = head.LatestRevisionNumber },
            new(new(head.LifecycleGeneration, SaveOperationFamily.WholeFile, 0, "revision-fence"), "test-receipt-digest",
                actor.Identity.Subject, head.ContentVersion, head.LatestRevisionNumber, null, null), []) { HostLockToken = "host" };
        var before = await SnapshotAsync();

        await RejectAsync(ready with { Fence = ready.Fence with { ExpectedRevisionNumber = initial.LatestRevisionNumber } }, "CoherencyFailure");
        await RejectAsync(ready with { HostLockToken = "other" }, "InvalidCoauthSession");
        Assert.Equal(before, await SnapshotAsync());

        var accepted = await repository.PublishAsync(ready);
        Assert.Equal(PublicationStatus.Accepted, accepted.Status);
        Assert.Equal(head.Counters.WholeFileSaveReceipts + 1, accepted.Current.Counters.WholeFileSaveReceipts);
        Assert.Equal(ready.Receipt, (await repository.ReadReceiptAsync(initial.ResourceId, ready.Receipt.Operation))?.Receipt);
        Assert.Equal(head.Package, accepted.Current.Package);

        var permissions = new DocumentControlCommand.SetPermissions(initial.ResourceId, SqlServerDocuments.Admit(accepted.Current),
            accepted.Current.Security with { Owner = "replacement-owner" }, accepted.Current.AuthorityGeneration);
        Assert.True((await repository.ExecuteControlAsync(permissions)).Changed);
        var afterRevocation = await SnapshotAsync();
        await RejectAsync(ready, "FileUnauthorizedAccess");
        Assert.Equal(afterRevocation, await SnapshotAsync());

        async Task<string> SnapshotAsync() => SqlServerDocuments.SnapshotJson(await repository.ExportDocumentAsync(initial.ResourceId));

        async Task RejectAsync(PreparedDocumentPublication publication, string errorCode)
        {
            var result = await repository.PublishAsync(publication);
            Assert.Equal(PublicationStatus.ProtocolError, result.Status);
            Assert.Equal(errorCode, result.ErrorCode);
            Assert.Null(result.Receipt);
        }
    }
}
