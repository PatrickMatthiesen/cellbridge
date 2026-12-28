using System.Data.Common;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.SqlServer;
using CellBridge.TestFixtures;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;

namespace CellBridge.SqlServer.Tests;

[Collection("SQL Server")]
public sealed class SqlServerLifecycleRecoveryTests(SqlServerFixture fixture)
{
    [Fact]
    public async Task RenameDeletionRecreationAndPermanentExactPathReservations()
    {
        var database=await SqlServerDocuments.CreateAsync(fixture);
        var provider=database.Provider(); var service=new CellBridgeDocumentService(provider); var store=provider.Documents;
        var original=(await service.CreateAsync("/rename.docx",MinimalDocx.Create(),SqlServerDocuments.Actor))!;
        var other=(await service.CreateAsync("/other.docx",MinimalDocx.Create(),SqlServerDocuments.Actor))!;
        const string renamed="/漢字/e\u0301.docx";
        var moved=await SqlServerDocuments.RenameAsync(store,original,renamed);
        Assert.True(moved.Changed); var current=moved.Current;
        Assert.Null(await store.FindAsync(new DocumentIdentity.Path(original.PathKey)));
        Assert.Null(await store.FindAsync(new DocumentIdentity.Path(current.PathKey+" ")));
        Assert.Null(await store.FindAsync(new DocumentIdentity.Resource(Guid.NewGuid())));
        Assert.Equal(current.ResourceId,(await store.FindAsync(new DocumentIdentity.Path(current.PathKey)))!.ResourceId);
        Assert.Null(await service.CreateAsync(original.Path,MinimalDocx.Create(),SqlServerDocuments.Actor));
        Assert.False((await SqlServerDocuments.RenameAsync(store,current,other.Path)).Changed);
        Assert.False((await store.ChangeLifecycleAsync(new DocumentLifecycleCommand.Delete(current.ResourceId,current.LifecycleGeneration,current.StateVersion+1))).Applied);
        var retired=await SqlServerDocuments.DeleteAsync(store,current.ResourceId);
        Assert.True((await store.ChangeLifecycleAsync(new DocumentLifecycleCommand.Delete(current.ResourceId,current.LifecycleGeneration,current.StateVersion))).Applied);
        Assert.Null(await store.FindAsync(new DocumentIdentity.Resource(current.ResourceId)));
        var replacement=await SqlServerDocuments.ReplacementAsync(provider,retired);
        var recreate=new DocumentLifecycleCommand.Recreate(retired.ResourceId,retired.LifecycleGeneration,retired.StateVersion,replacement);
        Assert.True((await store.ChangeLifecycleAsync(recreate)).Applied);
        Assert.True((await store.ChangeLifecycleAsync(recreate)).Applied);
        Assert.False((await store.ChangeLifecycleAsync(recreate with { Replacement=await SqlServerDocuments.ReplacementAsync(provider,retired) })).Applied);
        Assert.Equal(replacement.Head.ResourceId,(await store.FindAsync(new DocumentIdentity.Path(retired.PathKey)))!.ResourceId);
        Assert.Equal(replacement.Head.ResourceId,(await store.FindAsync(new DocumentIdentity.Resource(retired.ResourceId,true)))!.ReplacedBy);
        Assert.False((await SqlServerDocuments.RenameAsync(store,(await store.FindAsync(new DocumentIdentity.Resource(replacement.Head.ResourceId)))!,original.Path)).Changed);
        await database.AssertInventoryAsync();
    }

    [Fact]
    public async Task HistoryLimitAndFailedPublicationKeepEveryNormalizedIndex()
    {
        var database=await SqlServerDocuments.CreateAsync(fixture,new() { MaxHistoryRevisions=3 });
        var provider=database.Provider(); var service=new CellBridgeDocumentService(provider);
        var state=(await service.CreateAsync("/limits.docx",MinimalDocx.Create(),SqlServerDocuments.Actor))!;
        for(var i=0;i<2;i++) state=await SqlServerDocuments.SaveAsync(provider,state,"revision "+i);
        Assert.Equal(3,(await provider.Documents.ReadRevisionsAsync(state.ResourceId,0,100))!.Revisions.Length);
        var before=SqlServerDocuments.SnapshotJson(await provider.Documents.CaptureRecoveryAsync());
        await SqlServerDocuments.RejectSaveAsync(provider,state,"rejected fourth revision");
        Assert.Equal(before,SqlServerDocuments.SnapshotJson(await provider.Documents.CaptureRecoveryAsync()));
        var bounded=database with { Limits=database.Limits with { MaxGraphElements=state.Counters.GraphElements } };
        await SqlServerDocuments.RejectSaveAsync(bounded.Provider(),state,"rejected graph growth");
        Assert.Equal(before,SqlServerDocuments.SnapshotJson(await provider.Documents.CaptureRecoveryAsync()));
        await database.AssertInventoryAsync();
    }

    [Fact]
    public async Task RevisionRetentionPreservesReceiptResultsAndPendingDeliveriesAcrossReopenAndRecovery()
    {
        var limits = new StorageLimits { RetainLatestRevisions = 2, MaxHistoryRevisions = 5 };
        var database = await SqlServerDocuments.CreateAsync(fixture, limits);
        var provider = database.Provider();
        var service = new CellBridgeDocumentService(provider);
        var actor = SqlServerDocuments.Actor;
        var initial = (await service.CreateAsync("/retention.docx", MinimalDocx.Create(), actor))!;
        var id = initial.ResourceId;
        var locks = new SharedDocumentLocks(service);
        const string hostToken = "retention-host";
        var replacement = MinimalDocx.Create("whole-file revision");
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, hostToken, actor)).Success);
        using var input = new MemoryStream(replacement);
        var wholeFile = await service.SaveWholeFileAsync(id, input, "whole-file", actor, hostToken);
        Assert.False(wholeFile.IsReplay);
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Release, hostToken, actor)).Success);
        var restore = await service.RestoreRevisionAsync(id, 1, 2, "restore", actor);
        Assert.False(restore.IsReplay);

        var head = (await provider.Documents.FindAsync(new DocumentIdentity.Resource(id)))!;
        head = await SqlServerDocuments.SaveAsync(provider, head, "first ordinary revision");
        head = await SqlServerDocuments.SaveAsync(provider, head, "second ordinary revision");
        var unboundHistory = (await provider.Documents.ReadRevisionsAsync(id, 0, 100))!;
        Assert.Equal(new ulong[] { 5, 4, 3, 2 }, unboundHistory.Revisions.Select(revision => revision.RevisionNumber));
        Assert.True((await provider.Documents.UpdateDeliveryAsync(new DocumentDeliveryCommand.Bind(id,
            head.LifecycleGeneration, head.StateVersion, new(Guid.NewGuid(), "destination", "remote-0", 1)))).Applied);
        head = (await provider.Documents.FindAsync(new DocumentIdentity.Resource(id)))!;
        var pendingBytes = MinimalDocx.Create("oldest pending delivery");
        head = await SqlServerDocuments.SaveAsync(provider, head, pendingBytes);
        var commands = new RevisionPruningCommands();
        head = await SqlServerDocuments.SaveAsync(database.Provider(commands), head, "second pending delivery");
        var keys = Assert.Single(commands.Selects, sql => sql.Contains("retention: revision keys", StringComparison.Ordinal));
        Assert.Contains(".[RevisionNumber],", keys);
        Assert.Contains(".[PackageDigest]", keys);
        Assert.DoesNotContain("[PackageIdentityHash]", keys);
        var full = Assert.Single(commands.Selects, sql => sql.Contains(".[Json]", StringComparison.Ordinal));
        Assert.Contains("retention: expired revisions", full);
        Assert.Matches(@"\.\[RevisionNumber\]\s*(?:=|IN)", full);
        head = await SqlServerDocuments.SaveAsync(provider, head, "latest pending delivery");

        var reopened = database.Provider();
        var page = (await reopened.Documents.ReadRevisionsAsync(id, 0, 100))!;
        Assert.Equal(new ulong[] { 8, 7, 6, 3, 2 }, page.Revisions.Select(revision => revision.RevisionNumber));
        Assert.Equal(8UL, page.Current.LatestRevisionNumber);
        Assert.Equal(head.Counters, page.Current.Counters);
        Assert.Equal(5, page.Current.Counters.Revisions);
        Assert.Equal(5, page.Current.Counters.SaveReceipts);
        Assert.Equal(1, page.Current.Counters.WholeFileSaveReceipts);
        Assert.Equal(1, page.Current.Counters.RestoreReceipts);
        Assert.Equal(3, page.Current.Counters.PendingDeliveries);
        Assert.Null((await reopened.Documents.ReadRevisionAsync(id, 1))!.Revision);

        var reopenedService = new CellBridgeDocumentService(reopened);
        using var replayInput = new MemoryStream(replacement);
        var wholeFileReplay = await reopenedService.SaveWholeFileAsync(id, replayInput, "whole-file", actor, hostToken);
        Assert.True(wholeFileReplay.IsReplay);
        Assert.Equal(wholeFile.Revision.Package, wholeFileReplay.Revision.Package);
        var restoreReplay = await reopenedService.RestoreRevisionAsync(id, 1, 2, "restore", actor);
        Assert.True(restoreReplay.IsReplay);
        Assert.Equal(restore.Revision.Package, restoreReplay.Revision.Package);

        var recovery = await reopened.Documents.CaptureRecoveryAsync();
        var snapshot = Assert.Single(recovery.Snapshots);
        Assert.Equal(new ulong[] { 2, 3, 6, 7, 8 }, snapshot.ApplicationRevisions.Select(revision => revision.RevisionNumber));
        Assert.Equal(new ulong[] { 6, 7, 8 }, snapshot.Deliveries.Select(delivery => delivery.Package.RevisionNumber));
        AssertPackageIndexes(snapshot);
        Assert.Equal(NormalizedDocumentRecovery.StoredBytes(snapshot), head.Counters.StoredBytes);
        var rejected = await SqlServerDocuments.RejectSaveAsync(reopened, head, "next pending delivery");
        Assert.Contains("history revisions", Assert.Single(rejected.Response.SubResponses).Error!.ErrorMessage);
        Assert.Equal(SqlServerDocuments.SnapshotJson(recovery),
            SqlServerDocuments.SnapshotJson(await reopened.Documents.CaptureRecoveryAsync()));

        var target = await SqlServerDocuments.CreateAsync(fixture, limits);
        var destination = target.Provider();
        await SqlServerNamespaceTests.CopyContent(reopened, destination, recovery);
        var receipt = new RecoveryReceipt(Guid.NewGuid(), new string('a', 64), 1, 1);
        Assert.Equal(receipt, await destination.Documents.ImportRecoveryAsync(recovery, receipt));
        var recoveredPage = (await destination.Documents.ReadRevisionsAsync(id, 0, 100))!;
        Assert.Equal(page.Revisions.Select(revision => revision.Package), recoveredPage.Revisions.Select(revision => revision.Package));
        Assert.Equal(head.Counters, recoveredPage.Current.Counters);
        var pending = (await destination.Documents.ReadNextDeliveryAsync(id))!;
        Assert.Equal(6UL, pending.Revision.Package.RevisionNumber);
        Assert.Equal(pendingBytes, await SqlServerDocuments.PackageAsync(destination, pending.Revision.Package));

        var completed = await destination.Documents.UpdateDeliveryAsync(new DocumentDeliveryCommand.Complete(id, pending, "remote-1"));
        Assert.True(completed.Applied);
        head = await SqlServerDocuments.SaveAsync(destination, completed.Current!, "next pending delivery");
        var drained = Assert.Single((await destination.Documents.CaptureRecoveryAsync()).Snapshots);
        Assert.Equal(new ulong[] { 2, 3, 7, 8, 9 }, drained.ApplicationRevisions.Select(revision => revision.RevisionNumber));
        AssertPackageIndexes(drained);
        Assert.Equal(NormalizedDocumentRecovery.StoredBytes(drained), head.Counters.StoredBytes);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task RevisionRetentionRejectsInvalidOrMismatchedProjectedDigests(bool invalid)
    {
        var database = await SqlServerDocuments.CreateAsync(fixture, new() { RetainLatestRevisions = 2 });
        var provider = database.Provider();
        var service = new CellBridgeDocumentService(provider);
        var actor = SqlServerDocuments.Actor;
        var initial = (await service.CreateAsync("/retention-digest.docx", MinimalDocx.Create(), actor))!;
        var head = await SqlServerDocuments.SaveAsync(provider, initial, "revision two");
        var proposal = await SqlServerDocuments.ProposalAsync(provider, head, MinimalDocx.Create("revision three"));
        var id = head.ResourceId;
        var digest = invalid ? new string('A', 64) : head.Package.PackageDigest;
        await using var admin = new SqlServerDocumentDbContext(database.Options(admin: true));
        FormattableString damage = $"""
            UPDATE cellbridge_documents.repository_revisions SET PackageDigest = {digest} WHERE RevisionNumber = 1
            """;
        var rejected = await Assert.ThrowsAsync<SqlException>(() => admin.Database.ExecuteSqlAsync(damage));
        Assert.Equal(547, rejected.Number);
        await admin.Database.ExecuteSqlRawAsync("""
            ALTER TABLE cellbridge_documents.repository_revisions NOCHECK CONSTRAINT CK_repository_revisions_projection
            """);
        Assert.Equal(1, await admin.Database.ExecuteSqlAsync(damage));

        await Assert.ThrowsAsync<StorageUnavailableException>(() => provider.Documents.CheckHealthAsync().AsTask());
        await Assert.ThrowsAsync<StorageCorruptionException>(() => provider.Documents.ReadRevisionAsync(id, 1).AsTask());
        await Assert.ThrowsAsync<StorageCorruptionException>(() => provider.Documents.ReadRevisionsAsync(id, 0, 10).AsTask());
        await Assert.ThrowsAsync<StorageCorruptionException>(() => provider.Documents.ExportDocumentAsync(id).AsTask());
        await Assert.ThrowsAsync<StorageCorruptionException>(() => service.ExecuteAsync(id, DocumentPartitionKind.FileContents, proposal,
            new Dictionary<string, string>(), actor).AsTask());

        Assert.Equal(2UL, (await provider.Documents.FindAsync(new DocumentIdentity.Resource(id)))!.LatestRevisionNumber);
        Assert.NotNull(await provider.Documents.ReadPackageIndexAsync(id, initial.LifecycleGeneration, initial.Package.PackageDigest));
    }

    [Fact]
    public async Task RevisionRetentionRejectsAChangedDeliveryContentVersionWithTheSameDigest()
    {
        var database = await SqlServerDocuments.CreateAsync(fixture, new() { RetainLatestRevisions = 3 });
        var provider = database.Provider();
        var service = new CellBridgeDocumentService(provider);
        var actor = SqlServerDocuments.Actor;
        var initial = (await service.CreateAsync("/retention-delivery.docx", MinimalDocx.Create(), actor))!;
        var id = initial.ResourceId;
        var bound = await provider.Documents.UpdateDeliveryAsync(new DocumentDeliveryCommand.Bind(id,
            initial.LifecycleGeneration, initial.StateVersion, new(Guid.NewGuid(), "destination", "remote-0", 1)));
        Assert.True(bound.Applied);
        var second = await SqlServerDocuments.SaveAsync(provider, bound.Current!, "revision two");
        var third = await SqlServerDocuments.SaveAsync(provider, second, "revision three");
        var proposal = await SqlServerDocuments.ProposalAsync(provider, third, MinimalDocx.Create("revision four"));
        await using var admin = new SqlServerDocumentDbContext(database.Options(admin: true));
        Assert.Equal(1, await admin.Database.ExecuteSqlRawAsync("""
            UPDATE cellbridge_documents.repository_deliveries
            SET Json = CONVERT(varbinary(max),
                CONVERT(varchar(max), JSON_MODIFY(CONVERT(varchar(max), Json), '$.ContentVersion', 1)))
            WHERE Sequence = 1
            """));

        var error = await Assert.ThrowsAsync<StorageCorruptionException>(() => service.ExecuteAsync(id, DocumentPartitionKind.FileContents,
            proposal, new Dictionary<string, string>(), actor).AsTask());
        Assert.Contains("outbox", error.Message);
        Assert.Equal(3UL, (await provider.Documents.FindAsync(new DocumentIdentity.Resource(id)))!.LatestRevisionNumber);
        Assert.NotNull((await provider.Documents.ReadRevisionAsync(id, 1))!.Revision);
        Assert.NotNull(await provider.Documents.ReadPackageIndexAsync(id, initial.LifecycleGeneration, initial.Package.PackageDigest));
    }

    [Fact]
    public async Task RevisionRetentionRollsBackPruningWhenPublicationCommitFails()
    {
        var database = await SqlServerDocuments.CreateAsync(fixture, new() { RetainLatestRevisions = 1, MaxHistoryRevisions = 1 });
        var provider = database.Provider();
        var actor = SqlServerDocuments.Actor;
        var initial = (await new CellBridgeDocumentService(provider).CreateAsync("/retention-rollback.docx", MinimalDocx.Create(), actor))!;
        var id = initial.ResourceId;
        var bytes = MinimalDocx.Create("retained after retry");
        var proposal = await SqlServerDocuments.ProposalAsync(provider, initial, bytes);
        var before = SqlServerDocuments.SnapshotJson(await provider.Documents.CaptureRecoveryAsync());

        var fault = new FailRetainedPublicationCommit(initial.Package.PackageDigest);
        var failingService = new CellBridgeDocumentService(database.Provider(fault));
        var attributes = new Dictionary<string, string>();
        await Assert.ThrowsAsync<StorageUnavailableException>(() => failingService.ExecuteAsync(id, DocumentPartitionKind.FileContents,
            proposal, attributes, actor).AsTask());
        Assert.True(fault.OldRevisionWasDeleted);
        Assert.True(fault.OldIndexWasDeleted);

        var reopened = database.Provider();
        Assert.Equal(before, SqlServerDocuments.SnapshotJson(await reopened.Documents.CaptureRecoveryAsync()));
        var saved = await new CellBridgeDocumentService(reopened).ExecuteAsync(id, DocumentPartitionKind.FileContents, proposal, attributes, actor);
        Assert.False(Assert.Single(saved.Response.SubResponses).Status);
        Assert.False(Assert.Single(saved.AcceptedSaves).IsReplay);
        var page = (await reopened.Documents.ReadRevisionsAsync(id, 0, 100))!;
        Assert.Equal(2UL, Assert.Single(page.Revisions).RevisionNumber);
        Assert.Equal(1, page.Current.Counters.Revisions);
        Assert.Equal(1, page.Current.Counters.SaveReceipts);
        Assert.Equal(bytes, await SqlServerDocuments.PackageAsync(reopened, page.Current.Package));
        var snapshot = Assert.Single((await reopened.Documents.CaptureRecoveryAsync()).Snapshots);
        AssertPackageIndexes(snapshot);
        Assert.Equal(NormalizedDocumentRecovery.StoredBytes(snapshot), page.Current.Counters.StoredBytes);
        await database.AssertInventoryAsync();
    }

    [Fact]
    public async Task IndependentHostsCreateDocumentsAndDurabilityConfigurationIsExplicit()
    {
        var database=await SqlServerDocuments.CreateAsync(fixture); var providers=new[] {database.Provider(),database.Provider()};
        var created=await Task.WhenAll(Enumerable.Range(0,6).Select(async i=>await new CellBridgeDocumentService(providers[i%2])
            .CreateAsync("/independent-"+i+".docx",MinimalDocx.Create(),SqlServerDocuments.Actor)));
        Assert.All(created,Assert.NotNull);
        Assert.Equal(6,(await providers[0].Documents.ListAsync(0,100)).Count);
        await database.AssertInventoryAsync();
        await using var admin=new SqlServerDocumentDbContext(database.Options(admin:true));
        await admin.Database.ExecuteSqlRawAsync("ALTER DATABASE CURRENT SET DELAYED_DURABILITY=FORCED");
        try { await Assert.ThrowsAsync<StorageUnavailableException>(()=>providers[0].Documents.CheckHealthAsync().AsTask()); }
        finally { await admin.Database.ExecuteSqlRawAsync("ALTER DATABASE CURRENT SET DELAYED_DURABILITY=DISABLED"); }
        await providers[0].Documents.CheckHealthAsync();
    }

    [Fact]
    public async Task RecoveryPublishesNormalizedRecordsAndReceiptAtomicallyAndReplays()
    {
        var source=await SqlServerDocuments.CreateAsync(fixture); var original=source.Provider();
        var state=(await new CellBridgeDocumentService(original).CreateAsync("/recover.docx",MinimalDocx.Create(),SqlServerDocuments.Actor))!;
        state=await SqlServerDocuments.SaveAsync(original,state,"saved source");
        var snapshot=await original.Documents.CaptureRecoveryAsync();
        var target=await SqlServerDocuments.CreateAsync(fixture); var destination=target.Provider();
        await SqlServerNamespaceTests.CopyContent(original,destination,snapshot);
        var receipt=new RecoveryReceipt(Guid.NewGuid(),new string('a',64),snapshot.Heads.Length,snapshot.Snapshots.Length);
        await Assert.ThrowsAnyAsync<Exception>(()=>target.Provider(new FailPublication()).Documents.ImportRecoveryAsync(snapshot,receipt).AsTask());
        Assert.Empty(await destination.Documents.ListAsync(0,100));
        Assert.Null(await destination.Documents.FindRecoveryReceiptAsync(receipt.OperationId));
        var recovered=destination.Documents;
        Assert.Equal(receipt,await recovered.ImportRecoveryAsync(snapshot,receipt));
        Assert.Equal(receipt,await target.Provider().Documents.ImportRecoveryAsync(snapshot,receipt));
        await Assert.ThrowsAsync<RecoveryConflictException>(()=>recovered.ImportRecoveryAsync(snapshot,receipt with {Fingerprint=new string('b',64)}).AsTask());
        var current=(await recovered.FindAsync(new DocumentIdentity.Resource(state.ResourceId)))!;
        Assert.Equal(JsonSerializer.Serialize(state),JsonSerializer.Serialize(current));
        Assert.Equal(await SqlServerDocuments.PackageAsync(original,state.Package),await SqlServerDocuments.PackageAsync(destination,current.Package));
        Assert.Equal(state.Counters.Revisions,(await recovered.ReadRevisionsAsync(state.ResourceId,0,100))!.Revisions.Length);
        Assert.Single((await recovered.CaptureRecoveryAsync()).Receipts);
        await Assert.ThrowsAsync<RecoveryConflictException>(()=>recovered.ImportRecoveryAsync(snapshot,receipt with {OperationId=Guid.NewGuid()}).AsTask());
        await target.AssertInventoryAsync();
    }

    private static void AssertPackageIndexes(NormalizedDocumentSnapshot snapshot) =>
        Assert.Equal(snapshot.ApplicationRevisions.Select(revision => revision.Package.PackageDigest).Distinct().Order(StringComparer.Ordinal),
            snapshot.PackageIndexes.Select(index => index.PackageDigest).Order(StringComparer.Ordinal));

    private sealed class RevisionPruningCommands : DbCommandInterceptor
    {
        public List<string> Selects { get; } = [];

        public override ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command,
            CommandEventData eventData, InterceptionResult<DbDataReader> result, CancellationToken cancellationToken = default)
        {
            if (command.CommandText.StartsWith("-- CellBridge revision retention:", StringComparison.Ordinal))
                Selects.Add(command.CommandText);
            return ValueTask.FromResult(result);
        }
    }

    private sealed class FailRetainedPublicationCommit(string expiredDigest) : DbTransactionInterceptor
    {
        public bool OldRevisionWasDeleted { get; private set; }
        public bool OldIndexWasDeleted { get; private set; }

        public override async ValueTask<InterceptionResult> TransactionCommittingAsync(DbTransaction transaction,
            TransactionEventData eventData, InterceptionResult result, CancellationToken cancellationToken = default)
        {
            if (!eventData.Context!.ChangeTracker.Entries().Any(entry => entry.Metadata.GetTableName() == "repository_receipts"))
                return result;

            await using var command = transaction.Connection!.CreateCommand();
            command.Transaction = transaction;
            command.CommandText = "SELECT COUNT(*) FROM cellbridge_documents.repository_revisions WHERE RevisionNumber = 1";
            OldRevisionWasDeleted = Equals(0, await command.ExecuteScalarAsync(cancellationToken));
            command.CommandText = "SELECT COUNT(*) FROM cellbridge_documents.repository_package_indexes WHERE PackageDigest = @digest";
            var digest = command.CreateParameter();
            digest.ParameterName = "@digest";
            digest.Value = expiredDigest;
            command.Parameters.Add(digest);
            OldIndexWasDeleted = Equals(0, await command.ExecuteScalarAsync(cancellationToken));
            throw new IOException("Injected retention publication failure before commit");
        }
    }

    private sealed class FailPublication:DbCommandInterceptor
    {
        public override ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command,CommandEventData eventData,
            InterceptionResult<DbDataReader> result,CancellationToken cancellationToken=default)
        { if(command.CommandText.Contains("[repository_heads]",StringComparison.Ordinal)&&command.CommandText.Contains("INSERT",StringComparison.Ordinal))
            throw new IOException("Injected normalized recovery failure"); return ValueTask.FromResult(result); }
    }
}
