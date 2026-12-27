using System.Collections.Immutable;
using System.Data.Common;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;
using CellBridge.TestFixtures;
using CellBridge.Tests;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Npgsql;

namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
public sealed class RevisionRetentionTests
{
    [Theory]
    [InlineData(-1)]
    [InlineData(0)]
    [InlineData(3)]
    public void RetentionRejectsCountsOutsideTheHistoryLimit(int count)
    {
        var limits = new StorageLimits { MaxHistoryRevisions = 2, RetainLatestRevisions = count };
        Assert.Throws<ArgumentOutOfRangeException>(limits.Validate);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task DisabledRetentionRejectsTheNextOfficeSaveAtTheHistoryLimit(bool postgreSql) =>
        WithProviderAsync(postgreSql, new() { MaxHistoryRevisions = 2 }, async provider =>
        {
            var service = new CellBridgeDocumentService(provider);
            var initial = await CreateAsync(service);
            var saved = await RevisionHistoryTests.Save(service, initial, "revision two");
            var request = await StorageTestDocuments.SaveRequestAsync(service, saved, MinimalDocx.Create("revision three"));

            var rejected = await ExecuteAsync(service, saved.ResourceId, DocumentPartitionKind.FileContents, request);

            AssertHistoryQuota(rejected);
            Assert.Equal(2UL, rejected.State.LatestRevisionNumber);
            await AssertHistoryAsync(service, saved.ResourceId, 2, 1);
            var snapshot = await SnapshotAsync(provider, saved.ResourceId);
            Assert.Single(snapshot.Receipts);
            AssertPackageIndexes(snapshot, initial.Package, saved.Package);
        });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task OfficeSavesKeepNewestHistoryAndReplayExpiredMetadataReceipt(bool postgreSql) =>
        WithProviderAsync(postgreSql, new() { MaxHistoryRevisions = 2, RetainLatestRevisions = 2 }, async provider =>
        {
            var service = new CellBridgeDocumentService(provider);
            var initial = await CreateAsync(service);
            var id = initial.ResourceId;
            var originalBytes = await StorageTestDocuments.PackageAsync(provider, initial.Package);
            var other = (await service.CreateAsync("/other.docx", originalBytes, TestActor.Value))!;
            Assert.Equal(initial.Package.PackageDigest, other.Package.PackageDigest);
            var metadataRequest = StorageTestDocuments.MetadataRequest(new GraphFixture([1, 2, 3], blob: true));
            var metadata = await ExecuteAsync(service, id, DocumentPartitionKind.Metadata, metadataRequest);
            Assert.False(Assert.Single(metadata.Response.SubResponses).Status);
            Assert.Equal(2UL, metadata.State.LatestRevisionNumber);
            Assert.Equal(initial.ContentVersion, metadata.State.ContentVersion);
            await AssertHistoryAsync(service, id, 2, 1);

            var previousBytes = MinimalDocx.Create("revision three");
            var firstFileRequest = await StorageTestDocuments.SaveRequestAsync(service, metadata.State, previousBytes);
            var firstFile = await ExecuteAsync(service, id, DocumentPartitionKind.FileContents, firstFileRequest);
            Assert.False(Assert.Single(firstFile.Response.SubResponses).Status);
            Assert.Equal(3UL, firstFile.State.LatestRevisionNumber);
            await AssertHistoryAsync(service, id, 3, 2);

            var head = firstFile.State;
            for (ulong revision = 4; revision <= 6; revision++)
            {
                var bytes = MinimalDocx.Create($"revision {revision}");
                var request = await StorageTestDocuments.SaveRequestAsync(service, head, bytes);
                var saved = await ExecuteAsync(service, id, DocumentPartitionKind.FileContents, request);
                Assert.False(Assert.Single(saved.Response.SubResponses).Status);
                Assert.Equal(revision, saved.State.LatestRevisionNumber);
                Assert.Equal(head.ContentVersion + 1, saved.State.ContentVersion);
                await AssertHistoryAsync(service, id, revision, revision - 1);
                await AssertDownloadAsync(service, id, revision, bytes);
                await AssertDownloadAsync(service, id, revision - 1, previousBytes);
                head = saved.State;
                previousBytes = bytes;
            }

            foreach (var expired in new ulong[] { 1, 2, 3, 4 })
                await AssertExpiredAsync(service, id, expired);

            var reopened = new CellBridgeDocumentService(provider);
            var replay = await ExecuteAsync(reopened, id, DocumentPartitionKind.Metadata, metadataRequest);
            Assert.Equal(metadata.Response.ToByteArray(), replay.Response.ToByteArray());
            Assert.Equal(head.StateVersion, replay.State.StateVersion);
            var stale = await ExecuteAsync(reopened, id, DocumentPartitionKind.FileContents, firstFileRequest);
            Assert.Equal((ulong)CellErrorCode.CoherencyFailure, Assert.Single(stale.Response.SubResponses).Error!.ErrorCode);
            Assert.Equal(head.StateVersion, stale.State.StateVersion);

            var snapshot = await SnapshotAsync(provider, id);
            Assert.Equal(2, snapshot.Current.Head.Counters.Revisions);
            Assert.Equal(5, snapshot.Current.Head.Counters.SaveReceipts);
            Assert.Equal(new ulong[] { 5, 6 }, snapshot.ApplicationRevisions.Select(revision => revision.RevisionNumber).Order());
            Assert.Equal(new ulong[] { 2, 3, 4, 5, 6 }, snapshot.Receipts.Select(receipt => receipt.RevisionNumber).Order());
            AssertPackageIndexes(snapshot, snapshot.ApplicationRevisions.Select(revision => revision.Package).ToArray());
            Assert.Equal(initial.Package.PackageDigest, Assert.Single((await SnapshotAsync(provider, other.ResourceId)).PackageIndexes).PackageDigest);
        });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task MetadataPublicationKeepsTheIncomingRevisionsExistingPackageIndex(bool postgreSql) =>
        WithProviderAsync(postgreSql, new() { RetainLatestRevisions = 1 }, async provider =>
        {
            var service = new CellBridgeDocumentService(provider);
            var initial = await CreateAsync(service);
            var id = initial.ResourceId;
            var request = StorageTestDocuments.MetadataRequest(new GraphFixture([1, 2, 3], blob: true));

            var saved = await ExecuteAsync(service, id, DocumentPartitionKind.Metadata, request);

            Assert.False(Assert.Single(saved.Response.SubResponses).Status);
            Assert.Equal(initial.Package.PackageDigest, saved.State.Package.PackageDigest);
            await AssertHistoryAsync(service, id, 2);
            AssertPackageIndexes(await SnapshotAsync(provider, id), saved.State.Package);
            Assert.Equal(initial.Package.Length, (await StorageTestDocuments.PackageAsync(provider, saved.State.Package)).LongLength);
        });

    [Fact]
    public async Task PruningReclaimsIndexesLeftByEarlierRevisionRetention()
    {
        var original = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(original);
        var initial = await CreateAsync(service);
        var saved = await RevisionHistoryTests.Save(service, initial, "retained in an older deployment");
        var snapshot = await SnapshotAsync(original, saved.ResourceId);
        var legacyHead = saved with { PrunedThroughRevision = 1, Counters = saved.Counters with { Revisions = 1 } };
        snapshot = snapshot with
        {
            ApplicationRevisions = [snapshot.ApplicationRevisions.Single(revision => revision.RevisionNumber == 2)],
            Current = snapshot.Current with { Head = legacyHead },
        };
        legacyHead = legacyHead with { Counters = legacyHead.Counters with { StoredBytes = NormalizedDocumentRecovery.StoredBytes(snapshot) } };
        snapshot = snapshot with { Current = snapshot.Current with { Head = legacyHead } };
        AssertPackageIndexes(snapshot, initial.Package, saved.Package);
        var provider = StorageTestDocuments.Memory(original.Content, new() { RetainLatestRevisions = 1 });
        await provider.Documents.ImportRecoveryAsync(new([snapshot], []), new(Guid.NewGuid(), new string('a', 64), 1, 1));

        var latest = await RevisionHistoryTests.Save(new CellBridgeDocumentService(provider), legacyHead, "published with index pruning");

        AssertPackageIndexes(await SnapshotAsync(provider, latest.ResourceId), latest.Package);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task WholeFileReceiptOnlyPublicationRejectsMalformedReceiptsWithoutChangingState(bool postgreSql) =>
        WithProviderAsync(postgreSql, new() { RetainLatestRevisions = 1 }, async provider =>
        {
            var service = new CellBridgeDocumentService(provider);
            var initial = await CreateAsync(service);
            var saved = await RevisionHistoryTests.Save(service, initial, "revision two");
            var id = saved.ResourceId;
            await AssertHistoryAsync(service, id, 2);
            await AssertExpiredAsync(service, id, initial.LatestRevisionNumber);

            const string token = "retention-lock";
            var locks = new SharedDocumentLocks(service);
            Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, token, TestActor.Value)).Success);
            var bytes = await StorageTestDocuments.PackageAsync(provider, saved.Package);
            var publication = await PublicationTestPlans.WholeFileAsync(provider, id, bytes, token: token);
            Assert.Null(publication.Revision);
            Assert.Equal(saved.ContentVersion, publication.Receipt.ContentVersion);
            var receipt = publication.Receipt;
            var operation = receipt.Operation;
            DocumentOperationReceipt[] malformedReceipts =
            [
                receipt with { RevisionNumber = initial.LatestRevisionNumber },
                receipt with { Operation = operation with { PartitionKind = -1 } },
                receipt with { Operation = operation with { PartitionKind = 3 } },
                receipt with { Operation = operation with { Family = (SaveOperationFamily)3 } },
                receipt with { Operation = operation with { OperationKey = " \t" } },
                receipt with { Digest = " \t" },
            ];
            var before = await SnapshotAsync(provider, id);

            foreach (var malformed in malformedReceipts)
            {
                await Assert.ThrowsAsync<InvalidDataException>(() =>
                    provider.Documents.PublishAsync(publication with { Receipt = malformed }).AsTask());

                var after = await SnapshotAsync(provider, id);
                Assert.Equal(before.Current.Head, after.Current.Head);
                Assert.Equal(before.Receipts.ToArray(), after.Receipts.ToArray());
                Assert.Equal(2UL, Assert.Single(after.ApplicationRevisions).RevisionNumber);
            }

            Assert.Equal(PublicationStatus.Accepted, (await provider.Documents.PublishAsync(publication)).Status);
        });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task WholeFileAndRestoreReceiptsPinTheirAcceptedRevisions(bool postgreSql) =>
        WithProviderAsync(postgreSql, new() { MaxHistoryRevisions = 3, RetainLatestRevisions = 1 }, async provider =>
        {
            var service = new CellBridgeDocumentService(provider);
            var initial = await CreateAsync(service);
            var id = initial.ResourceId;
            var locks = new SharedDocumentLocks(service);
            const string token = "retention-lock";
            Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, token, TestActor.Value)).Success);
            var wholeFileBytes = MinimalDocx.Create("whole-file receipt");
            using var wholeFileInput = new MemoryStream(wholeFileBytes);
            var wholeFile = await service.SaveWholeFileAsync(id, wholeFileInput, "whole-file", TestActor.Value, token);
            Assert.False(wholeFile.IsReplay);
            Assert.Equal(2UL, wholeFile.Revision.RevisionNumber);
            Assert.True((await locks.ApplyAsync(id, HostLockOperation.Release, token, TestActor.Value)).Success);

            var head = await service.GetDocumentMetadataAsync(id, TestActor.Value);
            var source = await RevisionHistoryTests.Save(service, head, "restore source");
            Assert.Equal(3UL, source.LatestRevisionNumber);
            var sourceBytes = await StorageTestDocuments.PackageAsync(provider, source.Package);
            var restored = await service.RestoreRevisionAsync(id, 3, 3, "restore", TestActor.Value);
            Assert.False(restored.IsReplay);
            Assert.Equal(4UL, restored.Revision.RevisionNumber);
            head = await service.GetDocumentMetadataAsync(id, TestActor.Value);
            var latest = await RevisionHistoryTests.Save(service, head, "latest");
            Assert.Equal(5UL, latest.LatestRevisionNumber);

            await AssertHistoryAsync(service, id, 5, 4, 2);
            await AssertExpiredAsync(service, id, 1);
            await AssertExpiredAsync(service, id, 3);
            await AssertDownloadAsync(service, id, 2, wholeFileBytes);
            await AssertDownloadAsync(service, id, 4, sourceBytes);

            using var retryInput = new MemoryStream(wholeFileBytes);
            var wholeFileReplay = await service.SaveWholeFileAsync(id, retryInput, "whole-file", TestActor.Value, token);
            Assert.True(wholeFileReplay.IsReplay);
            Assert.Equal(wholeFile.Revision.Package, wholeFileReplay.Revision.Package);
            var restoreReplay = await service.RestoreRevisionAsync(id, 3, 3, "restore", TestActor.Value);
            Assert.True(restoreReplay.IsReplay);
            Assert.Equal(restored.Revision.Package, restoreReplay.Revision.Package);

            var snapshot = await SnapshotAsync(provider, id);
            Assert.Equal(latest.StateVersion, snapshot.Current.Head.StateVersion);
            Assert.Equal(1, snapshot.Current.Head.Counters.WholeFileSaveReceipts);
            Assert.Equal(1, snapshot.Current.Head.Counters.RestoreReceipts);
            AssertPackageIndexes(snapshot, latest.Package, restored.Revision.Package, wholeFile.Revision.Package);
        });

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public Task PendingDeliveriesPinHistoryAndRejectOverflowUntilCompleted(bool postgreSql, bool filesystem) =>
        WithProviderAsync(postgreSql, new() { MaxHistoryRevisions = 2, RetainLatestRevisions = 1 }, async provider =>
        {
            var service = new CellBridgeDocumentService(provider);
            var initial = await CreateAsync(service);
            var id = initial.ResourceId;
            var binding = new DocumentDeliveryBinding(Guid.NewGuid(), "destination", "remote-0", 1);
            var bound = await provider.Documents.UpdateDeliveryAsync(
                new DocumentDeliveryCommand.Bind(id, initial.LifecycleGeneration, initial.StateVersion, binding));
            Assert.True(bound.Applied);

            var first = await RevisionHistoryTests.Save(service, bound.Current!, "pending one");
            var second = await RevisionHistoryTests.Save(service, first, "pending two");
            await AssertHistoryAsync(service, id, 3, 2);
            var before = await SnapshotAsync(provider, id);
            Assert.Equal(2, before.Current.Head.Counters.PendingDeliveries);
            AssertPackageIndexes(before, first.Package, second.Package);
            var thirdBytes = MinimalDocx.Create("pending three");
            var request = await StorageTestDocuments.SaveRequestAsync(service, second, thirdBytes);

            var rejected = await ExecuteAsync(service, id, DocumentPartitionKind.FileContents, request);

            AssertHistoryQuota(rejected);
            await AssertHistoryAsync(service, id, 3, 2);
            var after = await SnapshotAsync(provider, id);
            Assert.Equal(second.StateVersion, after.Current.Head.StateVersion);
            Assert.Equal(second.ContentVersion, after.Current.Head.ContentVersion);
            Assert.Equal(second.Package, after.Current.Head.Package);
            Assert.Equal(before.Current.Head.Counters, after.Current.Head.Counters);
            Assert.Equal(before.ContentReferences.OrderBy(reference => reference.Handle.Key, StringComparer.Ordinal),
                after.ContentReferences.OrderBy(reference => reference.Handle.Key, StringComparer.Ordinal));
            Assert.Equal(before.Receipts.OrderBy(receipt => receipt.RevisionNumber), after.Receipts.OrderBy(receipt => receipt.RevisionNumber));
            Assert.Equal(before.Deliveries.ToArray(), after.Deliveries.ToArray());
            AssertPackageIndexes(after, first.Package, second.Package);

            var pending = (await provider.Documents.ReadNextDeliveryAsync(id))!;
            Assert.Equal(2UL, pending.Revision.Package.RevisionNumber);
            Assert.True((await provider.Documents.UpdateDeliveryAsync(new DocumentDeliveryCommand.Complete(id, pending, "remote-1"))).Applied);
            var accepted = await ExecuteAsync(service, id, DocumentPartitionKind.FileContents, request);
            Assert.False(Assert.Single(accepted.Response.SubResponses).Status);
            Assert.Equal(4UL, accepted.State.LatestRevisionNumber);
            await AssertHistoryAsync(service, id, 4, 3);
            await AssertExpiredAsync(service, id, 2);
            await AssertDownloadAsync(service, id, 4, thirdBytes);

            var snapshot = await SnapshotAsync(provider, id);
            Assert.Equal(new ulong[] { 3, 4 }, snapshot.Deliveries.Select(delivery => delivery.Package.RevisionNumber).Order());
            Assert.Equal(3, snapshot.Current.Head.Counters.SaveReceipts);
            AssertPackageIndexes(snapshot, second.Package, accepted.State.Package);
        }, filesystem);

    [PostgreSqlFact]
    public Task PruningProjectsKeysAndOnlyDecodesExpiredRevisionJson()
    {
        var limits = new StorageLimits { RetainLatestRevisions = 2 };
        return RepositoryTestDatabase.WithDatabase(limits, async source =>
        {
            var commands = new RevisionPruningCommands();
            var options = new DbContextOptionsBuilder<CellBridgeDbContext>().UseNpgsql(source).AddInterceptors(commands).Options;
            var content = new PostgreSqlContentStore(source);
            var provider = new StorageProvider(new PostgreSqlStateStore(options, limits, content), content, limits);
            var service = new CellBridgeDocumentService(provider);
            var initial = await CreateAsync(service);
            var second = await RevisionHistoryTests.Save(service, initial, "revision two");
            var id = second.ResourceId;
            await using var inject = source.CreateCommand("""
                UPDATE cellbridge_repository_revisions
                SET "Json" = replace("Json", '"CreatedUtc":', '"CreatedUtc":"invalid","OriginalCreatedUtc":')
                WHERE "RevisionNumber" = 2
                """);
            Assert.Equal(1, await inject.ExecuteNonQueryAsync());
            await Assert.ThrowsAsync<StorageCorruptionException>(() => provider.Documents.ReadRevisionAsync(id, 2).AsTask());

            var third = await RevisionHistoryTests.Save(service, second, "revision three");

            var keys = Assert.Single(commands.Selects, sql => sql.Contains("retention: revision keys", StringComparison.Ordinal));
            Assert.Contains(".\"RevisionNumber\",", keys);
            Assert.Contains(".\"PackageDigest\"", keys);
            Assert.DoesNotContain("\"PackageIdentityHash\"", keys);
            var full = Assert.Single(commands.Selects, sql => sql.Contains(".\"Json\"", StringComparison.Ordinal));
            Assert.Contains("retention: expired revisions", full);
            Assert.Matches(@"\.""RevisionNumber""\s*(?:=|IN)", full);
            Assert.Null((await provider.Documents.ReadRevisionAsync(id, 1))!.Revision);

            await using var repair = source.CreateCommand("""
                UPDATE cellbridge_repository_revisions
                SET "Json" = replace("Json", '"CreatedUtc":"invalid","OriginalCreatedUtc":', '"CreatedUtc":')
                WHERE "RevisionNumber" = 2
                """);
            Assert.Equal(1, await repair.ExecuteNonQueryAsync());
            var snapshot = await SnapshotAsync(provider, id);
            AssertPackageIndexes(snapshot, second.Package, third.Package);
            Assert.Equal(NormalizedDocumentRecovery.StoredBytes(snapshot), third.Counters.StoredBytes);
        });
    }

    [Theory]
    [InlineData("invalid-digest")]
    [InlineData("mismatched-digest")]
    [InlineData("head-identity")]
    [InlineData("future-revision")]
    public Task CorruptRevisionProjectionsFailClosed(string fault)
    {
        var limits = new StorageLimits { RetainLatestRevisions = 2 };
        return RepositoryTestDatabase.WithDatabase(limits, async source =>
        {
            var content = new PostgreSqlContentStore(source);
            var provider = new StorageProvider(new PostgreSqlStateStore(source, limits, content), content, limits);
            var service = new CellBridgeDocumentService(provider);
            var initial = await CreateAsync(service);
            var head = await RevisionHistoryTests.Save(service, initial, "revision two");
            var id = head.ResourceId;
            const string token = "retention-digest";
            Assert.True((await new SharedDocumentLocks(service).ApplyAsync(id, HostLockOperation.Acquire, token, TestActor.Value)).Success);
            var plan = await PublicationTestPlans.WholeFileAsync(provider, id, MinimalDocx.Create("revision three"), token: token);
            await using var damage = source.CreateCommand(fault switch
            {
                "head-identity" => """
                    UPDATE cellbridge_repository_revisions SET "PackageIdentityHash" = repeat('0', 64) WHERE "RevisionNumber" = 2
                    """,
                "future-revision" => """
                    UPDATE cellbridge_repository_revisions SET "RevisionNumber" = 4 WHERE "RevisionNumber" = 1
                    """,
                _ => """
                    UPDATE cellbridge_repository_revisions SET "PackageDigest" = $1 WHERE "RevisionNumber" = 1
                    """,
            });
            if (fault is "invalid-digest" or "mismatched-digest")
                damage.Parameters.AddWithValue(fault == "invalid-digest" ? new string('A', 64) : head.Package.PackageDigest);
            var rejected = await Assert.ThrowsAsync<PostgresException>(() => damage.ExecuteNonQueryAsync());
            Assert.Equal(PostgresErrorCodes.CheckViolation, rejected.SqlState);
            await using var drop = source.CreateCommand("""
                ALTER TABLE cellbridge_repository_revisions DROP CONSTRAINT "CK_repository_revisions_projection"
                """);
            await drop.ExecuteNonQueryAsync();
            Assert.Equal(1, await damage.ExecuteNonQueryAsync());

            await Assert.ThrowsAsync<StorageUnavailableException>(() => provider.Documents.CheckHealthAsync().AsTask());
            var affected = fault switch { "head-identity" => 2UL, "future-revision" => 4UL, _ => 1UL };
            await Assert.ThrowsAsync<StorageCorruptionException>(() => provider.Documents.ReadRevisionAsync(id, affected).AsTask());
            await Assert.ThrowsAsync<StorageCorruptionException>(() => provider.Documents.ReadRevisionsAsync(id, 0, 10).AsTask());
            await Assert.ThrowsAsync<StorageCorruptionException>(() => provider.Documents.ExportDocumentAsync(id).AsTask());
            await Assert.ThrowsAsync<StorageCorruptionException>(() => provider.Documents.PublishAsync(plan).AsTask());

            Assert.Equal(2UL, (await provider.Documents.FindAsync(new DocumentIdentity.Resource(id)))!.LatestRevisionNumber);
            Assert.NotNull(await provider.Documents.ReadPackageIndexAsync(id, initial.LifecycleGeneration, initial.Package.PackageDigest));
        });
    }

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

    [PostgreSqlFact]
    public Task StoredByteQuotaUsesThePrunedIndexCreditAndRollsBackOnFailure()
    {
        var limits = new StorageLimits { RetainLatestRevisions = 1 };
        return RepositoryTestDatabase.WithDatabase(limits, async source =>
        {
            var content = new PostgreSqlContentStore(source);
            StorageProvider Provider(StorageLimits configuration) => new(new PostgreSqlStateStore(source, configuration, content), content, configuration);
            var provider = Provider(limits);
            var service = new CellBridgeDocumentService(provider);
            var initial = await CreateAsync(service);
            var id = initial.ResourceId;
            const string token = "retention-byte-quota";
            Assert.True((await new SharedDocumentLocks(service).ApplyAsync(id, HostLockOperation.Acquire, token, TestActor.Value)).Success);
            var plan = await PublicationTestPlans.WholeFileAsync(provider, id, MinimalDocx.Create("replacement"), token: token);
            plan = plan with { RequestedModifiedUtc = DateTime.UnixEpoch };
            var before = await SnapshotAsync(provider, id);
            var bounded = Provider(limits with { MaxDocumentStoredBytes = before.Current.Head.Counters.StoredBytes });

            var rejected = await Assert.ThrowsAsync<StorageQuotaExceededException>(() => bounded.Documents.PublishAsync(plan).AsTask());

            Assert.Equal("document stored bytes", rejected.Budget);
            var unchanged = await SnapshotAsync(provider, id);
            Assert.Equal(before.Current.Head, unchanged.Current.Head);
            AssertPackageIndexes(unchanged, initial.Package);
            var exact = Provider(limits with { MaxDocumentStoredBytes = rejected.Used });
            var accepted = await exact.Documents.PublishAsync(plan);
            Assert.Equal(PublicationStatus.Accepted, accepted.Status);
            Assert.Equal(rejected.Used, accepted.Current.Counters.StoredBytes);
            AssertPackageIndexes(await SnapshotAsync(exact, id), accepted.Current.Package);
        });
    }

    [PostgreSqlFact]
    public Task PendingDeliveriesCanDrainAfterTheHistoryLimitIsLowered()
    {
        var originalLimits = new StorageLimits { MaxHistoryRevisions = 3, RetainLatestRevisions = 1 };
        return RepositoryTestDatabase.WithDatabase(originalLimits, async source =>
        {
            var content = new PostgreSqlContentStore(source);
            StorageProvider Provider(StorageLimits limits) => new(new PostgreSqlStateStore(source, limits, content), content, limits);
            var original = Provider(originalLimits);
            var originalService = new CellBridgeDocumentService(original);
            var initial = await CreateAsync(originalService);
            var id = initial.ResourceId;
            var binding = new DocumentDeliveryBinding(Guid.NewGuid(), "destination", "remote-0", 1);
            var bound = await original.Documents.UpdateDeliveryAsync(
                new DocumentDeliveryCommand.Bind(id, initial.LifecycleGeneration, initial.StateVersion, binding));
            Assert.True(bound.Applied);

            var head = bound.Current!;
            for (var revision = 2; revision <= 4; revision++)
                head = await RevisionHistoryTests.Save(originalService, head, $"revision {revision}");
            Assert.Equal(3, head.Counters.PendingDeliveries);

            var limits = originalLimits with { MaxHistoryRevisions = 2, RetainLatestRevisions = 2 };
            var provider = Provider(limits);
            var service = new CellBridgeDocumentService(provider);
            await AssertHistoryAsync(service, id, 4, 3, 2);

            var first = Assert.IsType<DeliveryRead>(await provider.Documents.ReadNextDeliveryAsync(id));
            var completeFirst = new DocumentDeliveryCommand.Complete(id, first, "remote-2");
            var withoutRetention = Provider(limits with { RetainLatestRevisions = null });
            var historyQuota = await Assert.ThrowsAsync<StorageQuotaExceededException>(
                () => withoutRetention.Documents.UpdateDeliveryAsync(completeFirst).AsTask());
            Assert.Equal("history revisions", historyQuota.Budget);
            var withLowerReceiptLimit = Provider(limits with { MaxSaveReceipts = 2 });
            var receiptQuota = await Assert.ThrowsAsync<StorageQuotaExceededException>(
                () => withLowerReceiptLimit.Documents.UpdateDeliveryAsync(completeFirst).AsTask());
            Assert.Equal("save receipts", receiptQuota.Budget);

            Assert.True((await provider.Documents.UpdateDeliveryAsync(new DocumentDeliveryCommand.Block(id, first, "conflict"))).Applied);
            Assert.Null(await provider.Documents.ReadNextDeliveryAsync(id));
            Assert.True((await provider.Documents.UpdateDeliveryAsync(
                new DocumentDeliveryCommand.Retry(id, binding.BindingId, first.Revision.OperationId))).Applied);

            for (ulong revision = 2; revision <= 4; revision++)
            {
                var pending = Assert.IsType<DeliveryRead>(await provider.Documents.ReadNextDeliveryAsync(id));
                Assert.Equal(revision, pending.Revision.Package.RevisionNumber);
                var completed = await provider.Documents.UpdateDeliveryAsync(new DocumentDeliveryCommand.Complete(id, pending, $"remote-{revision}"));
                Assert.True(completed.Applied);
                head = completed.Current!;
                await AssertHistoryAsync(service, id, 4, 3, 2);
            }
            Assert.Null(await provider.Documents.ReadNextDeliveryAsync(id));
            Assert.Equal(0, head.Counters.PendingDeliveries);
            Assert.Equal(0, head.Counters.PendingDeliveryBytes);

            var published = await RevisionHistoryTests.Save(service, head, "revision five");
            Assert.Equal(5UL, published.LatestRevisionNumber);
            await AssertHistoryAsync(service, id, 5, 4);
            Assert.Equal(2, (await SnapshotAsync(provider, id)).Current.Head.Counters.Revisions);
        });
    }

    [PostgreSqlFact]
    public Task IdenticalWholeFileSaveRecordsReceiptAfterTheHistoryLimitIsLowered()
    {
        var originalLimits = new StorageLimits { MaxHistoryRevisions = 3 };
        return RepositoryTestDatabase.WithDatabase(originalLimits, async source =>
        {
            var content = new PostgreSqlContentStore(source);
            StorageProvider Provider(StorageLimits limits) => new(new PostgreSqlStateStore(source, limits, content), content, limits);
            var original = Provider(originalLimits);
            var originalService = new CellBridgeDocumentService(original);
            var initial = await CreateAsync(originalService);
            var second = await RevisionHistoryTests.Save(originalService, initial, "revision two");
            var third = await RevisionHistoryTests.Save(originalService, second, "revision three");
            var id = third.ResourceId;
            var bytes = await StorageTestDocuments.PackageAsync(original, third.Package);

            var limits = originalLimits with { MaxHistoryRevisions = 2, RetainLatestRevisions = 2 };
            var provider = Provider(limits);
            var service = new CellBridgeDocumentService(provider);
            var locks = new SharedDocumentLocks(service);
            const string token = "retention-lock";
            const string key = "identical-save";
            Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, token, TestActor.Value)).Success);
            var before = (await SnapshotAsync(original, id)).Current.Head;

            async Task<WholeFileSaveResult> SaveIdenticalAsync(CellBridgeDocumentService target)
            {
                using var input = new MemoryStream(bytes);
                return await target.SaveWholeFileAsync(id, input, key, TestActor.Value, token);
            }

            var byteLimited = new CellBridgeDocumentService(Provider(limits with { MaxDocumentStoredBytes = before.Counters.StoredBytes }));
            var byteQuota = await Assert.ThrowsAsync<StorageQuotaExceededException>(() => SaveIdenticalAsync(byteLimited));
            Assert.Equal("document stored bytes", byteQuota.Budget);
            var rejected = await service.GetDocumentMetadataAsync(id, TestActor.Value);
            Assert.Equal(before.StateVersion, rejected.StateVersion);
            Assert.Equal(before.Counters, rejected.Counters);

            var saved = await SaveIdenticalAsync(service);
            Assert.False(saved.IsReplay);
            Assert.Equal(third.Package, saved.Revision.Package);
            await AssertHistoryAsync(service, id, 3, 2, 1);
            var after = await SnapshotAsync(original, id);
            Assert.Equal(before.ContentVersion, after.Current.Head.ContentVersion);
            Assert.Equal(before.PrunedThroughRevision, after.Current.Head.PrunedThroughRevision);
            Assert.Equal(3, after.Current.Head.Counters.Revisions);
            Assert.Equal(1, after.Current.Head.Counters.WholeFileSaveReceipts);
            var receipt = Assert.Single(after.Receipts, entry => entry.Operation.Family == SaveOperationFamily.WholeFile);
            Assert.Equal(key, receipt.Operation.OperationKey);
            Assert.Equal(3UL, receipt.RevisionNumber);

            Assert.True((await locks.ApplyAsync(id, HostLockOperation.Release, token, TestActor.Value)).Success);
            var head = await service.GetDocumentMetadataAsync(id, TestActor.Value);
            var fourth = await RevisionHistoryTests.Save(service, head, "revision four");
            await AssertHistoryAsync(service, id, 4, 3);

            var request = await StorageTestDocuments.SaveRequestAsync(service, fourth, MinimalDocx.Create("revision five"));
            AssertHistoryQuota(await ExecuteAsync(service, id, DocumentPartitionKind.FileContents, request));
            await AssertHistoryAsync(service, id, 4, 3);

            var replay = await SaveIdenticalAsync(service);
            Assert.True(replay.IsReplay);
            Assert.Equal(saved.Revision.Package, replay.Revision.Package);
        });
    }

    [PostgreSqlFact]
    public Task LocksAndRenamesPreserveHistoryAfterTheLimitIsLowered()
    {
        var originalLimits = new StorageLimits { MaxHistoryRevisions = 3 };
        return RepositoryTestDatabase.WithDatabase(originalLimits, async source =>
        {
            var content = new PostgreSqlContentStore(source);
            var original = new CellBridgeDocumentService(new(new PostgreSqlStateStore(source, originalLimits, content), content, originalLimits));
            var initial = await CreateAsync(original);
            var second = await RevisionHistoryTests.Save(original, initial, "revision two");
            var third = await RevisionHistoryTests.Save(original, second, "revision three");
            var id = third.ResourceId;

            var limits = originalLimits with { MaxHistoryRevisions = 2, RetainLatestRevisions = 2 };
            var service = new CellBridgeDocumentService(new(new PostgreSqlStateStore(source, limits, content), content, limits));
            var locks = new SharedDocumentLocks(service);
            const string token = "retention-lock";
            Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, token, TestActor.Value)).Success);
            Assert.True((await locks.ApplyAsync(id, HostLockOperation.Release, token, TestActor.Value)).Success);

            var renamed = await service.RenameDocumentAsync(id, "renamed.docx", TestActor.Value);
            Assert.Equal("/renamed.docx", renamed.Path);
            Assert.Equal(third.Package, renamed.Package);
            Assert.Equal(3, renamed.Counters.Revisions);
            await AssertHistoryAsync(service, id, 3, 2, 1);
        });
    }

    [PostgreSqlFact]
    public Task StagedPublicationCanPruneHistoryAfterTheLimitIsLowered()
    {
        var originalLimits = new StorageLimits { MaxHistoryRevisions = 3 };
        return RepositoryTestDatabase.WithDatabase(originalLimits, async source =>
        {
            using var files = new PortabilityTests.TemporaryFiles();
            var content = new PostgreSqlFileSystemContentStore(source, files.Path("objects"));
            var original = new StorageProvider(new PostgreSqlStateStore(source, originalLimits, content), content, originalLimits);
            var originalService = new CellBridgeDocumentService(original);
            var initial = await CreateAsync(originalService);
            var second = await RevisionHistoryTests.Save(originalService, initial, "revision two");
            var third = await RevisionHistoryTests.Save(originalService, second, "revision three");
            var id = third.ResourceId;

            var limits = originalLimits with { MaxHistoryRevisions = 2, RetainLatestRevisions = 2 };
            var repository = new PostgreSqlStateStore(source, limits, content);
            await repository.InitializeAsync();
            var provider = new StorageProvider(repository, content, limits);
            var service = new CellBridgeDocumentService(provider);

            var handle = DocumentStagingScenario.Handle([1, 2, 3]);
            Assert.True(await provider.Documents.ReserveContentAsync(StorageTestDocuments.Admission(third), [handle]));
            var staged = await SnapshotAsync(original, id);
            Assert.Equal(3, staged.Current.Head.Counters.Revisions);
            Assert.Equal(third.StateVersion, staged.Current.Head.StateVersion);
            Assert.True(Assert.Single(staged.ContentReferences, reference => reference.Handle == handle).IsPending);
            await AssertHistoryAsync(service, id, 3, 2, 1);

            var fourth = await RevisionHistoryTests.Save(service, third, "revision four");
            Assert.Equal(4UL, fourth.LatestRevisionNumber);
            await AssertHistoryAsync(service, id, 4, 3);
            Assert.Equal(2, (await SnapshotAsync(provider, id)).Current.Head.Counters.Revisions);
        });
    }

    private static Task WithProviderAsync(bool postgreSql, StorageLimits limits, Func<StorageProvider, Task> scenario,
        bool filesystem = false) =>
        postgreSql
            ? RepositoryTestDatabase.WithDatabase(limits, async source =>
            {
                using var files = filesystem ? new PortabilityTests.TemporaryFiles() : null;
                IContentStore content = files is null
                    ? new PostgreSqlContentStore(source)
                    : new PostgreSqlFileSystemContentStore(source, files.Path("objects"));
                await scenario(new(new PostgreSqlStateStore(source, limits, content), content, limits));
            })
            : scenario(StorageTestDocuments.Memory(limits: limits));

    private static async Task<DocumentHead> CreateAsync(CellBridgeDocumentService service) =>
        (await service.CreateAsync("/retention.docx", MinimalDocx.Create("initial"), TestActor.Value))!;

    private static ValueTask<CellExecution> ExecuteAsync(CellBridgeDocumentService service, Guid id, DocumentPartitionKind kind,
        FsshttpbCellRequest request) =>
        service.ExecuteAsync(id, kind, request, ImmutableDictionary<string, string>.Empty, TestActor.Value);

    private static async Task AssertHistoryAsync(CellBridgeDocumentService service, Guid id, params ulong[] expected)
    {
        var history = await service.ListRevisionsAsync(id, TestActor.Value);
        Assert.Equal(expected, history.Select(revision => revision.RevisionNumber));
    }

    private static async Task AssertDownloadAsync(CellBridgeDocumentService service, Guid id, ulong revision, byte[] bytes)
    {
        await using var download = await service.OpenDocumentAsync(new DocumentIdentity.Resource(id), revision, TestActor.Value);
        using var buffer = new MemoryStream();
        await download.Content.CopyToAsync(buffer);
        Assert.Equal(bytes, buffer.ToArray());
    }

    private static Task AssertExpiredAsync(CellBridgeDocumentService service, Guid id, ulong revision) =>
        Assert.ThrowsAsync<KeyNotFoundException>(() =>
            service.OpenDocumentAsync(new DocumentIdentity.Resource(id), revision, TestActor.Value).AsTask());

    private static void AssertHistoryQuota(CellExecution rejected)
    {
        var response = Assert.Single(rejected.Response.SubResponses);
        Assert.True(response.Status);
        Assert.Equal(112UL, response.Error!.ErrorCode);
        Assert.Contains("history revisions", response.Error.ErrorMessage);
        Assert.Empty(rejected.AcceptedSaves);
    }

    private static void AssertPackageIndexes(NormalizedDocumentSnapshot snapshot, params DocumentPackage[] packages) =>
        Assert.Equal(packages.Select(package => package.PackageDigest).Distinct().Order(StringComparer.Ordinal),
            snapshot.PackageIndexes.Select(index => index.PackageDigest).Order(StringComparer.Ordinal));

    private static async Task<NormalizedDocumentSnapshot> SnapshotAsync(StorageProvider provider, Guid id)
    {
        var snapshot = (await provider.Documents.ExportDocumentAsync(id))!;
        NormalizedDocumentRecovery.Validate(snapshot, provider.Limits);
        Assert.Equal(NormalizedDocumentRecovery.StoredBytes(snapshot), snapshot.Current.Head.Counters.StoredBytes);
        return snapshot;
    }
}
