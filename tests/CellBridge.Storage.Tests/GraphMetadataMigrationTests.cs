using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.Storage.PostgreSql;
using CellBridge.TestFixtures;
using CellBridge.Tests;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
public sealed class GraphMetadataMigrationTests
{
    [PostgreSqlFact]
    public Task BackfillOrdersRecreatedPathsAndRejectsDuplicateSnapshotProperties() =>
        EfPostgreSqlMigrationTests.WithEmptyDatabase(async source =>
        {
            var content = new InMemoryContentStore();
            var original = await LegacyStorageFixture.CreateAsync(content, "/recreated.docx", MinimalDocx.Create());
            var replacement = original with
            {
                ResourceId = Guid.Parse("00000000-0000-0000-0000-000000000001"), LifecycleGeneration = 2, Revisions = []
            };
            var retired = original with
            {
                ResourceId = Guid.Parse("ffffffff-ffff-ffff-ffff-ffffffffffff"), IsDeleted = true,
                DeletedFromStateVersion = original.StateVersion, StateVersion = original.StateVersion + 1,
                ReplacedBy = replacement.ResourceId, Revisions = []
            };
            await LegacyPostgreSqlFixture.SeedAsync(source, content, [replacement, retired], 6, expandedJson: false);

            var reads = new NormalizedLegacyDatabase.BackfillReads(sqlServer: false);
            var options = new DbContextOptionsBuilder<CellBridgeDbContext>().UseNpgsql(source).AddInterceptors(reads).Options;
            var migrator = new PostgreSqlStorageMigrator(options);
            var valid = DocumentStateJson.Serialize(replacement);
            await SetReplacementJsonAsync("{\"LifecycleGeneration\":1," + valid[1..]);
            var error = await Assert.ThrowsAsync<StorageCorruptionException>(() => migrator.MigrateAsync());
            Assert.Contains("Duplicate state property", error.InnerException?.Message ?? "");
            reads.AssertSingleQuery();
            await using (var rollback = source.CreateCommand("SELECT to_regclass('cellbridge_repository_heads') IS NULL"))
                Assert.Equal(true, await rollback.ExecuteScalarAsync());

            await SetReplacementJsonAsync(valid);
            await migrator.MigrateAsync();
            reads.AssertSingleQuery();
            IDocumentRepository repository = new PostgreSqlStateStore(source);
            var live = Assert.Single(await repository.ListAsync(0, 10));
            Assert.Equal(replacement.ResourceId, live.ResourceId);
            Assert.Equal(2, live.LifecycleGeneration);

            await SetReplacementJsonAsync("invalid obsolete JSON");
            await migrator.MigrateAsync();
            reads.AssertSingleQuery();

            async Task SetReplacementJsonAsync(string json)
            {
                await using var update = source.CreateCommand("UPDATE cellbridge_states SET state_json=$1 WHERE resource_id=$2");
                update.Parameters.AddWithValue(json);
                update.Parameters.AddWithValue(replacement.ResourceId);
                Assert.Equal(1, await update.ExecuteNonQueryAsync());
            }
        });

    [PostgreSqlFact]
    public Task Schema4MigrationPreservesEverySnapshotHistoryAndReceipt() =>
        EfPostgreSqlMigrationTests.WithEmptyDatabase(async source =>
        {
            var memory = new InMemoryContentStore();
            var state = await LegacyStorageFixture.CreateAsync(memory, "/graph-migration.docx", MinimalDocx.Create("original"));
            var snapshots = new List<DocumentState> { state };
            for (var i = 0; i < 10; i++)
            {
                state = (await LegacyStorageFixture.SaveAsync(state, memory, MinimalDocx.Create("revision " + i))).State;
                snapshots.Add(state);
            }
            await LegacyPostgreSqlFixture.SeedAsync(source, memory, snapshots, 4, expandedJson: true);
            var store = new PostgreSqlStateStore(source);
            var repository = (IDocumentRepository)store;
            await Assert.ThrowsAsync<StorageUnavailableException>(() => repository.CheckHealthAsync().AsTask());
            await store.InitializeAsync();
            var provider = new StorageProvider(repository, new PostgreSqlContentStore(source));
            var migrated = (await repository.ExportDocumentAsync(state.ResourceId))!;
            Assert.Equal(state.Revisions.Length, migrated.ApplicationRevisions.Length);
            Assert.Equal(state.Receipts.OrderBy(receipt => receipt.OperationKey, StringComparer.Ordinal).ThenBy(receipt => receipt.Digest, StringComparer.Ordinal).Select(receipt => receipt.Response),
                migrated.Receipts.OrderBy(receipt => receipt.Operation.OperationKey, StringComparer.Ordinal).ThenBy(receipt => receipt.Digest, StringComparer.Ordinal).Select(receipt => receipt.Response));
            Assert.Equal(NormalizedDocumentRecovery.StoredBytes(migrated), migrated.Current.Head.Counters.StoredBytes);
            foreach (var revision in migrated.ApplicationRevisions)
            {
                var legacy = state.Revisions.Single(old => old.RevisionNumber == revision.RevisionNumber);
                Assert.Equal(await memory.ReadVerifiedAsync(legacy.Content), await StorageTestDocuments.PackageAsync(provider, revision.Package));
            }
            await using (var rows = source.CreateCommand("SELECT state_json FROM cellbridge_states ORDER BY state_version"))
            await using (var reader = await rows.ExecuteReaderAsync())
            {
                var count = 0;
                while (await reader.ReadAsync())
                {
                    var json = reader.GetString(0);
                    Assert.True(JsonDocument.Parse(json).RootElement.TryGetProperty("GraphMetadata", out _));
                    Assert.Equal(JsonSerializer.Serialize(snapshots[count++]), JsonSerializer.Serialize(DocumentStateJson.Deserialize(json)));
                }
                Assert.Equal(snapshots.Count, count);
            }
            var before = await repository.CaptureRecoveryAsync();
            await store.InitializeAsync();
            var after = await repository.CaptureRecoveryAsync();
            Assert.Equal(PortabilityTests.CanonicalSnapshots(before.Snapshots), PortabilityTests.CanonicalSnapshots(after.Snapshots));
            Assert.Equal(JsonSerializer.Serialize(before.Receipts), JsonSerializer.Serialize(after.Receipts));
        });

    [PostgreSqlFact]
    public Task MaintenancePreservesLegacyRootsAfterNormalizedHistoryIsPruned() =>
        EfPostgreSqlMigrationTests.WithEmptyDatabase(async source =>
        {
            var memory = new InMemoryContentStore();
            var first = await LegacyStorageFixture.CreateAsync(memory, "/legacy-retention.docx", MinimalDocx.Create("first"));
            var second = (await LegacyStorageFixture.SaveAsync(first, memory, MinimalDocx.Create("second"))).State;
            var third = (await LegacyStorageFixture.SaveAsync(second, memory, MinimalDocx.Create("third"))).State;
            DocumentState[] snapshots = [first, second, third];
            await LegacyPostgreSqlFixture.SeedAsync(source, memory, snapshots, 6, expandedJson: false);
            var originalLimits = new StorageLimits { MaxHistoryRevisions = 3 };
            await new PostgreSqlStateStore(source, originalLimits).InitializeAsync();

            var limits = originalLimits with { MaxHistoryRevisions = 2, RetainLatestRevisions = 2 };
            var content = new PostgreSqlContentStore(source);
            IDocumentRepository repository = new PostgreSqlStateStore(source, limits, content);
            var service = new CellBridgeDocumentService(new(repository, content, limits));
            var head = (await repository.FindAsync(new DocumentIdentity.Resource(third.ResourceId)))!;
            var request = await StorageTestDocuments.SaveRequestAsync(service, head, MinimalDocx.Create("fourth"));
            var saved = await service.ExecuteAsync(third.ResourceId, DocumentPartitionKind.FileContents, request,
                new Dictionary<string, string>(), TestActor.Value);
            Assert.False(Assert.Single(saved.Response.SubResponses).Status);
            var normalized = Assert.Single((await repository.CaptureRecoveryAsync()).Snapshots);
            Assert.Equal(new ulong[] { 3, 4 }, normalized.ApplicationRevisions.Select(revision => revision.RevisionNumber));
            Assert.DoesNotContain(normalized.ContentReferences, reference => reference.Handle == first.Content);

            var legacyJson = snapshots.Select(DocumentStateJson.Serialize).ToArray();
            var publicFailure = Assert.Throws<StorageQuotaExceededException>(() =>
                DocumentStateJson.Deserialize(legacyJson[^1], strict: true, limits));
            Assert.Equal("history revisions", publicFailure.Budget);
            var withoutRetention = new StorageMaintenance(source, limits with { RetainLatestRevisions = null });
            var maintenanceFailure = await Assert.ThrowsAsync<StorageQuotaExceededException>(() => withoutRetention.CollectOrphansAsync());
            Assert.Equal("history revisions", maintenanceFailure.Budget);

            using var orphanBytes = new MemoryStream([91, 92, 93]);
            var orphan = await content.WriteAsync(orphanBytes);
            var maintenance = new StorageMaintenance(source, limits);
            var dry = await maintenance.CollectOrphansAsync();
            Assert.False(dry.Applied);
            Assert.Equal(snapshots.Length, dry.Snapshots);
            Assert.Equal(1, dry.OrphanObjects);
            Assert.Equal(orphan.Length, dry.OrphanBytes);

            var bounded = new StorageMaintenance(source, limits with
            {
                MaxDecodedGraphMembershipBytes = StorageLimits.GetDecodedGraphMembershipBytes(third) - 1
            });
            var membershipFailure = await Assert.ThrowsAsync<StorageQuotaExceededException>(() =>
                bounded.CollectOrphansAsync(apply: true, quiescent: true));
            Assert.Equal("decoded graph membership bytes", membershipFailure.Budget);
            Assert.Equal(orphanBytes.ToArray(), await content.ReadVerifiedAsync(orphan));

            var applied = await maintenance.CollectOrphansAsync(apply: true, quiescent: true);
            Assert.Equal(dry with { Applied = true, StoredBytes = dry.StoredBytes - orphan.Length }, applied);
            await Assert.ThrowsAsync<StorageCorruptionException>(() => content.OpenReadAsync(orphan).AsTask());
            foreach (var handle in ContentStoreReader.UniqueHandles(snapshots.SelectMany(StorageReferences.Handles)))
                Assert.Equal(await memory.ReadVerifiedAsync(handle), await content.ReadVerifiedAsync(handle));
            await using var rows = source.CreateCommand("SELECT array_agg(state_json ORDER BY state_version) FROM cellbridge_states");
            Assert.Equal(legacyJson, Assert.IsType<string[]>(await rows.ExecuteScalarAsync()));
        });

    [PostgreSqlFact]
    public Task FailedMigrationRollsBackVersionAndState() =>
        EfPostgreSqlMigrationTests.WithEmptyDatabase(async source =>
        {
            var memory = new InMemoryContentStore();
            var state = await LegacyStorageFixture.CreateAsync(memory, "/migration-rollback.docx", MinimalDocx.Create());
            var original = JsonSerializer.Serialize(state);
            await LegacyPostgreSqlFixture.SeedAsync(source, memory, [state], 4, expandedJson: true);
            var restricted = new PostgreSqlStateStore(source, new() { MaxDocumentBytes = 1 });
            await Assert.ThrowsAsync<StorageQuotaExceededException>(() => restricted.InitializeAsync());
            await using (var version = source.CreateCommand("SELECT version FROM cellbridge_schema"))
                Assert.Equal(4, await version.ExecuteScalarAsync());
            await using (var json = source.CreateCommand("SELECT state_json FROM cellbridge_states"))
                Assert.Equal(original, await json.ExecuteScalarAsync());
            await using (var normalized = source.CreateCommand("SELECT to_regclass('cellbridge_repository_heads') IS NULL"))
                Assert.Equal(true, await normalized.ExecuteScalarAsync());
            var content = new PostgreSqlContentStore(source);
            foreach (var handle in StorageReferences.Handles(state).DistinctBy(handle => handle.Key))
                Assert.Equal(await memory.ReadVerifiedAsync(handle), await content.ReadVerifiedAsync(handle));
        });
}
