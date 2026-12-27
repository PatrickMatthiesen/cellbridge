using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;
using CellBridge.TestFixtures;

namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
public sealed class StorageInitializationTests
{
    [PostgreSqlFact]
    public Task PreviousVersionIsRejectedWithoutChangingDocuments() => RejectSchemaAsync(11);

    [PostgreSqlFact]
    public Task Version2IsRejectedWithoutChangingDocuments() => RejectSchemaAsync(2);

    [PostgreSqlFact]
    public Task FutureVersionIsRejectedWithoutChangingDocuments() => RejectSchemaAsync(99);

    [PostgreSqlFact]
    public Task VersionOneWithoutNormalizedStorageRejectsSetupAndHealthBeforeWrites() =>
        EfPostgreSqlMigrationTests.WithInitializedDatabaseAsync(new(), async source =>
        {
            await using (var change = source.CreateCommand("""
                ALTER TABLE cellbridge_repository_package_indexes RENAME TO unavailable_indexes;
                DELETE FROM "__CellBridgeDocumentMigrationsHistory";
                """))
                await change.ExecuteNonQueryAsync();
            var states = new PostgreSqlStateStore(source);
            var provider = new StorageProvider(states, new PostgreSqlContentStore(source));
            await Assert.ThrowsAsync<StorageUnavailableException>(() => states.InitializeAsync());
            await Assert.ThrowsAsync<StorageUnavailableException>(() => provider.CheckHealthAsync().AsTask());
            await using var verify = source.CreateCommand("""
                SELECT (SELECT count(*) FROM cellbridge_objects) +
                       (SELECT count(*) FROM "__CellBridgeDocumentMigrationsHistory")
                """);
            Assert.Equal(0L, await verify.ExecuteScalarAsync());
        });

    private static Task RejectSchemaAsync(int schemaVersion) =>
        EfPostgreSqlMigrationTests.WithInitializedDatabaseAsync(new(), async source =>
        {
            var states = new PostgreSqlStateStore(source);
            var provider = new StorageProvider(states, new PostgreSqlContentStore(source));
            var document = (await new CellBridgeDocumentService(provider).CreateAsync(
                "/shared/existing.docx", MinimalDocx.Create(), TestActor.Value))!;
            await using (var change = source.CreateCommand("UPDATE cellbridge_schema SET version=$1"))
            {
                change.Parameters.AddWithValue(schemaVersion);
                await change.ExecuteNonQueryAsync();
            }
            await Assert.ThrowsAsync<StorageUnavailableException>(() => states.InitializeAsync());
            await using (var version = source.CreateCommand("SELECT version FROM cellbridge_schema"))
                Assert.Equal(schemaVersion, await version.ExecuteScalarAsync());
            await using var snapshot = source.CreateCommand("SELECT \"Json\" FROM cellbridge_repository_heads WHERE \"ResourceId\"=$1");
            snapshot.Parameters.AddWithValue(document.ResourceId);
            Assert.Equal(JsonSerializer.Serialize(document), await snapshot.ExecuteScalarAsync());
        });

    [PostgreSqlFact]
    public Task RepeatedInitializationPreservesCurrentOwnershipAndContent() =>
        EfPostgreSqlMigrationTests.WithInitializedDatabaseAsync(new(), async source =>
        {
            var states = new PostgreSqlStateStore(source);
            var provider = new StorageProvider(states, new PostgreSqlContentStore(source));
            var document = (await new CellBridgeDocumentService(provider).CreateAsync(
                "/shared/current.docx", MinimalDocx.Create(), TestActor.Value))!;
            await states.InitializeAsync();
            var after = await provider.Documents.FindAsync(new DocumentIdentity.Resource(document.ResourceId));
            Assert.Equal(JsonSerializer.Serialize(document), JsonSerializer.Serialize(after));
            await using var version = source.CreateCommand("SELECT version FROM cellbridge_schema");
            Assert.Equal(1, await version.ExecuteScalarAsync());
        });

}
