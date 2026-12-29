using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;
using CellBridge.TestFixtures;
using Npgsql;

namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
public sealed class StorageInitializationTests
{
    [PostgreSqlFact]
    public Task SetupCommandInitializesAnEmptyDatabaseAndRejectsFutureVersions() =>
        EfPostgreSqlMigrationTests.WithEmptyDatabase(async source =>
        {
            var admin = new NpgsqlConnectionStringBuilder(Environment.GetEnvironmentVariable("ConnectionStrings__cellbridge")!)
                { Database = new NpgsqlConnectionStringBuilder(source.ConnectionString).Database };
            var settings = new Dictionary<string, string>
            {
                ["Storage__Provider"] = "PostgreSql", ["ConnectionStrings__cellbridge"] = admin.ConnectionString,
            };
            await DocumentSetupCommand.RunAsync(settings);
            await DocumentSetupCommand.RunAsync(settings);
            await new StorageProvider(new PostgreSqlStateStore(source), new PostgreSqlContentStore(source)).CheckHealthAsync();
            await using (var change = source.CreateCommand("UPDATE cellbridge_schema SET version=3"))
                await change.ExecuteNonQueryAsync();
            await DocumentSetupCommand.RunAsync(settings, expectSuccess: false);
            await using var verify = source.CreateCommand("SELECT version FROM cellbridge_schema");
            Assert.Equal(3, await verify.ExecuteScalarAsync());
        });

    [PostgreSqlFact]
    public Task PreviousVersionIsRejectedWithoutChangingDocuments() => RejectSchemaAsync(11);

    [PostgreSqlFact]
    public Task VersionOneMarkerWithCurrentMigrationHistoryIsRejectedWithoutChangingDocuments() => RejectSchemaAsync(1);

    [PostgreSqlFact]
    public Task FutureVersionIsRejectedWithoutChangingDocuments() => RejectSchemaAsync(99);

    [PostgreSqlFact]
    public Task MissingNormalizedTableRejectsSetupAndHealthBeforeWrites() =>
        EfPostgreSqlMigrationTests.WithInitializedDatabaseAsync(new(), async source =>
        {
            await using (var change = source.CreateCommand("""
                ALTER TABLE cellbridge_repository_package_indexes RENAME TO unavailable_indexes;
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
            Assert.Equal(2L, await verify.ExecuteScalarAsync());
        });

    [PostgreSqlFact]
    public Task MissingSchemaVersionRejectsSetupAndHealth() =>
        RejectSchemaChangeAsync("DELETE FROM cellbridge_schema", "SELECT count(*) FROM cellbridge_schema", 0L);

    [Theory]
    [InlineData("cellbridge_objects", "cellbridge_objects_length_check")]
    [InlineData("cellbridge_chunks", "cellbridge_chunks_ordinal_check")]
    [InlineData("cellbridge_chunks", "cellbridge_chunks_length_check")]
    public Task MissingContentConstraintRejectsSetupAndHealth(string table, string constraint) => RejectSchemaChangeAsync(
        $"ALTER TABLE {table} DROP CONSTRAINT {constraint}",
        $"SELECT count(*) FROM pg_constraint WHERE conrelid = '{table}'::regclass AND conname = '{constraint}'", 0L);

    [PostgreSqlFact]
    public Task UnvalidatedContentConstraintRejectsSetupAndHealth() => RejectSchemaChangeAsync(
        """
        ALTER TABLE cellbridge_objects DROP CONSTRAINT cellbridge_objects_length_check;
        ALTER TABLE cellbridge_objects ADD CONSTRAINT cellbridge_objects_length_check CHECK (length >= 0) NOT VALID;
        """,
        """
        SELECT count(*) FROM pg_constraint WHERE conrelid = 'cellbridge_objects'::regclass
            AND conname = 'cellbridge_objects_length_check' AND NOT convalidated
        """, 1L);

    [PostgreSqlFact]
    public Task InvertedPendingIndexRejectsSetupAndHealth() => RejectSchemaChangeAsync(
        """
        DROP INDEX "IX_repository_references_pending";
        CREATE INDEX "IX_repository_references_pending" ON cellbridge_repository_references ("IsPending") WHERE "IsPending" = false;
        """,
        """
        SELECT count(*) FROM pg_index WHERE indexrelid = '"IX_repository_references_pending"'::regclass
            AND pg_get_expr(indpred, indrelid) = '("IsPending" = false)'
        """, 1L);

    private static Task RejectSchemaChangeAsync(string changeSql, string checkSql, long expected) =>
        EfPostgreSqlMigrationTests.WithInitializedDatabaseAsync(new(), async source =>
        {
            await using (var change = source.CreateCommand(changeSql))
                await change.ExecuteNonQueryAsync();
            var states = new PostgreSqlStateStore(source);
            var provider = new StorageProvider(states, new PostgreSqlContentStore(source));
            await Assert.ThrowsAsync<StorageUnavailableException>(() => states.InitializeAsync());
            await Assert.ThrowsAsync<StorageUnavailableException>(() => provider.CheckHealthAsync().AsTask());
            await using var check = source.CreateCommand(checkSql);
            Assert.Equal(expected, await check.ExecuteScalarAsync());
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
            await Assert.ThrowsAsync<StorageUnavailableException>(() => provider.CheckHealthAsync().AsTask());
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
            Assert.Equal(2, await version.ExecuteScalarAsync());
        });

}
