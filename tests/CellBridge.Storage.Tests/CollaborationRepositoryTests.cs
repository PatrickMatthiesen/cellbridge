using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;
using Npgsql;
using static CellBridge.Storage.Tests.CollaborationRepositoryScenario;

namespace CellBridge.Storage.Tests;

public sealed class InMemoryCollaborationRepositoryTests
{
    [Fact]
    public Task CursorAndHeadVersionFenceCompetingWriters() =>
        WithProvider(provider => CompareAndSwapAsync(provider, provider, TestActor.Value));

    [Fact]
    public Task ReplayRetainsTombstonesAndReloadsAllCurrentPages() =>
        WithProvider(provider => ReplayAndReloadAsync(provider, provider, TestActor.Value));

    [Fact]
    public Task ExpiryRenameAndDeleteRemoveOnlyCleanRooms() =>
        WithProvider(provider => ExpiryAndLifecycleAsync(provider, TestActor.Value));

    [Fact]
    public Task OnlyTheOwnerCanDiscardAnAbandonedPendingRoom() =>
        WithProvider(provider => RecoverAbandonedRoomAsync(provider, provider, TestActor.Value));

    [Fact]
    public Task CheckpointPublishesDocumentAndRoomTogether() =>
        WithProvider(provider => CollaborationCheckpointScenario.RunAsync(provider, provider, TestActor.Value,
            (store, id, bytes, key) => PublicationTestPlans.WholeFileAsync(store, id, bytes, key)));

    private static Task WithProvider(Func<StorageProvider, Task> test) => test(StorageTestDocuments.Memory());
}

[Collection("PostgreSQL")]
public sealed class PostgreSqlCollaborationRepositoryTests
{
    [PostgreSqlFact]
    public Task CursorAndHeadVersionFenceCompetingWriters() => RepositoryTestDatabase.WithDatabase(new(), source =>
        CompareAndSwapAsync(Provider(source), Provider(source), TestActor.Value));

    [PostgreSqlFact]
    public Task ReplayRetainsTombstonesAndReloadsAllCurrentPages() => RepositoryTestDatabase.WithDatabase(new(), source =>
        ReplayAndReloadAsync(Provider(source), Provider(source), TestActor.Value));

    [PostgreSqlFact]
    public Task ExpiryRenameAndDeleteRemoveOnlyCleanRooms() => RepositoryTestDatabase.WithDatabase(new(), source =>
        ExpiryAndLifecycleAsync(Provider(source), TestActor.Value));

    [PostgreSqlFact]
    public Task OnlyTheOwnerCanDiscardAnAbandonedPendingRoom() => RepositoryTestDatabase.WithDatabase(new(), source =>
        RecoverAbandonedRoomAsync(Provider(source), Provider(source), TestActor.Value));

    [PostgreSqlFact]
    public Task CheckpointPublishesDocumentAndRoomInOneTransaction() => RepositoryTestDatabase.WithDatabase(new(), async source =>
    {
        var writer = Provider(source);
        await CollaborationCheckpointScenario.RunAsync(writer, Provider(source), TestActor.Value,
            (store, id, bytes, key) => PublicationTestPlans.WholeFileAsync(store, id, bytes, key), PublishAndVerifyAsync);

        async Task<PublicationResult> PublishAndVerifyAsync(PreparedDocumentPublication plan)
        {
            // Record the top-level transaction even when EF runs a write inside a savepoint.
            await using var setup = source.CreateCommand("""
                CREATE TABLE checkpoint_writes (source_table name, transaction_id xid8);
                CREATE FUNCTION record_checkpoint_write() RETURNS trigger LANGUAGE plpgsql AS $$
                BEGIN
                    INSERT INTO checkpoint_writes VALUES (TG_TABLE_NAME, pg_current_xact_id());
                    RETURN NEW;
                END;
                $$;
                CREATE TRIGGER record_head_write AFTER UPDATE ON cellbridge_repository_heads
                    FOR EACH ROW WHEN (OLD."StateVersion" <> NEW."StateVersion")
                    EXECUTE FUNCTION record_checkpoint_write();
                CREATE TRIGGER record_room_write AFTER UPDATE ON cellbridge_repository_collaboration
                    FOR EACH ROW WHEN (OLD."Version" <> NEW."Version")
                    EXECUTE FUNCTION record_checkpoint_write();
                """);
            await setup.ExecuteNonQueryAsync();
            var result = await writer.Documents.PublishAsync(plan);
            Assert.Equal(PublicationStatus.Accepted, result.Status);
            await using var verify = source.CreateCommand("""
                SELECT count(*) = 2 AND count(DISTINCT source_table) = 2 AND count(DISTINCT transaction_id) = 1
                FROM checkpoint_writes
                """);
            Assert.Equal(true, await verify.ExecuteScalarAsync());
            return result;
        }
    });

    private static StorageProvider Provider(NpgsqlDataSource source) =>
        new(new PostgreSqlStateStore(source), new PostgreSqlContentStore(source));
}
