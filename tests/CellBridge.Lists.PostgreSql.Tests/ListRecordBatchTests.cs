using CellBridge.Lists.PostgreSql;
using CellBridge.Tests;
using Microsoft.EntityFrameworkCore;
using Npgsql;

namespace CellBridge.Lists.PostgreSql.Tests;

[Collection("lists-postgresql")]
public sealed class ListRecordBatchTests(ListDatabaseFixture database)
{
    [PostgreSqlFact]
    public async Task PublishesConditionalBatchWithHistoryAndFeed() =>
        await ListRecordBatchScenario.VerifyAsync(database.Engine, await database.NewWorkspaceAsync("record batch"),
            database.AdminActor);

    [PostgreSqlFact]
    public async Task RollsBackFailedBatchAndCoordinatesConcurrentWrites()
    {
        var workspace = await database.NewWorkspaceAsync("record batch rollback");
        await ListRecordBatchScenario.VerifyFailureAndConcurrencyAsync(database.Engine, workspace, database.AdminActor,
            (limits, interceptors) => new PostgreSqlListEngine(new DbContextOptionsBuilder<PostgreSqlListDbContext>()
                .UseNpgsql(database.RuntimeSource!).AddInterceptors(interceptors).Options, limits), Ledger);

        async Task<(long Bytes, long Audits)> Ledger()
        {
            await using var command = database.AdminSource!.CreateCommand("""
                SELECT stored_bytes, audit_count FROM cellbridge_lists.workspaces WHERE workspace_id=$1
                """);
            command.Parameters.Add(new NpgsqlParameter { Value = workspace });
            await using var reader = await command.ExecuteReaderAsync();
            Assert.True(await reader.ReadAsync());
            return (reader.GetInt64(0), reader.GetInt64(1));
        }
    }
}
