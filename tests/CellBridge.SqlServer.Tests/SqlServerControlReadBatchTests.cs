using CellBridge.Storage.Abstractions;
using CellBridge.Storage.SqlServer;
using CellBridge.Storage.Tests;
using CellBridge.Tests;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.SqlServer.Tests;

[Collection("SQL Server")]
public sealed class SqlServerControlReadBatchTests(SqlServerFixture fixture)
{
    [Fact]
    public async Task PollReadsControlAndCursorTogetherAndPinsPages()
    {
        var database = await SqlServerDocuments.CreateAsync(fixture);
        await ControlReadBatchScenario.CollaborationSnapshotAsync(database.Provider(),
            interceptors => database.Provider(interceptors).Documents);
    }

    [Fact]
    public async Task ConcurrentPollCatchUpSharesPagesAndPreservesCallerState()
    {
        var database = await SqlServerDocuments.CreateAsync(fixture);
        await ControlReadBatchScenario.ConcurrentCollaborationCatchUpAsync(database.Provider(),
            interceptors => database.Provider(interceptors).Documents);
    }

    [Fact]
    public async Task IdlePollDoesNotWaitForAnUncommittedWriterOrChangeCallerIsolation()
    {
        var database = await SqlServerDocuments.CreateAsync(fixture);
        var provider = database.Provider();
        var head = await CollaborationRepositoryScenario.CreateAsync(provider, SqlServerDocuments.Actor, "isolation");
        var room = CollaborationRepositoryScenario.Start(head, DateTime.UtcNow.AddMinutes(10));
        Assert.True(await CollaborationRepositoryScenario.Repository(provider).TryApplyCollaborationAsync(
            head.ResourceId, head.StateVersion, new(null, room, [], [])));

        await using var connection = new SqlConnection(database.Runtime);
        await connection.OpenAsync();
        await using var isolation = new SqlCommand("""
            SELECT transaction_isolation_level FROM sys.dm_exec_sessions WHERE session_id=@@SPID
            """, connection);
        var prior = await isolation.ExecuteScalarAsync();
        var options = new DbContextOptionsBuilder<SqlServerDocumentDbContext>().UseSqlServer(connection).Options;
        ICollaborationSnapshotRepository reader = new SqlServerStateStore(options);

        await using var blocker = new SqlServerDocumentDbContext(database.Options());
        await using var transaction = await blocker.Database.BeginTransactionAsync();
        Assert.Equal(1, await blocker.Database.ExecuteSqlAsync($"""
            UPDATE cellbridge_documents.repository_collaboration SET Version=Version+1 WHERE ResourceId={head.ResourceId}
            """));
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(5));
        var poll = await reader.ReadCollaborationPollAsync(head.ResourceId, room.Cursor, timeout.Token);
        Assert.Equal(room, poll!.Room.State);
        Assert.Empty(poll.Room.Records);
        Assert.Equal(prior, await isolation.ExecuteScalarAsync());
    }

    [Fact]
    public async Task CoherentBatchPreservesControlRowsReusesPartitionsAndGuardedClock()
    {
        var database = await SqlServerDocuments.CreateAsync(fixture);
        await ControlReadBatchScenario.RunAsync(database.Provider(), interceptors => database.Provider(interceptors).Documents, combinedControlSnapshot: true);
    }
}
