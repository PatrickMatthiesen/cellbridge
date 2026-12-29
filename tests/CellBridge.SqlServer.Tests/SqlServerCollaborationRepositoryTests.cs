using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.Tests;
using static CellBridge.Storage.Tests.CollaborationRepositoryScenario;

namespace CellBridge.SqlServer.Tests;

[Collection("SQL Server")]
public sealed class SqlServerCollaborationRepositoryTests(SqlServerFixture fixture)
{
    [Fact]
    public async Task CursorAndHeadVersionFenceCompetingWriters()
    {
        var database = await SqlServerDocuments.CreateAsync(fixture);
        await CompareAndSwapAsync(database.Provider(), database.Provider(), SqlServerDocuments.Actor);
    }

    [Fact]
    public async Task ReplayRetainsTombstonesAndReloadsAllCurrentPages()
    {
        var database = await SqlServerDocuments.CreateAsync(fixture);
        await ReplayAndReloadAsync(database.Provider(), database.Provider(), SqlServerDocuments.Actor);
    }

    [Fact]
    public async Task ExpiryRenameAndDeleteRemoveOnlyCleanRooms()
    {
        var database = await SqlServerDocuments.CreateAsync(fixture);
        await ExpiryAndLifecycleAsync(database.Provider(), SqlServerDocuments.Actor);
    }

    [Fact]
    public async Task OnlyTheOwnerCanDiscardAnAbandonedPendingRoom()
    {
        var database = await SqlServerDocuments.CreateAsync(fixture);
        await RecoverAbandonedRoomAsync(database.Provider(), database.Provider(), SqlServerDocuments.Actor);
    }

    [Fact]
    public async Task CheckpointPublishesDocumentAndRoomTogether()
    {
        var database = await SqlServerDocuments.CreateAsync(fixture);
        await CollaborationCheckpointScenario.RunAsync(database.Provider(), database.Provider(), SqlServerDocuments.Actor, PrepareAsync);
    }

    private static async Task<PreparedDocumentPublication> PrepareAsync(StorageProvider provider, Guid id, byte[] bytes, string key)
    {
        var capture = new CapturePublication(provider.Documents);
        var service = new CellBridgeDocumentService(new(capture, provider.Content, provider.Limits));
        using var stream = new MemoryStream(bytes);
        var captured = await Assert.ThrowsAsync<PublicationPrepared>(() =>
            service.SaveWholeFileAsync(id, stream, key, SqlServerDocuments.Actor, "host").AsTask());
        return captured.Plan;
    }

    private sealed class CapturePublication(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        public override ValueTask<PublicationResult> PublishAsync(PreparedDocumentPublication publication, CancellationToken ct = default) =>
            throw new PublicationPrepared(publication);
    }

    private sealed class PublicationPrepared(PreparedDocumentPublication plan) : Exception
    {
        internal PreparedDocumentPublication Plan { get; } = plan;
    }
}
