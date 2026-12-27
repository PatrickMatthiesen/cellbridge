using System.Text.Json.Nodes;
using CellBridge.Lists;

namespace CellBridge.Tests;

internal static class ListChangeScenario
{
    public static async Task VerifyAsync(IListEngine engine, Guid workspace, ListActor owner)
    {
        var feed = Assert.IsAssignableFrom<IListChangeFeed>(engine);
        var history = Assert.IsAssignableFrom<IListRecordHistory>(engine);
        var field = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text);
        var list = await engine.CreateListAsync(owner, workspace, new(Guid.NewGuid(), "Projects", [field]));
        var other = await engine.CreateListAsync(owner, workspace, new(Guid.NewGuid(), "Private", [field]));
        var reader = new ListActor("feed:reader");
        await engine.SetMembershipAsync(owner, workspace, reader.Subject, true, false, false);
        await engine.SetListGrantAsync(owner, workspace, list.Id, reader.Subject, ListAccess.Read);
        var initial = await Read(null);
        Assert.Empty(initial.Changes);
        Assert.False(initial.HasMore);
        var idle = await Read(initial.Checkpoint);
        Assert.Empty(idle.Changes);
        Assert.Equal(initial.Checkpoint, idle.Checkpoint);
        Assert.NotNull(idle.Checkpoint);
        await Failure(ListFailure.NotFound, () => feed.ReadListChangesAsync(reader, workspace, other.Id));
        await Failure(ListFailure.Validation, () => feed.ReadListChangesAsync(owner, workspace, list.Id, idle.Checkpoint));
        await Failure(ListFailure.Validation, () => feed.ReadListChangesAsync(reader, workspace, list.Id, idle.Checkpoint, 101));
        await Failure(ListFailure.Validation, () => feed.ReadListChangesAsync(reader, workspace, other.Id, idle.Checkpoint));
        Assert.True((await Read(idle.Checkpoint! with { Position = long.MaxValue })).ResetRequired);

        var request = new CreateRecordRequest(Guid.NewGuid(), 1, new JsonObject { [field.Id.ToString()] = "original" });
        await engine.CreateRecordAsync(owner, workspace, other.Id, request with { Id = Guid.NewGuid() });
        Assert.Empty((await Read(idle.Checkpoint)).Changes);
        await engine.CreateRecordAsync(owner, workspace, list.Id, request);
        Assert.True((await engine.CreateRecordAsync(owner, workspace, list.Id, request)).Replayed);
        await engine.UpdateRecordAsync(owner, workspace, list.Id, request.Id,
            new(1, 1, [new(field.Id, JsonValue.Create("updated"))]));
        await engine.PublishSchemaAsync(owner, workspace, list.Id, new(1, "Projects renamed", [field]));
        await engine.DeleteRecordAsync(owner, workspace, list.Id, request.Id, 2);

        var first = await Read(initial.Checkpoint);
        Assert.True(first.HasMore);
        Assert.Equal(["record.create", "record.update"], first.Changes.Select(e => e.Kind));
        Assert.Equal([1L, 2L], first.Changes.Select(e => e.Revision!.Value));
        Assert.All(first.Changes, change => Assert.Equal(request.Id, change.RecordId));
        await history.RestoreRecordAsync(owner, workspace, list.Id, request.Id, new(1, 3, 2));
        var second = await Read(first.Checkpoint);
        Assert.True(second.HasMore);
        Assert.Equal(["schema.publish", "record.delete"], second.Changes.Select(e => e.Kind));
        Assert.Null(second.Changes[0].RecordId);
        Assert.Equal(3, second.Changes[1].Revision);
        var third = await Read(second.Checkpoint);
        Assert.False(third.HasMore);
        Assert.Equal("record.restore", Assert.Single(third.Changes).Kind);
        Assert.Equal(4, third.Changes[0].Revision);
        Assert.Empty((await Read(third.Checkpoint)).Changes);

        await engine.SetListGrantAsync(owner, workspace, list.Id, reader.Subject, ListAccess.None);
        await Failure(ListFailure.NotFound, () => Read(third.Checkpoint));
        await engine.CreateRecordAsync(owner, workspace, list.Id, request with { Id = Guid.NewGuid(), SchemaVersion = 2 });
        await engine.SetListGrantAsync(owner, workspace, list.Id, reader.Subject, ListAccess.Read);
        // The authorization change is beyond the size of the first page. No page from
        // this interval may be returned before the caller re-establishes the baseline.
        var oldPage = await Read(initial.Checkpoint);
        Assert.True(oldPage.ResetRequired);
        Assert.Null(oldPage.Checkpoint);
        Assert.Empty(oldPage.Changes);
        var reset = await Read(third.Checkpoint);
        Assert.True(reset.ResetRequired);
        Assert.Null(reset.Checkpoint);
        Assert.Empty(reset.Changes);
        var fresh = await Read(null);
        Assert.Empty(fresh.Changes);
        Assert.False(fresh.ResetRequired);
        var audit = await engine.GetAuditAsync(owner, workspace);
        await Read(fresh.Checkpoint);
        Assert.Equal(audit.Select(e => e.Id), (await engine.GetAuditAsync(owner, workspace)).Select(e => e.Id));

        await engine.SetMembershipAsync(owner, workspace, reader.Subject, true, true, false);
        var afterMembership = await Read(fresh.Checkpoint);
        Assert.True(afterMembership.ResetRequired);
        Assert.Null(afterMembership.Checkpoint);
        Assert.Empty(afterMembership.Changes);
        fresh = await Read(null);

        var archive = Assert.IsAssignableFrom<IListArchive>(engine);
        var archived = await archive.ArchiveListAsync(owner, workspace, list.Id, new(2, list.LifecycleVersion));
        await Failure(ListFailure.NotFound, () => Read(null));
        await Failure(ListFailure.NotFound, () => Read(fresh.Checkpoint));
        await archive.RestoreListAsync(owner, workspace, list.Id, new(2, archived.LifecycleVersion));
        var afterRestore = await Read(fresh.Checkpoint);
        Assert.True(afterRestore.ResetRequired);
        Assert.Null(afterRestore.Checkpoint);
        Assert.Empty(afterRestore.Changes);
        Assert.False((await Read(null)).ResetRequired);

        Task<ListChangePage> Read(ListChangeCheckpoint? checkpoint) =>
            feed.ReadListChangesAsync(reader, workspace, list.Id, checkpoint, 2);
        static async Task Failure(ListFailure failure, Func<Task> invoke) =>
            Assert.Equal(failure, (await Assert.ThrowsAsync<ListException>(invoke)).Failure);
    }
}
