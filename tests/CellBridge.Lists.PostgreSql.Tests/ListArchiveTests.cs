using System.Text;
using System.Text.Json.Nodes;
using CellBridge.Lists;
using CellBridge.Lists.PostgreSql;

namespace CellBridge.Lists.PostgreSql.Tests;

[Collection("lists-postgresql")]
public sealed class ListArchiveTests(ListDatabaseFixture database)
{
    [PostgreSqlFact]
    public async Task ArchivedListsHideRecordsHistoryViewsAndCursorsUntilConditionalRecovery()
    {
        var workspace = await database.NewWorkspaceAsync("Archive");
        var actor = database.AdminActor;
        var engine = database.Engine;
        var field = new ListField(Guid.NewGuid(), "Text", ListFieldType.Text);
        var list = await engine.CreateListAsync(actor, workspace,
            new(Guid.Parse("10000000-0000-0000-0000-000000000001"), "Retained", [field]));
        var live = await engine.CreateListAsync(actor, workspace,
            new(Guid.Parse("10000000-0000-0000-0000-000000000002"), "Live", [field]));
        var reader = new ListActor("archive:reader");
        await engine.SetMembershipAsync(actor, workspace, reader.Subject, true, false, false);
        await engine.SetListGrantAsync(actor, workspace, list.Id, reader.Subject, ListAccess.Read);
        var request = new CreateRecordRequest(Guid.NewGuid(), 1, new() { [field.Id.ToString()] = "retained" });
        var row = await engine.CreateRecordAsync(actor, workspace, list.Id, request);
        var deleted = await engine.CreateRecordAsync(actor, workspace, list.Id, request with { Id = Guid.NewGuid() });
        await engine.DeleteRecordAsync(actor, workspace, list.Id, deleted.Id, 1);
        var view = await engine.SaveViewAsync(actor, workspace, list.Id, new(Guid.NewGuid(), "Shared", new(), [field.Id]));
        var first = await engine.GetListsPageAsync(actor, workspace, candidateLimit: 1);
        Assert.Equal(list.Id, Assert.Single(first.Lists).Id);
        Assert.NotNull(first.Continuation);
        Assert.Equal(1, list.LifecycleVersion);
        var condition = new ListLifecycleRequest(1, 1);
        await Failure(ListFailure.NotFound, () => engine.ArchiveListAsync(reader, workspace, list.Id, condition));
        await Failure(ListFailure.Conflict, () => engine.ArchiveListAsync(actor, workspace, list.Id, new(2, 1)));
        var bytes = await database.GetWorkspaceBytesAsync(workspace);
        var limitedAudit = new PostgreSqlListEngine(database.RuntimeSource!, new ListLimits
            { MaxAuditEvents = (await engine.GetAuditAsync(actor, workspace)).Count });
        await Failure(ListFailure.Limit, () => limitedAudit.ArchiveListAsync(actor, workspace, list.Id, condition));
        Assert.Equal(bytes, await database.GetWorkspaceBytesAsync(workspace));
        Assert.Equal(1, (await engine.GetListAsync(actor, workspace, list.Id)).LifecycleVersion);

        var archived = await engine.ArchiveListAsync(actor, workspace, list.Id, condition);
        Assert.Equal(2, archived.LifecycleVersion);
        Assert.Equal(bytes + AuditBytes(actor, "list.archive"), await database.GetWorkspaceBytesAsync(workspace));
        Assert.Equal(live.Id, Assert.Single((await engine.GetListsPageAsync(actor, workspace, first.Continuation, 1)).Lists).Id);
        Assert.Equal(live.Id, Assert.Single(await engine.GetListsAsync(actor, workspace)).Id);
        Assert.Equal(archived, Assert.Single((await engine.GetArchivedListsPageAsync(actor, workspace)).Lists));
        Assert.Empty((await engine.GetArchivedListsPageAsync(reader, workspace)).Lists);
        await Failure(ListFailure.Validation, () => engine.GetArchivedListsPageAsync(actor, workspace, first.Continuation));
        await Failure(ListFailure.NotFound, () => engine.GetListAsync(actor, workspace, list.Id));
        await Failure(ListFailure.NotFound, () => engine.GetWriteDefinitionAsync(actor, workspace, list.Id));
        await Failure(ListFailure.NotFound, () => engine.GetExportVersionAsync(actor, workspace, list.Id));
        await Failure(ListFailure.NotFound, () => engine.GetRecordAsync(actor, workspace, list.Id, row.Id));
        await Failure(ListFailure.NotFound, () => engine.QueryAsync(actor, workspace, list.Id, new(AfterRecordId: row.Id)));
        await Failure(ListFailure.NotFound, () => engine.CreateRecordAsync(actor, workspace, list.Id, request));
        await Failure(ListFailure.NotFound, () => engine.UpdateRecordAsync(actor, workspace, list.Id, row.Id, new(1, 1, [])));
        await Failure(ListFailure.NotFound, () => engine.DeleteRecordAsync(actor, workspace, list.Id, row.Id, 1));
        await Failure(ListFailure.NotFound, () => engine.GetRecordHistoryAsync(actor, workspace, list.Id, deleted.Id));
        await Failure(ListFailure.NotFound, () => engine.GetRecordRevisionAsync(actor, workspace, list.Id, deleted.Id, 1));
        await Failure(ListFailure.NotFound, () => engine.GetDeletedRecordsAsync(actor, workspace, list.Id));
        await Failure(ListFailure.NotFound, () => engine.RestoreRecordAsync(actor, workspace, list.Id, deleted.Id, new(1, 2, 1)));
        await Failure(ListFailure.NotFound, () => engine.GetViewsAsync(actor, workspace, list.Id));
        await Failure(ListFailure.NotFound, () => engine.PublishSchemaAsync(actor, workspace, list.Id, new(1, list.Name, [field])));
        await Failure(ListFailure.Conflict, () => engine.CreateListAsync(actor, workspace, new(list.Id, "Same ID", [field])));
        var limitedLists = new PostgreSqlListEngine(database.RuntimeSource!, new ListLimits { MaxLists = 2 });
        await Failure(ListFailure.Limit, () => limitedLists.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Third", [])));

        var recovery = new ListLifecycleRequest(1, 2);
        await Failure(ListFailure.NotFound, () => engine.RestoreListAsync(reader, workspace, list.Id, recovery));
        var restored = await engine.RestoreListAsync(actor, workspace, list.Id, recovery);
        Assert.Equal((list.Id, list.SchemaVersion, 3L), (restored.Id, restored.SchemaVersion, restored.LifecycleVersion));
        Assert.Equal(view.Id, Assert.Single(await engine.GetViewsAsync(reader, workspace, list.Id)).Id);
        Assert.Equal(row.Number, (await engine.GetRecordAsync(reader, workspace, list.Id, row.Id)).Number);
        Assert.Equal(deleted.Id, Assert.Single((await engine.GetDeletedRecordsAsync(reader, workspace, list.Id)).Records).Id);
        Assert.Equal(deleted.Id, (await engine.GetRecordRevisionAsync(reader, workspace, list.Id, deleted.Id, 1)).Id);
        Assert.Equal(row with { Replayed = true }, await engine.CreateRecordAsync(actor, workspace, list.Id, request));
        Assert.Equal(bytes + AuditBytes(actor, "list.archive") + AuditBytes(actor, "list.restore"),
            await database.GetWorkspaceBytesAsync(workspace));
        await Failure(ListFailure.Conflict, () => engine.ArchiveListAsync(actor, workspace, list.Id, condition));
        Assert.Equal(new[] { ("list.restore", 3L), ("list.archive", 2L) },
            (await engine.GetAuditAsync(actor, workspace)).Where(row => row.Action is "list.archive" or "list.restore")
                .Select(row => (row.Action, row.Revision!.Value)));
    }

    [PostgreSqlFact]
    public async Task ArchivedReferenceGraphsRetainEdgesAndRecoverInDependencyOrder()
    {
        var workspace = await database.NewWorkspaceAsync("Archive references");
        var actor = database.AdminActor;
        var engine = database.Engine;
        var target = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Target", []));
        var field = new ListField(Guid.NewGuid(), "Target", ListFieldType.Reference, ReferenceListId: target.Id);
        var source = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Source", [field]));
        var unlinked = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Unlinked", [field]));
        var destination = await engine.CreateRecordAsync(actor, workspace, target.Id, new(Guid.NewGuid(), 1, new()));
        var request = new CreateRecordRequest(Guid.NewGuid(), 1, new JsonObject { [field.Id.ToString()] = destination.Id.ToString() });
        var origin = await engine.CreateRecordAsync(actor, workspace, source.Id, request);

        await Failure(ListFailure.Conflict, () => engine.ArchiveListAsync(actor, workspace, target.Id, new(1, 1)));
        await engine.ArchiveListAsync(actor, workspace, source.Id, new(1, 1));
        await engine.ArchiveListAsync(actor, workspace, target.Id, new(1, 1));
        await Failure(ListFailure.NotFound, () => engine.CreateRecordAsync(actor, workspace, unlinked.Id, request));
        await Failure(ListFailure.NotFound, () => engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Blocked", [field])));
        await Failure(ListFailure.NotFound, () => engine.ResolveReferenceAsync(actor, workspace, unlinked.Id, origin.Id, field.Id));
        await Failure(ListFailure.Conflict, () => engine.RestoreListAsync(actor, workspace, source.Id, new(1, 2)));
        await engine.RestoreListAsync(actor, workspace, target.Id, new(1, 2));
        await engine.RestoreListAsync(actor, workspace, source.Id, new(1, 2));
        Assert.Equal(destination.Id, (await engine.ResolveReferenceAsync(actor, workspace, source.Id, origin.Id, field.Id)).RecordId);
    }

    private static long AuditBytes(ListActor actor, string action) =>
        96 + Encoding.UTF8.GetByteCount(actor.Subject) + Encoding.UTF8.GetByteCount(action);

    private static async Task Failure(ListFailure expected, Func<Task> operation) =>
        Assert.Equal(expected, (await Assert.ThrowsAsync<ListException>(operation)).Failure);
}
