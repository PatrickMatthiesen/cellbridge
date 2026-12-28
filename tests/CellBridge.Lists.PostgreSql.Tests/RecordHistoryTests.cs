using System.Text.Json.Nodes;
using CellBridge.Lists;
using CellBridge.Lists.PostgreSql;

namespace CellBridge.Lists.PostgreSql.Tests;

[Collection("lists-postgresql")]
public sealed class RecordHistoryTests(ListDatabaseFixture database)
{
    [PostgreSqlFact]
    public async Task HistoryAndRecoveryPreserveIdentityAndRequireCurrentAccess()
    {
        var workspace = await database.NewWorkspaceAsync("record history");
        var engine = database.Engine;
        var actor = database.AdminActor;
        var field = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text);
        var list = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Rows", [field]));
        var key = field.Id.ToString("D");
        var request = new CreateRecordRequest(Guid.NewGuid(), 1, new JsonObject { [key] = "original" });
        var created = await engine.CreateRecordAsync(actor, workspace, list.Id, request);
        var original = await engine.GetRecordRevisionAsync(actor, workspace, list.Id, request.Id, 1);
        await engine.UpdateRecordAsync(actor, workspace, list.Id, request.Id,
            new(1, 1, [new(field.Id, JsonValue.Create("updated"))]));
        var first = await engine.GetRecordHistoryAsync(actor, workspace, list.Id, request.Id, limit: 1);
        Assert.False(first.IsDeleted);
        Assert.Equal(2, first.CurrentRevision);
        Assert.Equal(2, Assert.Single(first.Revisions).Revision);
        var second = await engine.GetRecordHistoryAsync(actor, workspace, list.Id, request.Id, first.NextBeforeRevision, 1);
        Assert.Equal(1, Assert.Single(second.Revisions).Revision);
        Assert.Null(second.NextBeforeRevision);

        var added = new ListField(Guid.NewGuid(), "Notes", ListFieldType.Text);
        await engine.PublishSchemaAsync(actor, workspace, list.Id, new(1, list.Name, [field, added]));
        await engine.DeleteRecordAsync(actor, workspace, list.Id, request.Id, 2);
        var other = await engine.CreateRecordAsync(actor, workspace, list.Id, request with { Id = Guid.NewGuid(), SchemaVersion = 2 });
        await engine.DeleteRecordAsync(actor, workspace, list.Id, other.Id, 1);
        await Failure(ListFailure.NotFound, () => engine.GetRecordAsync(actor, workspace, list.Id, request.Id));
        Assert.Empty((await engine.QueryAsync(actor, workspace, list.Id, new ListQuery())).Records);
        var deleted = await engine.GetDeletedRecordsAsync(actor, workspace, list.Id, limit: 1);
        Assert.Equal((request.Id, created.Number, 3L), (deleted.Records[0].Id, deleted.Records[0].Number, deleted.Records[0].Revision));
        var next = await engine.GetDeletedRecordsAsync(actor, workspace, list.Id, deleted.NextAfterNumber, 1);
        Assert.Equal(other.Id, Assert.Single(next.Records).Id);
        Assert.Null(next.NextAfterNumber);
        var history = await engine.GetRecordHistoryAsync(actor, workspace, list.Id, request.Id);
        Assert.True(history.IsDeleted);
        Assert.Equal(3, history.CurrentRevision);
        Assert.Equal(new long[] { 2, 1 }, history.Revisions.Select(row => row.Revision));
        await Failure(ListFailure.NotFound, () => engine.GetRecordRevisionAsync(actor, workspace, list.Id, request.Id, 3));
        Assert.Equal(created with { Replayed = true }, await engine.CreateRecordAsync(actor, workspace, list.Id, request));

        var reader = new ListActor("history:reader");
        await engine.SetMembershipAsync(actor, workspace, reader.Subject, true, false, false);
        await engine.SetListGrantAsync(actor, workspace, list.Id, reader.Subject, ListAccess.Read);
        Assert.True((await engine.GetRecordHistoryAsync(reader, workspace, list.Id, request.Id)).IsDeleted);
        await Failure(ListFailure.NotFound, () => engine.RestoreRecordAsync(reader, workspace, list.Id, request.Id, new(1, 3, 2)));
        await engine.SetListGrantAsync(actor, workspace, list.Id, reader.Subject, ListAccess.Write);
        await Failure(ListFailure.NotFound, () => engine.GetDeletedRecordsAsync(reader, workspace, list.Id));
        await Failure(ListFailure.NotFound, () => engine.GetRecordRevisionAsync(reader, workspace, list.Id, request.Id, 1));
        await Failure(ListFailure.NotFound, () => engine.RestoreRecordAsync(reader, workspace, list.Id, request.Id, new(1, 3, 2)));
        await Failure(ListFailure.Conflict, () => engine.RestoreRecordAsync(actor, workspace, list.Id, request.Id, new(1, 2, 2)));
        await Failure(ListFailure.Conflict, () => engine.RestoreRecordAsync(actor, workspace, list.Id, request.Id, new(1, 3, 1)));
        var restored = await engine.RestoreRecordAsync(actor, workspace, list.Id, request.Id, new(1, 3, 2));
        Assert.Equal((request.Id, created.Number, 4L, 2L), (restored.Id, restored.Number, restored.Revision, restored.SchemaVersion));
        Assert.Equal((original.CreatedUtc, original.CreatedBy), (restored.CreatedUtc, restored.CreatedBy));
        Assert.Equal("original", restored.Values[key]!.GetValue<string>());
        Assert.Equal(other.Id, Assert.Single((await engine.GetDeletedRecordsAsync(actor, workspace, list.Id)).Records).Id);

        var rewritten = await engine.RestoreRecordAsync(actor, workspace, list.Id, request.Id, new(2, 4, 2));
        Assert.Equal(5, rewritten.Revision);
        Assert.Equal("updated", rewritten.Values[key]!.GetValue<string>());
        Assert.Equal("original", (await engine.GetRecordRevisionAsync(actor, workspace, list.Id, request.Id, 4)).Values[key]!.GetValue<string>());
        await using var hidden = database.RuntimeSource!.CreateCommand("""
            SELECT (SELECT count(*) FROM cellbridge_lists.record_revisions) +
                   (SELECT count(*) FROM cellbridge_lists.deleted_records)
            """);
        Assert.Equal(0L, await hidden.ExecuteScalarAsync());
    }

    [PostgreSqlFact]
    public async Task RecoveryRevalidatesReferencesAndSerializesCompetingRestores()
    {
        var workspace = await database.NewWorkspaceAsync("reference recovery");
        var engine = database.Engine;
        var actor = database.AdminActor;
        var target = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Target", []));
        var reference = new ListField(Guid.NewGuid(), "Link", ListFieldType.Reference, ReferenceListId: target.Id);
        var source = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Source", [reference]));
        var targetRecord = await engine.CreateRecordAsync(actor, workspace, target.Id, new(Guid.NewGuid(), 1, []));
        var sourceRecord = await engine.CreateRecordAsync(actor, workspace, source.Id, new(Guid.NewGuid(), 1,
            new JsonObject { [reference.Id.ToString("D")] = targetRecord.Id.ToString("D") }));

        await Failure(ListFailure.Conflict, () => engine.DeleteRecordAsync(actor, workspace, target.Id, targetRecord.Id, 1));
        Assert.Empty((await engine.GetDeletedRecordsAsync(actor, workspace, target.Id)).Records);
        await engine.DeleteRecordAsync(actor, workspace, source.Id, sourceRecord.Id, 1);
        await engine.DeleteRecordAsync(actor, workspace, target.Id, targetRecord.Id, 1);
        await Failure(ListFailure.Validation, () => engine.RestoreRecordAsync(actor, workspace, source.Id, sourceRecord.Id, new(1, 2, 1)));
        Assert.Equal(2, Assert.Single((await engine.GetDeletedRecordsAsync(actor, workspace, source.Id)).Records).Revision);
        await engine.RestoreRecordAsync(actor, workspace, target.Id, targetRecord.Id, new(1, 2, 1));

        var results = await Task.WhenAll(RestoreAsync(), RestoreAsync());
        Assert.Equal(1, results.Count(result => result is null));
        Assert.Equal(ListFailure.Conflict, Assert.Single(results.OfType<ListFailure>()));
        var restored = await engine.GetRecordAsync(actor, workspace, source.Id, sourceRecord.Id);
        Assert.Equal(3, restored.Revision);
        Assert.Equal(targetRecord.Id, (await engine.ResolveReferenceAsync(actor, workspace, source.Id, sourceRecord.Id, reference.Id)).RecordId);
        await Failure(ListFailure.Conflict, () => engine.DeleteRecordAsync(actor, workspace, target.Id, targetRecord.Id, 3));

        async Task<ListFailure?> RestoreAsync()
        {
            try
            {
                await engine.RestoreRecordAsync(actor, workspace, source.Id, sourceRecord.Id, new(1, 2, 1));
                return null;
            }
            catch (ListException exception) { return exception.Failure; }
        }
    }

    [PostgreSqlFact]
    public async Task RecoveryRebuildsAReferenceToTheRecordBeingRestored()
    {
        var workspace = await database.NewWorkspaceAsync("self-reference recovery");
        var engine = database.Engine;
        var actor = database.AdminActor;
        var list = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Rows", []));
        var record = await engine.CreateRecordAsync(actor, workspace, list.Id, new(Guid.NewGuid(), 1, []));
        var self = new ListField(Guid.NewGuid(), "Self", ListFieldType.Reference, ReferenceListId: list.Id);
        await engine.PublishSchemaAsync(actor, workspace, list.Id, new(1, list.Name, [self]));
        await engine.UpdateRecordAsync(actor, workspace, list.Id, record.Id,
            new(1, 2, [new(self.Id, JsonValue.Create(record.Id.ToString("D")))]));
        await engine.DeleteRecordAsync(actor, workspace, list.Id, record.Id, 2);

        var restored = await engine.RestoreRecordAsync(actor, workspace, list.Id, record.Id, new(2, 3, 2));
        Assert.Equal(4, restored.Revision);
        Assert.Equal(record.Id, (await engine.ResolveReferenceAsync(actor, workspace, list.Id, record.Id, self.Id)).RecordId);
    }

    [PostgreSqlFact]
    public async Task RetentionPrunesOldSnapshotsAndQuotaRejectionPreservesTheCurrentRecord()
    {
        var workspace = await database.NewWorkspaceAsync("history retention");
        var actor = database.AdminActor;
        var engine = database.Engine;
        var list = await engine.CreateListAsync(actor, workspace,
            new(Guid.NewGuid(), "Rows", [new(Guid.NewGuid(), "Optional", ListFieldType.Text)]));
        var record = await engine.CreateRecordAsync(actor, workspace, list.Id, new(Guid.NewGuid(), 1, []));
        var bytes = await database.GetWorkspaceBytesAsync(workspace);
        var limited = new PostgreSqlListEngine(database.RuntimeSource!, new ListLimits { MaxWorkspaceBytes = bytes });
        await Failure(ListFailure.Limit, () => limited.DeleteRecordAsync(actor, workspace, list.Id, record.Id, 1));
        Assert.Equal(bytes, await database.GetWorkspaceBytesAsync(workspace));
        Assert.Empty((await engine.GetDeletedRecordsAsync(actor, workspace, list.Id)).Records);

        for (var revision = 1; revision <= 21; revision++)
            await engine.UpdateRecordAsync(actor, workspace, list.Id, record.Id, new(revision, 1, []));

        var history = await engine.GetRecordHistoryAsync(actor, workspace, list.Id, record.Id, limit: 100);
        Assert.Equal(22, history.CurrentRevision);
        Assert.Equal(21, history.Revisions.Count);
        Assert.Equal(2, history.Revisions[^1].Revision);
        await Failure(ListFailure.NotFound, () => engine.GetRecordRevisionAsync(actor, workspace, list.Id, record.Id, 1));
        await Failure(ListFailure.NotFound, () => engine.RestoreRecordAsync(actor, workspace, list.Id, record.Id, new(1, 22, 1)));
    }

    private static async Task Failure(ListFailure failure, Func<Task> operation) =>
        Assert.Equal(failure, (await Assert.ThrowsAsync<ListException>(operation)).Failure);
}
