using System.Text.Json.Nodes;
using CellBridge.Lists;
using CellBridge.Lists.PostgreSql;
using Npgsql;

namespace CellBridge.Lists.PostgreSql.Tests;

[Collection("lists-postgresql")]
public sealed class ListViewAndReferenceLifecycleTests(ListDatabaseFixture database)
{
    [PostgreSqlFact]
    public async Task PresentationRoundTripsAcrossSharedAndPersonalViews()
    {
        var workspace = await database.NewWorkspaceAsync("view presentation");
        await CellBridge.Tests.ListViewPresentationScenario.VerifyAsync(database.Engine, workspace, database.AdminActor);
    }

    [PostgreSqlFact]
    public async Task ConcurrentViewUpdatesAndDeletesOnlySucceedAtTheCurrentVersion()
    {
        var workspace = await database.NewWorkspaceAsync("view lifecycle");
        var admin = database.AdminActor;
        var lane = new ListField(Guid.NewGuid(), "Lane", ListFieldType.Choice, Choices: [new("todo", "To do")]);
        var start = new ListField(Guid.NewGuid(), "Start", ListFieldType.Date);
        var end = new ListField(Guid.NewGuid(), "End", ListFieldType.Date);
        var list = await database.Engine.CreateListAsync(admin, workspace, new(Guid.NewGuid(), "Tasks", [lane, start, end]));
        var engine = new PostgreSqlListEngine(database.RuntimeSource!, new ListLimits { MaxViewsPerList = 1 });
        var request = new SaveViewRequest(Guid.NewGuid(), "Board", new(), [lane.Id],
            Presentation: new(ListViewLayout.Board, GroupByFieldId: lane.Id));
        var created = await engine.SaveViewAsync(admin, workspace, list.Id, request);
        Assert.Equal(1, created.Version);
        Assert.Equal(request.Presentation, created.Presentation);
        await Fails(ListFailure.Validation, () => engine.SaveViewAsync(admin, workspace, list.Id,
            request with { ExpectedVersion = 1, Presentation = new(ListViewLayout.Board, GroupByFieldId: start.Id) }));
        await Fails(ListFailure.Limit, () => engine.SaveViewAsync(admin, workspace, list.Id, request with { Id = Guid.NewGuid() }));

        var update = request with { ExpectedVersion = 1, Name = "Calendar",
            Presentation = new(ListViewLayout.Calendar, CalendarStartFieldId: start.Id, CalendarEndFieldId: end.Id) };
        var raced = await Task.WhenAll(TryUpdate(update), TryUpdate(update with { Name = "Calendar 2" }));
        var winner = Assert.Single(raced.OfType<SavedListView>());
        Assert.Equal(2, winner.Version);
        Assert.Equal(winner.Name, Assert.Single(await engine.GetViewsAsync(admin, workspace, list.Id)).Name);
        await Fails(ListFailure.Conflict, () => engine.DeleteViewAsync(admin, workspace, list.Id, request.Id, 1));
        var before = await database.GetWorkspaceBytesAsync(workspace);
        await engine.DeleteViewAsync(admin, workspace, list.Id, request.Id, 2);
        Assert.True(await database.GetWorkspaceBytesAsync(workspace) < before);
        Assert.Empty(await engine.GetViewsAsync(admin, workspace, list.Id));
        Assert.Equal(1, (await engine.SaveViewAsync(admin, workspace, list.Id, request with { Id = Guid.NewGuid() })).Version);

        async Task<SavedListView?> TryUpdate(SaveViewRequest next)
        {
            try { return await engine.SaveViewAsync(admin, workspace, list.Id, next); }
            catch (ListException exception) when (exception.Failure == ListFailure.Conflict) { return null; }
        }
    }

    [PostgreSqlFact]
    public async Task BatchReferencesKeepPairsAndRequireEveryTargetGrantEvenForStaleIds()
    {
        var workspace = await database.NewWorkspaceAsync("reference batches");
        var admin = database.AdminActor;
        var engine = database.Engine;
        var label = new ListField(Guid.NewGuid(), "Label", ListFieldType.Text);
        var first = await engine.CreateListAsync(admin, workspace, new(Guid.NewGuid(), "First target", [label]));
        var second = await engine.CreateListAsync(admin, workspace, new(Guid.NewGuid(), "Second target", [label]));
        var firstRef = new ListField(Guid.NewGuid(), "First ref", ListFieldType.Reference,
            ReferenceListId: first.Id, ReferenceDisplayFieldId: label.Id);
        var secondRef = new ListField(Guid.NewGuid(), "Second ref", ListFieldType.Reference,
            ReferenceListId: second.Id, ReferenceDisplayFieldId: label.Id);
        var source = await engine.CreateListAsync(admin, workspace, new(Guid.NewGuid(), "Source", [firstRef, secondRef]));
        var repeatedId = Guid.NewGuid();
        await engine.CreateRecordAsync(admin, workspace, first.Id, new(repeatedId, 1, new() { [label.Id.ToString("D")] = "first" }));
        await engine.CreateRecordAsync(admin, workspace, second.Id, new(repeatedId, 1, new() { [label.Id.ToString("D")] = "second" }));
        var current = Guid.NewGuid();
        await engine.CreateRecordAsync(admin, workspace, source.Id, new(current, 1, new()
        {
            [firstRef.Id.ToString("D")] = repeatedId.ToString("D"),
            [secondRef.Id.ToString("D")] = repeatedId.ToString("D")
        }));
        var stale = Guid.NewGuid();
        var missingTarget = Guid.NewGuid();
        await engine.CreateRecordAsync(admin, workspace, source.Id, new(stale, 1, new()));
        await database.SetWorkspaceContextAsync(workspace, async (connection, transaction) =>
        {
            // A legacy stored value can outlive its target without a current foreign-key edge.
            await using var command = new NpgsqlCommand("""
                UPDATE cellbridge_lists.records SET values_json = jsonb_build_object($1::text, $2::text)
                WHERE workspace_id=$3 AND list_id=$4 AND record_id=$5
                """, connection, transaction);
            foreach (var value in new object[] { secondRef.Id.ToString("D"), missingTarget.ToString("D"), workspace, source.Id, stale })
                command.Parameters.AddWithValue(value);
            Assert.Equal(1, await command.ExecuteNonQueryAsync());
        });
        var reader = new ListActor("batch reader");
        await engine.SetMembershipAsync(admin, workspace, reader.Subject, true, false, false);
        await Fails(ListFailure.NotFound, () => engine.ResolveReferencesAsync(reader, workspace, source.Id, [new(current, firstRef.Id)]));
        await engine.SetListGrantAsync(admin, workspace, source.Id, reader.Subject, ListAccess.Read);
        await engine.SetListGrantAsync(admin, workspace, first.Id, reader.Subject, ListAccess.Read);
        await Fails(ListFailure.NotFound, () => engine.ResolveReferencesAsync(reader, workspace, source.Id,
            [new(current, firstRef.Id), new(stale, secondRef.Id)]));
        await engine.SetListGrantAsync(admin, workspace, second.Id, reader.Subject, ListAccess.Read);
        var unknown = Guid.NewGuid();
        var batch = await engine.ResolveReferencesAsync(reader, workspace, source.Id,
            [new(stale, secondRef.Id), new(current, firstRef.Id), new(current, secondRef.Id), new(unknown, firstRef.Id), new(current, firstRef.Id)]);
        Assert.Equal(new ReferenceResolution(stale, secondRef.Id, missingTarget, null), batch[0]);
        Assert.Equal("first", batch[1].Target!.Label!.GetValue<string>());
        Assert.Equal("second", batch[2].Target!.Label!.GetValue<string>());
        Assert.Equal(new ReferenceResolution(unknown, firstRef.Id, null, null), batch[3]);
        Assert.Equal("first", batch[4].Target!.Label!.GetValue<string>());
        await Fails(ListFailure.NotFound, () => engine.ResolveReferenceAsync(reader, workspace, source.Id, stale, secondRef.Id));
        var limited = new PostgreSqlListEngine(database.RuntimeSource!, new ListLimits { MaxReferenceResolutions = 1 });
        await Fails(ListFailure.Limit, () => limited.ResolveReferencesAsync(reader, workspace, source.Id,
            [new(current, firstRef.Id), new(current, firstRef.Id)]));
    }

    private static async Task Fails(ListFailure failure, Func<Task> operation) =>
        Assert.Equal(failure, (await Assert.ThrowsAsync<ListException>(operation)).Failure);
}
