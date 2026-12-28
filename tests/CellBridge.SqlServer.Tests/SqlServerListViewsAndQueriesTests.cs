using System.Text.Json.Nodes;
using CellBridge.Lists;
using CellBridge.Lists.SqlServer;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.SqlServer.Tests;

public sealed partial class SqlServerListEngineTests
{
    [Fact]
    public async Task PresentationRoundTripsAcrossSharedAndPersonalViews()
    {
        var env = await SetupAsync();
        await CellBridge.Tests.ListViewPresentationScenario.VerifyAsync(env.Engine, env.Workspace, Admin);
    }

    [Fact]
    public async Task LegacyViewUpgradeAndPersonalLifecycleUseTheStoredVersion()
    {
        var env = await SetupAsync();
        var list = await env.CreateListAsync();
        var reader = new ListActor("reader");
        var other = new ListActor("reader ");
        foreach (var actor in new[] { reader, other })
        {
            await env.Engine.SetMembershipAsync(Admin, env.Workspace, actor.Subject, true, false, false);
            await env.Engine.SetListGrantAsync(Admin, env.Workspace, list.Id, actor.Subject, ListAccess.Read);
        }
        var create = new SaveViewRequest(Guid.NewGuid(), "Shared", new(), [list.Fields[0].Id]);
        var shared = await env.Engine.SaveViewAsync(Admin, env.Workspace, list.Id, create);
        await using (var scope = await SqlServerListWorkspaceTransaction.OpenAsync(env.AdminOptions, env.Workspace))
        {
            // Recreate the prior payload and its matching quota charge.
            await scope.Context.Database.ExecuteSqlAsync($"""
                DECLARE @old nvarchar(max) = (SELECT definition FROM cellbridge_lists.saved_views
                    WHERE workspace_id={env.Workspace} AND list_id={list.Id} AND view_id={shared.Id});
                DECLARE @legacy nvarchar(max) = JSON_MODIFY(JSON_MODIFY(JSON_MODIFY(@old, '$.version', NULL), '$.scope', NULL), '$.presentation', NULL);
                UPDATE cellbridge_lists.saved_views SET definition=@legacy
                    WHERE workspace_id={env.Workspace} AND list_id={list.Id} AND view_id={shared.Id};
                UPDATE cellbridge_lists.workspaces SET stored_bytes=stored_bytes +
                    DATALENGTH(CONVERT(varchar(max), @legacy)) - DATALENGTH(CONVERT(varchar(max), @old))
                    WHERE workspace_id={env.Workspace};
                """);
            await scope.CommitAsync();
        }
        Assert.Equal(1, Assert.Single(await env.Engine.GetViewsAsync(reader, env.Workspace, list.Id)).Version);
        await Failure(ListFailure.Conflict, () => env.Engine.SaveViewAsync(Admin, env.Workspace, list.Id, create));
        var saved = await env.Engine.SaveViewAsync(Admin, env.Workspace, list.Id, create with { ExpectedVersion = 1 });
        Assert.Equal(2, saved.Version);
        await Failure(ListFailure.Conflict, () => env.Engine.DeleteViewAsync(Admin, env.Workspace, list.Id, saved.Id, 1));
        await Failure(ListFailure.NotFound, () => env.Engine.DeleteViewAsync(reader, env.Workspace, list.Id, saved.Id, 2));
        var personal = create with { Name = "Private", Scope = ListViewScope.Personal,
            Presentation = new(GroupByFieldId: list.Fields[0].Id) };
        await env.Engine.SaveViewAsync(reader, env.Workspace, list.Id, personal);
        await Failure(ListFailure.NotFound, () => env.Engine.DeleteViewAsync(other, env.Workspace, list.Id, saved.Id, 1, ListViewScope.Personal));
        await env.Engine.SaveViewAsync(other, env.Workspace, list.Id, personal with { Name = "Other private" });
        Assert.Equal(["Shared", "Private"], (await env.Engine.GetViewsAsync(reader, env.Workspace, list.Id)).Select(view => view.Name));
        Assert.Equal(["Shared", "Other private"], (await env.Engine.GetViewsAsync(other, env.Workspace, list.Id)).Select(view => view.Name));
        await env.Engine.DeleteViewAsync(reader, env.Workspace, list.Id, saved.Id, 1, ListViewScope.Personal);
        await env.Engine.DeleteViewAsync(Admin, env.Workspace, list.Id, saved.Id, 2);
        Assert.Empty(await env.Engine.GetViewsAsync(reader, env.Workspace, list.Id));
        Assert.Equal("Other private", Assert.Single(await env.Engine.GetViewsAsync(other, env.Workspace, list.Id)).Name);
    }

    [Fact]
    public async Task OrdinalTextSearchAndOrWithMultipleSortsSeekThroughNullsAndTies()
    {
        var observer = new RecordCommands();
        var env = await SetupAsync(observer);
        var text = new ListField(Guid.NewGuid(), "Text", ListFieldType.Text, MaxLength: 65536);
        var rank = new ListField(Guid.NewGuid(), "Rank", ListFieldType.Integer);
        var list = await env.Engine.CreateListAsync(Admin, env.Workspace, new(Guid.NewGuid(), "Search", [text, rank]));
        var records = new List<ListRecord>();
        const string literal = "%_[' 😀 ";
        foreach (var (value, score) in new (string?, int?)[]
        {
            (literal, 5), (literal, 5), (null, 5), (literal, null), ("two  spaces", null),
            (new string('x', 5000) + literal, 6), ("suffix", 5), (" other", 5)
        })
        {
            var id = Guid.NewGuid();
            await env.Engine.CreateRecordAsync(Admin, env.Workspace, list.Id, new(id, 1,
                new JsonObject { [text.Id.ToString("D")] = value, [rank.Id.ToString("D")] = score }));
            records.Add(await env.Engine.GetRecordAsync(Admin, env.Workspace, list.Id, id));
        }
        observer.Commands.Clear();
        var query = new ListQuery(
            [new(text.Id, FilterOperator.Contains, JsonValue.Create(literal)),
             new(text.Id, FilterOperator.StartsWith, JsonValue.Create(" ")),
             new(text.Id, FilterOperator.Equal, null)], Limit: 1, FilterMode: ListFilterMode.Any,
            SortFields: [new(rank.Id, true), new(text.Id)]);
        await AssertQueryPagesAsync(env, list, records, query);
        Assert.NotEmpty(observer.Commands);
        Assert.All(observer.Commands, command =>
        {
            Assert.Contains("CHARINDEX", command.Text);
            Assert.DoesNotContain(literal, command.Text);
            var parameters = command.Parameters.Select(parameter => parameter.Value).ToArray();
            Assert.Contains(literal, parameters);
            Assert.Contains(" ", parameters);
        });
        await Failure(ListFailure.Validation, () => env.Engine.QueryAsync(Admin, env.Workspace, list.Id,
            query with { AfterRecordId = records[6].Id }));
    }
}
