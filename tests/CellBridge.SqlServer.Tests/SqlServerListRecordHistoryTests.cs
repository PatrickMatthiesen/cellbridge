using System.Text.Json.Nodes;
using CellBridge.Lists;
using CellBridge.Lists.SqlServer;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.SqlServer.Tests;

public sealed partial class SqlServerListEngineTests
{
    [Fact]
    public async Task RecordHistoryAndConcurrentRecoveryUseTheSameIdentityAndLedger()
    {
        var env = await SetupAsync();
        var list = await env.CreateListAsync();
        var field = list.Fields[0].Id;
        var request = Request(list);
        var created = await env.Engine.CreateRecordAsync(Admin, env.Workspace, list.Id, request);
        var initial = await env.Engine.GetRecordRevisionAsync(Admin, env.Workspace, list.Id, request.Id, 1);
        await env.Engine.UpdateRecordAsync(Admin, env.Workspace, list.Id, request.Id,
            new(1, 1, [new(field, JsonValue.Create("updated"))]));
        var firstPage = await env.Engine.GetRecordHistoryAsync(Admin, env.Workspace, list.Id, request.Id, limit: 1);
        Assert.Equal(2, Assert.Single(firstPage.Revisions).Revision);
        var secondPage = await env.Engine.GetRecordHistoryAsync(Admin, env.Workspace, list.Id, request.Id,
            firstPage.NextBeforeRevision, 1);
        Assert.Equal(1, Assert.Single(secondPage.Revisions).Revision);
        Assert.Null(secondPage.NextBeforeRevision);

        await env.Engine.DeleteRecordAsync(Admin, env.Workspace, list.Id, request.Id, 2);
        await env.SetMemberAsync("history-reader");
        await env.SetGrantAsync(list.Id, "history-reader", ListAccess.Read);
        var history = await env.Engine.GetRecordHistoryAsync(new("history-reader"), env.Workspace, list.Id, request.Id);
        Assert.True(history.IsDeleted);
        Assert.Equal(3, history.CurrentRevision);
        Assert.Equal(new long[] { 2, 1 }, history.Revisions.Select(row => row.Revision));
        var deleted = Assert.Single((await env.Engine.GetDeletedRecordsAsync(Admin, env.Workspace, list.Id)).Records);
        Assert.Equal((request.Id, created.Number, 3L), (deleted.Id, deleted.Number, deleted.Revision));
        await Failure(ListFailure.NotFound, () =>
            env.Engine.RestoreRecordAsync(new("history-reader"), env.Workspace, list.Id, request.Id, new(1, 3, 1)));
        await env.SetGrantAsync(list.Id, "history-reader", ListAccess.None);
        await Failure(ListFailure.NotFound, () =>
            env.Engine.GetRecordRevisionAsync(new("history-reader"), env.Workspace, list.Id, request.Id, 1));
        await Failure(ListFailure.Conflict, () =>
            env.Engine.RestoreRecordAsync(Admin, env.Workspace, list.Id, request.Id, new(1, 2, 1)));

        var before = await env.SnapshotAsync(list.Id);
        var results = await Task.WhenAll(RestoreAsync(), RestoreAsync());
        Assert.Single(results, success => success);
        var restored = await env.Engine.GetRecordAsync(Admin, env.Workspace, list.Id, request.Id);
        Assert.Equal((request.Id, created.Number, 4L), (restored.Id, restored.Number, restored.Revision));
        Assert.Equal(initial.CreatedUtc, restored.CreatedUtc);
        Assert.Equal(initial.Values.ToJsonString(), restored.Values.ToJsonString());
        Assert.Equal(created with { Replayed = true }, await env.Engine.CreateRecordAsync(Admin, env.Workspace, list.Id, request));
        var after = await env.SnapshotAsync(list.Id);
        Assert.Equal(before with { Audits = before.Audits + 1, Bytes = after.Bytes, Records = 1 }, after);
        Assert.True(after.Bytes > before.Bytes);

        var updated = await env.Engine.RestoreRecordAsync(Admin, env.Workspace, list.Id, request.Id, new(2, 4, 1));
        Assert.Equal(5, updated.Revision);
        Assert.Equal("updated", updated.Values[field.ToString("D")]!.GetValue<string>());
        await using var restricted = new SqlServerListDbContext(env.RuntimeOptions);
        Assert.Empty(await restricted.RecordRevisions.ToListAsync());
        Assert.Empty(await restricted.DeletedRecords.ToListAsync());

        async Task<bool> RestoreAsync()
        {
            try
            {
                await env.Engine.RestoreRecordAsync(Admin, env.Workspace, list.Id, request.Id, new(1, 3, 1));
                return true;
            }
            catch (ListException exception) when (exception.Failure == ListFailure.Conflict) { return false; }
        }
    }
}
