using System.Text.Json.Nodes;
using CellBridge.Lists;
using CellBridge.Lists.SqlServer;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.SqlServer.Tests;

public sealed partial class SqlServerListEngineTests
{
    [Fact]
    public async Task InvalidGrantAndMembershipTargetsAreValidationErrorsAfterActorValidation()
    {
        var engine = new SqlServerListEngine(new DbContextOptionsBuilder<SqlServerListDbContext>()
            .UseSqlServer("Server=unused;Database=unused;Integrated Security=true").Options);
        var workspace = Guid.NewGuid();
        var list = Guid.NewGuid();
        foreach (var target in new[] { "", " ", "line\nbreak", "\ud800", new string('x', 1025) })
        {
            await Failure(ListFailure.Validation, () => engine.SetListGrantAsync(Admin, workspace, list, target, ListAccess.Read));
            await Failure(ListFailure.Validation, () => engine.SetMembershipAsync(Admin, workspace, target, true, false, false));
            await Failure(ListFailure.Forbidden, () => engine.SetListGrantAsync(new(" "), workspace, list, target, ListAccess.Read));
        }
    }

    [Fact]
    public async Task ExhaustedAuditQuotaSkipsExpiredReceiptCleanupForAllRecordWrites()
    {
        var env = await SetupAsync();
        var list = await env.CreateListAsync();
        var request = Request(list);
        await env.Engine.CreateRecordAsync(Admin, env.Workspace, list.Id, request);
        await using (var scope = await SqlServerListWorkspaceTransaction.OpenAsync(env.AdminOptions, env.Workspace))
        {
            var receipt = await scope.Context.CreateReceipts.SingleAsync();
            receipt.ExpiresUtc = receipt.CreatedUtc.AddTicks(-1);
            await scope.Context.SaveChangesAsync();
            await scope.CommitAsync();
        }

        var before = await env.SnapshotAsync(list.Id);
        var observer = new ObserveListCommands();
        var engine = new SqlServerListEngine(env.OptionsWith(observer),
            new ListLimits { MaxWorkspaceBytes = before.Bytes, MaxAuditEvents = before.Audits });
        await Failure(ListFailure.Limit, () => engine.CreateRecordAsync(Admin, env.Workspace, list.Id, Request(list)));
        await Failure(ListFailure.Limit, () => engine.UpdateRecordAsync(Admin, env.Workspace, list.Id, request.Id,
            new(1, 1, [new(list.Fields[0].Id, JsonValue.Create("updated"))])));
        await Failure(ListFailure.Limit, () => engine.DeleteRecordAsync(Admin, env.Workspace, list.Id, request.Id, 1));

        Assert.Equal(3, observer.Commands.Count(sql => sql.Contains("WITH (UPDLOCK)")));
        Assert.DoesNotContain(observer.Commands, sql => sql.Contains("FROM [cellbridge_lists].[create_receipts]") &&
            (sql.Contains("[expires_utc] <=") || sql.Contains("DELETE FROM")));
        Assert.Equal(before, await env.SnapshotAsync(list.Id));
        Assert.Equal(1, (await env.Engine.GetRecordAsync(Admin, env.Workspace, list.Id, request.Id)).Revision);
    }

    [Fact]
    public async Task ReferenceValidationBatchesExactPairsAndPreservesRepeatedTargetsAndErrorOrder()
    {
        var env = await SetupAsync();
        var first = await env.CreateListAsync();
        var second = await env.CreateListAsync();
        var a = Request(first);
        var b = Request(second);
        await env.Engine.CreateRecordAsync(Admin, env.Workspace, first.Id, a);
        await env.Engine.CreateRecordAsync(Admin, env.Workspace, second.Id, b);
        var fields = Enumerable.Range(1, 32).Select(index => new ListField(new Guid(index, 0, 0, new byte[8]),
            $"Target {index}", ListFieldType.Reference, ReferenceListId: index == 2 ? second.Id : first.Id)).ToArray();
        var source = await env.Engine.CreateListAsync(Admin, env.Workspace, new(Guid.NewGuid(), "Source", fields));
        var values = new JsonObject();
        foreach (var field in fields)
            values[field.Id.ToString()] = (field.ReferenceListId == first.Id ? a.Id : b.Id).ToString();
        var observer = new ObserveListCommands();
        var engine = new SqlServerListEngine(env.OptionsWith(observer));
        var request = new CreateRecordRequest(Guid.NewGuid(), 1, values);
        await engine.CreateRecordAsync(Admin, env.Workspace, source.Id, request);
        // A command interceptor causes a second validation pass over persisted values.
        Assert.Equal(2, observer.Commands.Count(sql => sql.Contains("JOIN cellbridge_lists.records AS r")));
        await using (var scope = await SqlServerListWorkspaceTransaction.OpenAsync(env.AdminOptions, env.Workspace))
            Assert.Equal(fields.Length, await scope.Context.RecordReferences.CountAsync());
        await Failure(ListFailure.Conflict, () => env.Engine.DeleteRecordAsync(Admin, env.Workspace, first.Id, a.Id, 1));

        // Both IDs occur in the batch, but b does not exist in the first list.
        observer.Commands.Clear();
        values[fields[0].Id.ToString()] = b.Id.ToString();
        var invalid = request with { Id = Guid.NewGuid() };
        await Failure(ListFailure.Validation, () => engine.CreateRecordAsync(Admin, env.Workspace, source.Id, invalid));
        Assert.Single(observer.Commands, sql => sql.Contains("JOIN cellbridge_lists.records AS r"));

        await env.SetMemberAsync("writer");
        await env.SetGrantAsync(source.Id, "writer", ListAccess.Write);
        await env.SetGrantAsync(first.Id, "writer", ListAccess.Read);
        var writer = new ListActor("writer");
        await Failure(ListFailure.Validation, () => engine.CreateRecordAsync(writer, env.Workspace, source.Id, invalid));
        values[fields[0].Id.ToString()] = a.Id.ToString();
        await Failure(ListFailure.NotFound, () => engine.CreateRecordAsync(writer, env.Workspace, source.Id, invalid));
    }
}
