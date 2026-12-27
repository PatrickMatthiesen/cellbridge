using System.Net;
using System.Net.Http.Json;
using System.Security.Claims;
using System.Text.Json.Nodes;
using CellBridge.Lists.AspNetCore;
using CellBridge.Lists.PostgreSql;
using Microsoft.AspNetCore.Antiforgery;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.TestHost;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.Lists.PostgreSql.Tests;

[Collection("lists-postgresql")]
public sealed class ListWriteBoundaryTests(ListDatabaseFixture database)
{
    [PostgreSqlFact]
    public async Task MalformedGrantTargetIsValidationThroughTheEngineAndHttp()
    {
        var workspace = Guid.NewGuid();
        var list = Guid.NewGuid();
        var actor = database.AdminActor;
        var error = await Assert.ThrowsAsync<ListException>(() =>
            database.Engine.SetListGrantAsync(actor, workspace, list, " ", ListAccess.Read));
        Assert.Equal(ListFailure.Validation, error.Failure);

        var builder = WebApplication.CreateBuilder();
        builder.WebHost.UseTestServer();
        builder.Services.AddSingleton<IListEngine>(database.Engine);
        builder.Services.AddCellBridgeLists(o => o.ActorResolver = _ => actor);
        await using var app = builder.Build();
        app.Use(async (context, next) =>
        {
            context.User = new ClaimsPrincipal(new ClaimsIdentity([new Claim(ClaimTypes.Name, actor.Subject)], "test"));
            await next(context);
        });
        app.MapGet("/token", (HttpContext context, IAntiforgery csrf) => csrf.GetAndStoreTokens(context).RequestToken!);
        app.MapCellBridgeLists();
        await app.StartAsync();
        using var client = app.GetTestClient();
        using var token = await client.GetAsync("/token");
        client.DefaultRequestHeaders.Add("Cookie", token.Headers.GetValues("Set-Cookie").Single().Split(';')[0]);
        client.DefaultRequestHeaders.Add("RequestVerificationToken", await token.Content.ReadAsStringAsync());
        using var response = await client.PutAsJsonAsync($"/api/workspaces/{workspace}/lists/{list}/grants",
            new ListGrantRequest(" ", ListAccess.Read));
        Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        Assert.Equal("Validation", (await response.Content.ReadFromJsonAsync<JsonObject>())!["error"]!.GetValue<string>());
    }

    [PostgreSqlFact]
    public async Task ExhaustedAuditQuotaSkipsExpiredReceiptCleanupForAllRecordWrites()
    {
        var workspace = await database.NewWorkspaceAsync("audit quota");
        var actor = database.AdminActor;
        var field = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text);
        var list = await database.Engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Rows", [field]));
        var request = new CreateRecordRequest(Guid.NewGuid(), 1, new() { [field.Id.ToString()] = "initial" });
        await database.Engine.CreateRecordAsync(actor, workspace, list.Id, request);
        await using (var expire = database.AdminSource!.CreateCommand(
            "UPDATE cellbridge_lists.create_receipts SET expires_utc=clock_timestamp() WHERE workspace_id=$1"))
        {
            expire.Parameters.AddWithValue(workspace);
            Assert.Equal(1, await expire.ExecuteNonQueryAsync());
        }
        var before = await Ledger();
        var commands = new List<string>();
        var options = new DbContextOptionsBuilder<PostgreSqlListDbContext>().UseNpgsql(database.RuntimeSource!)
            .LogTo(commands.Add, [RelationalEventId.CommandExecuted]).Options;
        var engine = new PostgreSqlListEngine(options, new ListLimits { MaxWorkspaceBytes = before.Bytes, MaxAuditEvents = before.Audits });
        await Limited(() => engine.CreateRecordAsync(actor, workspace, list.Id, request with { Id = Guid.NewGuid() }));
        await Limited(() => engine.UpdateRecordAsync(actor, workspace, list.Id, request.Id,
            new(1, 1, [new(field.Id, JsonValue.Create("updated"))])));
        await Limited(() => engine.DeleteRecordAsync(actor, workspace, list.Id, request.Id, 1));
        Assert.Contains(commands, sql => sql.Contains("create_receipts"));
        Assert.DoesNotContain(commands, sql => sql.Contains("create_receipts") &&
            (sql.Contains("expires_utc <=") || sql.Contains("DELETE FROM")));
        Assert.Equal(before, await Ledger());
        Assert.Equal(1, (await database.Engine.GetRecordAsync(actor, workspace, list.Id, request.Id)).Revision);

        async Task<(long Bytes, long Audits, long Identities, long Receipts, long Claims)> Ledger()
        {
            await using var command = database.AdminSource!.CreateCommand("""
                SELECT stored_bytes, audit_count, identity_count,
                    (SELECT count(*) FROM cellbridge_lists.create_receipts WHERE workspace_id=$1),
                    (SELECT count(*) FROM cellbridge_lists.record_tombstones WHERE workspace_id=$1)
                FROM cellbridge_lists.workspaces JOIN cellbridge_lists.list_counters USING (workspace_id)
                WHERE workspace_id=$1 AND list_id=$2
                """);
            command.Parameters.AddWithValue(workspace);
            command.Parameters.AddWithValue(list.Id);
            await using var reader = await command.ExecuteReaderAsync();
            Assert.True(await reader.ReadAsync());
            return (reader.GetInt64(0), reader.GetInt64(1), reader.GetInt64(2), reader.GetInt64(3), reader.GetInt64(4));
        }

        static async Task Limited(Func<Task> write) =>
            Assert.Equal(ListFailure.Limit, (await Assert.ThrowsAsync<ListException>(write)).Failure);
    }
}
