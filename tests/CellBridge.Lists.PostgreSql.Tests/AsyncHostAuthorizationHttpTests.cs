using System.Net;
using System.Net.Http.Headers;
using System.Net.Http.Json;
using System.Security.Claims;
using System.Text.Encodings.Web;
using System.Text.Json.Nodes;
using CellBridge.Lists;
using CellBridge.Lists.AspNetCore;
using CellBridge.Lists.PostgreSql;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;

namespace CellBridge.Lists.PostgreSql.Tests;

[Collection("lists-postgresql")]
public sealed class AsyncHostAuthorizationHttpTests(ListDatabaseFixture database)
{
    [PostgreSqlFact]
    public async Task SpreadsheetPreviewAndApplyUseTheSameDefaultsAcrossReceiptRetries()
    {
        var workspace = await database.NewWorkspaceAsync("spreadsheet defaults");
        var engine = database.Engine;
        var actor = database.AdminActor;
        var name = new ListField(Guid.NewGuid(), "Name", ListFieldType.Text, Required: true, DefaultValue: "new");
        var count = new ListField(Guid.NewGuid(), "Count", ListFieldType.Integer, Required: true, DefaultValue: 3);
        var note = new ListField(Guid.NewGuid(), "Note", ListFieldType.Text, DefaultValue: "pending");
        var list = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Import", [name, count, note]));
        await using var host = await HttpHost.CreateAsync(engine, actor.Subject, tenant: null);
        var path = $"/api/workspaces/{workspace}/lists/{list.Id}/import";
        var body = new
        {
            format = "csv", data = "count,note\n,\"\"\n", schemaVersion = 1, operationId = Guid.NewGuid(),
            columns = new[] { new { column = 1, fieldId = count.Id }, new { column = 2, fieldId = note.Id } }
        };
        var preview = await RowAsync("preview");
        Assert.Equal("ready", preview["status"]!.GetValue<string>());
        var values = preview["values"]!;
        Assert.Equal("new", values[name.Id.ToString("D")]!.GetValue<string>());
        Assert.Equal(3, values[count.Id.ToString("D")]!.GetValue<long>());
        Assert.Equal("", values[note.Id.ToString("D")]!.GetValue<string>());
        Assert.Equal("created", (await RowAsync("apply"))["status"]!.GetValue<string>());
        var record = await engine.GetRecordAsync(actor, workspace, list.Id, preview["id"]!.GetValue<Guid>());
        Assert.True(JsonNode.DeepEquals(values, record.Values));
        await engine.PublishSchemaAsync(actor, workspace, list.Id,
            new(1, list.Name, [name with { DefaultValue = null }, count with { DefaultValue = null }, note]));
        Assert.Equal("replayed", (await RowAsync("apply"))["status"]!.GetValue<string>());

        async Task<JsonNode> RowAsync(string action)
        {
            using var response = await host.Client.PostAsJsonAsync(path + "/" + action, body);
            response.EnsureSuccessStatusCode();
            return Assert.Single((await response.Content.ReadFromJsonAsync<JsonObject>())!["rows"]!.AsArray())!;
        }
    }

    [PostgreSqlFact]
    public async Task SpreadsheetAndRowBatchReportUniqueConflictsPerRow()
    {
        var workspace = await database.NewWorkspaceAsync("spreadsheet unique values");
        var actor = database.AdminActor;
        var field = new ListField(Guid.NewGuid(), "Code", ListFieldType.Text, MaxLength: 64, Unique: true);
        var list = await database.Engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Import", [field]));
        await using var host = await HttpHost.CreateAsync(database.Engine, actor.Subject, tenant: null);
        var path = $"/api/workspaces/{workspace}/lists/{list.Id}";
        var import = new
        {
            format = "csv", data = "code\nSKU\nSKU\nALT", schemaVersion = 1, operationId = Guid.NewGuid(),
            columns = new[] { new { column = 1, fieldId = field.Id } }
        };
        using var applied = await host.Client.PostAsJsonAsync(path + "/import/apply", import);
        var rows = await ReadRowsAsync(applied);
        Assert.Equal(["created", "conflict", "created"], rows.Select(row => row!["status"]!.GetValue<string>()));
        var id = rows[2]!["id"]!.GetValue<Guid>();
        var batch = new
        {
            schemaVersion = 1,
            rows = new[] { new { id, expectedRevision = 1, changes = new[] { new { fieldId = field.Id, value = "SKU" } } } }
        };
        using var updated = await host.Client.PostAsJsonAsync(path + "/records/batch", batch);
        Assert.Equal("conflict", Assert.Single(await ReadRowsAsync(updated))!["status"]!.GetValue<string>());
        var record = await database.Engine.GetRecordAsync(actor, workspace, list.Id, id);
        Assert.Equal("ALT", record.Values[field.Id.ToString("D")]!.GetValue<string>());

        static async Task<JsonArray> ReadRowsAsync(HttpResponseMessage response)
        {
            response.EnsureSuccessStatusCode();
            return (await response.Content.ReadFromJsonAsync<JsonObject>())!["rows"]!.AsArray();
        }
    }

    [PostgreSqlTheory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Host_policy_covers_http_odata_and_extract_paths(bool cached)
    {
        var domain = "host-http:" + Guid.NewGuid().ToString("N");
        var workspace = Guid.NewGuid();
        var tenant = "tenant:" + Guid.NewGuid().ToString("N");
        var subject = "host:http:" + Guid.NewGuid().ToString("N");
        await PostgreSqlListSetup.RegisterHostWorkspaceAsync(database.AdminSource!, workspace,
            "HTTP host authorization", domain, tenant);
        var provider = new HttpProvider(domain);
        var cache = cached ? new CachedListAuthorizationProvider(provider,
            new() { Capacity = 64, DecisionTtl = TimeSpan.FromMinutes(1) }) : null;
        var engine = new PostgreSqlListEngine(database.RuntimeSource!, new ListLimits(),
            (IListAuthorizationProvider?)cache ?? provider);
        try
        {
            await using var host = await HttpHost.CreateAsync(engine, subject, tenant);

            var field = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text, MaxLength: 200);
            var listId = Guid.NewGuid();
            var listsPath = $"/api/workspaces/{workspace}/lists";
            Assert.Equal(HttpStatusCode.Created, (await host.Client.PostAsJsonAsync(listsPath,
                new CreateListRequest(listId, "HTTP list", [field]))).StatusCode);

            var recordId = Guid.NewGuid();
            var listPath = listsPath + "/" + listId;
            Assert.Equal(HttpStatusCode.Created, (await host.Client.PostAsJsonAsync(listPath + "/records",
                new CreateRecordRequest(recordId, 1,
                    new JsonObject { [field.Id.ToString("D")] = "HTTP value" }))).StatusCode);

            Assert.Contains("Edm.String", await host.Client.GetStringAsync(listPath + "/odata/$metadata"));
            var odata = JsonNode.Parse(await host.Client.GetStringAsync(listPath + "/odata/Records"))!;
            Assert.Equal("HTTP value", Assert.Single(odata["value"]!.AsArray())!
                ["f_" + field.Id.ToString("N")]!.GetValue<string>());
            Assert.Contains("HTTP value", await host.Client.GetStringAsync(listPath + "/export.csv"));
            var xlsx = await host.Client.GetByteArrayAsync(listPath + "/export.xlsx");
            Assert.True(xlsx.Length > 4);
            Assert.Equal((byte)'P', xlsx[0]);
            Assert.Equal((byte)'K', xlsx[1]);

            provider.DenyReads = true;
            provider.DenyWrites = true;
            cache?.InvalidateList(listId);
            Assert.Equal(HttpStatusCode.NotFound, (await host.Client.GetAsync(listPath)).StatusCode);
            Assert.Equal(HttpStatusCode.NotFound,
                (await host.Client.GetAsync(listPath + "/odata/Records")).StatusCode);
            Assert.Equal(HttpStatusCode.NotFound,
                (await host.Client.GetAsync(listPath + "/export.csv")).StatusCode);
            Assert.Equal(HttpStatusCode.NotFound,
                (await host.Client.GetAsync(listPath + "/export.xlsx")).StatusCode);
            Assert.Equal(HttpStatusCode.NotFound, (await host.Client.PostAsJsonAsync(listPath + "/records",
                new CreateRecordRequest(Guid.NewGuid(), 1,
                    new JsonObject { [field.Id.ToString("D")] = "denied" }))).StatusCode);
            provider.DenyReads = false;
            cache?.InvalidateList(listId);
            var remaining = JsonNode.Parse(await host.Client.GetStringAsync(listPath + "/odata/Records"))!;
            Assert.Single(remaining["value"]!.AsArray());
        }
        finally
        {
            await using var connection = await database.AdminSource!.OpenConnectionAsync();
            await using var transaction = await connection.BeginTransactionAsync();
            await using var cleanup = connection.CreateCommand();
            cleanup.Transaction = transaction;
            cleanup.CommandText = """
                SELECT set_config('cellbridge.workspace_id',@workspace::text,true);
                DELETE FROM cellbridge_lists.records WHERE workspace_id=@workspace;
                DELETE FROM cellbridge_lists.workspaces WHERE workspace_id=@workspace;
                """;
            cleanup.Parameters.AddWithValue("workspace", workspace);
            await cleanup.ExecuteNonQueryAsync();
            await transaction.CommitAsync();
        }
    }

    private sealed class HttpProvider(string policyDomain) : IListAuthorizationProvider
    {
        public string PolicyDomain { get; } = policyDomain;
        public bool DenyReads { get; set; }
        public bool DenyWrites { get; set; }

        public ValueTask<ListAuthorizationDecision> AuthorizeAsync(ListAuthorizationRequest request,
            CancellationToken ct = default) => ValueTask.FromResult(new ListAuthorizationDecision(
            !(DenyReads && request.Action == ListAuthorizationAction.Read ||
              DenyWrites && request.Action == ListAuthorizationAction.Write)));
    }

    private sealed class HttpHost(WebApplication app, HttpClient client) : IAsyncDisposable
    {
        public HttpClient Client { get; } = client;

        public static async Task<HttpHost> CreateAsync(IListEngine engine, string subject, string? tenant)
        {
            var builder = WebApplication.CreateBuilder();
            builder.WebHost.UseTestServer();
            builder.Logging.ClearProviders();
            builder.Services.AddSingleton(engine);
            builder.Services.AddAuthentication("integration")
                .AddScheme<AuthenticationSchemeOptions, BearerHandler>("integration", _ => { });
            builder.Services.AddCellBridgeLists(options =>
            {
                options.ActorResolver = context => context.User.FindFirst("sub") is { } claim
                    ? new ListActor(claim.Value, tenant)
                    : null;
                options.IntegrationAuthenticationScheme = "integration";
            });
            var app = builder.Build();
            app.UseAuthentication();
            app.MapCellBridgeLists();
            await app.StartAsync();
            var client = app.GetTestClient();
            client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", "valid");
            client.DefaultRequestHeaders.Add("X-Test-Actor", subject);
            return new HttpHost(app, client);
        }

        public async ValueTask DisposeAsync()
        {
            Client.Dispose();
            await app.DisposeAsync();
        }
    }

    private sealed class BearerHandler(
        IOptionsMonitor<AuthenticationSchemeOptions> options,
        ILoggerFactory logger,
        UrlEncoder encoder) : AuthenticationHandler<AuthenticationSchemeOptions>(options, logger, encoder)
    {
        protected override Task<AuthenticateResult> HandleAuthenticateAsync()
        {
            if (Request.Headers.Authorization != "Bearer valid")
                return Task.FromResult(AuthenticateResult.Fail("Invalid bearer token."));
            var identity = new ClaimsIdentity(
                [new Claim("sub", Request.Headers["X-Test-Actor"].ToString())], Scheme.Name);
            return Task.FromResult(AuthenticateResult.Success(
                new AuthenticationTicket(new ClaimsPrincipal(identity), Scheme.Name)));
        }
    }
}
