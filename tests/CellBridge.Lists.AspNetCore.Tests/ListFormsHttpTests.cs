using System.Net;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using CellBridge.Lists;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
    [Fact]
    public async Task Forms_are_opt_in_and_return_only_offered_fields_and_standard_receipts()
    {
        var formId = Guid.NewGuid();
        var path = $"/forms/{formId}/2";
        await using var disabled = await Host.Create();
        Assert.Equal(HttpStatusCode.NotFound, (await disabled.Client.GetAsync(disabled.Path + path)).StatusCode);
        Assert.Equal(HttpStatusCode.NotFound, (await disabled.Post(path + "/submissions", "{}")).StatusCode);

        var engine = new FakeEngine();
        engine.Definition = engine.Definition with
        {
            Fields = engine.Definition.Fields.Select(f =>
            {
                if (f.Id == engine.Hidden)
                    return f with { Name = "hidden metadata", DefaultValue = JsonValue.Create("hidden default") };
                return f.Id == engine.Integer ? f with { DefaultValue = JsonValue.Create(7) } : f;
            }).ToArray()
        };
        await using var host = await FormHost(engine, formId);
        using var definition = await host.Client.GetAsync(host.Path + path);
        Assert.Equal(HttpStatusCode.OK, definition.StatusCode);
        Assert.True(definition.Headers.CacheControl!.NoStore);
        var json = await definition.Content.ReadAsStringAsync();
        Assert.DoesNotContain("hidden", json);
        Assert.DoesNotContain(engine.Hidden.ToString(), json);
        var form = JsonNode.Parse(json)!;
        Assert.Equal(2, form["version"]!.GetValue<long>());
        Assert.Equal(1, form["schemaVersion"]!.GetValue<long>());
        var inputs = form["fields"]!.AsArray();
        Assert.Equal(new[] { engine.Integer, engine.Text }, inputs.Select(input => (Guid)input!["fieldId"]!));
        Assert.Equal(7, (int)inputs[0]!["initialValue"]!);
        Assert.Equal("Your answer", (string?)inputs[1]!["label"]);
        Assert.True((bool)inputs[1]!["required"]!);

        var submit = path + "/submissions";
        var id = Guid.NewGuid();
        using var created = await host.Post(submit, FormBody(id, engine.Text));
        Assert.Equal(HttpStatusCode.Created, created.StatusCode);
        var receipt = JsonNode.Parse(await created.Content.ReadAsStringAsync())!.AsObject();
        Assert.Equal(4, receipt.Count);
        Assert.Equal(id, (Guid)receipt["id"]!);
        Assert.Equal(1, (long)receipt["revision"]!);
        Assert.Equal(1, (long)receipt["number"]!);
        Assert.False((bool)receipt["replayed"]!);
        using var replayed = await host.Post(submit, FormBody(id, engine.Text));
        var replay = JsonNode.Parse(await replayed.Content.ReadAsStringAsync())!.AsObject();
        Assert.Equal(HttpStatusCode.Created, replayed.StatusCode);
        Assert.True((bool)replay["replayed"]!);
        replay["replayed"] = false;
        Assert.True(JsonNode.DeepEquals(receipt, replay));
        using var changed = await host.Post(submit, FormBody(id, engine.Text, value: "different"));
        Assert.Equal(HttpStatusCode.Conflict, changed.StatusCode);
        Assert.Single(engine.Created);
    }

    [Fact]
    public async Task Forms_check_authentication_antiforgery_tenant_workspace_list_and_current_access()
    {
        var engine = new FakeEngine();
        var formId = Guid.NewGuid();
        var path = $"/forms/{formId}/2";
        var submit = path + "/submissions";
        var validBody = FormBody(Guid.NewGuid(), engine.Text);
        var tenant = "tenant";
        await using var host = await FormHost(engine, formId, () => tenant);
        host.Client.DefaultRequestHeaders.Remove("X-Test-Actor");
        host.Client.DefaultRequestHeaders.Authorization = null;
        Assert.Equal(HttpStatusCode.Unauthorized, (await host.Client.GetAsync(host.Path + path)).StatusCode);
        Assert.Equal(HttpStatusCode.Unauthorized, (await host.Post(submit, validBody)).StatusCode);
        host.Client.DefaultRequestHeaders.Add("X-Test-Actor", "issuer:reader");
        host.Client.DefaultRequestHeaders.Authorization = new("Bearer", "valid");
        tenant = "other-tenant";
        Assert.Equal(HttpStatusCode.NotFound, (await host.Client.GetAsync(host.Path + path)).StatusCode);
        Assert.Equal(HttpStatusCode.NotFound, (await host.Post(submit, validBody)).StatusCode);
        Assert.Equal(0, engine.Calls);
        tenant = "tenant";

        host.Client.DefaultRequestHeaders.Add("Cookie", "session=human");
        using var csrfFailure = await host.Post(submit, validBody);
        Assert.Equal(HttpStatusCode.BadRequest, csrfFailure.StatusCode);
        Assert.Contains("antiforgery", await csrfFailure.Content.ReadAsStringAsync());
        var token = await host.Client.GetAsync("/csrf");
        host.Client.DefaultRequestHeaders.Remove("Cookie");
        host.Client.DefaultRequestHeaders.Add("Cookie", token.Headers.GetValues("Set-Cookie").Single().Split(';')[0]);
        host.Client.DefaultRequestHeaders.Add("X-CSRF-TOKEN", await token.Content.ReadAsStringAsync());

        foreach (var endpoint in new[] { host.Path.Replace(engine.Workspace.ToString(), Guid.NewGuid().ToString()),
            host.ListsPath + "/" + Guid.NewGuid() })
        {
            Assert.Equal(HttpStatusCode.NotFound, (await host.Client.GetAsync(endpoint + path)).StatusCode);
            using var request = new StringContent(validBody, Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.NotFound, (await host.Client.PostAsync(endpoint + submit, request)).StatusCode);
        }
        Assert.Equal(HttpStatusCode.NotFound, (await host.Client.GetAsync(host.Path + $"/forms/{formId}/1")).StatusCode);
        Assert.Equal(HttpStatusCode.BadRequest, (await host.Client.GetAsync(host.Path + path + "?field=hidden")).StatusCode);

        engine.MayWrite = false;
        Assert.Equal(HttpStatusCode.NotFound, (await host.Client.GetAsync(host.Path + path)).StatusCode);
        Assert.Equal(HttpStatusCode.NotFound, (await host.Post(submit, validBody)).StatusCode);
        engine.MayWrite = true;
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, (await host.Post(submit, new string(' ', 1025))).StatusCode);
        Assert.Empty(engine.Created);
        Assert.Equal(HttpStatusCode.Created, (await host.Post(submit, validBody)).StatusCode);
        engine.MayWrite = false;
        Assert.Equal(HttpStatusCode.NotFound, (await host.Post(submit, validBody)).StatusCode);
        Assert.Single(engine.Created);
    }

    [Fact]
    public async Task Form_rejects_bad_envelopes_hidden_fields_missing_values_and_schema_drift()
    {
        var engine = new FakeEngine();
        var formId = Guid.NewGuid();
        var path = $"/forms/{formId}/2";
        var id = Guid.NewGuid();
        await using var host = await FormHost(engine, formId);
        var submit = path + "/submissions";
        var valid = FormBody(id, engine.Text);
        foreach (var body in new[]
        {
            FormBody(Guid.Empty, engine.Text),
            FormBody(id, engine.Hidden),
            FormBody(id, Guid.NewGuid()),
            FormBody(id, engine.Text, value: null),
            valid.Replace("\"Answer\"", "7"),
            valid.Replace("schemaVersion", "version"),
            valid.Replace("schemaVersion", "SchemaVersion"),
            valid.Replace("\"schemaVersion\":1", "\"schemaVersion\":1,\"schemaVersion\":1"),
            valid.Insert(1, "\"tenantId\":\"other\","),
            JsonSerializer.Serialize(new { id, schemaVersion = 1, values = new JsonObject() })
        })
            Assert.Equal(HttpStatusCode.BadRequest, (await host.Post(submit, body)).StatusCode);
        Assert.Equal(HttpStatusCode.Conflict, (await host.Post(submit, FormBody(id, engine.Text, 2))).StatusCode);

        var definition = engine.Definition;
        engine.Definition = definition with
        {
            Fields = definition.Fields.Select(field => field.Id == engine.Hidden ? field with { Required = true } : field).ToArray()
        };
        using var incompatible = await host.Post(submit, valid);
        Assert.Equal(HttpStatusCode.Conflict, incompatible.StatusCode);
        Assert.DoesNotContain(engine.Hidden.ToString(), await incompatible.Content.ReadAsStringAsync());

        engine.Definition = definition with { SchemaVersion = 2 };
        Assert.Equal(HttpStatusCode.Conflict, (await host.Client.GetAsync(host.Path + path)).StatusCode);
        Assert.Equal(HttpStatusCode.Conflict, (await host.Post(submit, valid)).StatusCode);
        Assert.Empty(engine.Created);
    }

    private static Task<Host> FormHost(FakeEngine engine, Guid formId, Func<string>? tenant = null) => Host.Create(o =>
    {
        if (tenant is not null)
            o.ActorResolver = c => c.User.FindFirst("sub") is { } claim ? new ListActor(claim.Value, tenant()) : null;
        o.Forms = new ListForms([new(tenant?.Invoke(), engine.Workspace, engine.Definition.Id, formId, 2, 1,
            [new(engine.Integer, ShowDefault: true), new(engine.Text, "Your answer", "Give a short answer", Required: true)])]);
        o.MaxRequestBodyBytes = 1024;
    }, engine: engine);

    private static string FormBody(Guid id, Guid fieldId, long schemaVersion = 1, string? value = "Answer") =>
        JsonSerializer.Serialize(new { id, schemaVersion, values = new Dictionary<Guid, string?> { [fieldId] = value } });
}
