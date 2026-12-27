using System.Net;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
    private const string SummaryPath = "/records/summary";
    private static readonly JsonSerializerOptions SummaryJson = new(JsonSerializerDefaults.Web)
    {
        Converters = { new JsonStringEnumConverter() }
    };

    [Fact]
    public async Task Summary_requires_opt_in_and_the_existing_read_scope_and_antiforgery()
    {
        await using var disabled = await Host.Create();
        using var missing = await disabled.Post(SummaryPath, SummaryBody(new(1, new(), [])));
        Assert.Equal(HttpStatusCode.NotFound, missing.StatusCode);
        Assert.Equal(0, disabled.Engine.Calls);

        await using var host = await Host.Create(o => o.EnableSummaries = true);
        var body = SummaryBody(new(1, new(), []));
        host.Client.DefaultRequestHeaders.Remove("X-Test-Actor");
        using var unauthenticated = await host.Post(SummaryPath, body);
        Assert.Equal(HttpStatusCode.Unauthorized, unauthenticated.StatusCode);
        host.Client.DefaultRequestHeaders.Add("X-Test-Actor", "issuer:reader");
        host.Client.DefaultRequestHeaders.Authorization = null;
        using var csrf = await host.Post(SummaryPath, body);
        Assert.Equal(HttpStatusCode.BadRequest, csrf.StatusCode);
        Assert.Contains("antiforgery", await csrf.Content.ReadAsStringAsync());
        Assert.Equal(0, host.Engine.Calls);

        host.Client.DefaultRequestHeaders.Authorization = new("Bearer", "valid");
        var wrongScope = host.Path.Replace(host.Engine.Workspace.ToString(), Guid.NewGuid().ToString());
        using var forbidden = await host.Client.PostAsync(wrongScope + SummaryPath, new StringContent(body, Encoding.UTF8, "application/json"));
        Assert.Equal(HttpStatusCode.NotFound, forbidden.StatusCode);
        Assert.DoesNotContain("secret workspace details", await forbidden.Content.ReadAsStringAsync());
        await host.Engine.ArchiveListAsync(new("issuer:reader"), host.Engine.Workspace, host.Engine.Definition.Id, new(1, 0));
        using var archived = await host.Post(SummaryPath, body);
        Assert.Equal(HttpStatusCode.NotFound, archived.StatusCode);
        Assert.Equal(0, host.Engine.Queries);
    }

    [Fact]
    public async Task Summary_follows_filtered_pages_and_only_exposes_requested_group_keys_and_aggregates()
    {
        await using var host = await Host.Create(o =>
        {
            o.EnableSummaries = true;
            o.Limits = new ListLimits { MaxPageSize = 1 };
        });
        var engine = host.Engine;
        var status = new ListField(Guid.NewGuid(), "Private status field", ListFieldType.Choice,
            Choices: [new("planned", "Private choice label"), new("done", "Completed")]);
        var budget = new ListField(Guid.NewGuid(), "Private budget field", ListFieldType.Money, CurrencyCode: "USD");
        engine.Definition = engine.Definition with { Fields = [.. engine.Definition.Fields, status, budget] };
        engine.Candidates = [Row("planned", 9007199254740993m, true), Row("planned", 1m, true),
            Row(null, null, true), Row("done", 123m, false)];
        var request = new ListSummaryRequest(1, new([new(engine.Boolean, FilterOperator.Equal, JsonValue.Create(true))], Limit: 1),
            [new(budget.Id, ListSummaryOperator.Sum), new(engine.Hidden, ListSummaryOperator.CountNonEmpty)], status.Id);

        using var response = await host.Post(SummaryPath, SummaryBody(request));
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.True(response.Headers.CacheControl!.NoStore);
        Assert.True(response.Headers.CacheControl.Private);
        Assert.Equal(3, engine.Queries);
        var json = await response.Content.ReadAsStringAsync();
        var result = JsonSerializer.Deserialize<ListSummaryResult>(json, SummaryJson)!;
        Assert.Equal(3, result.Global.RecordCount);
        Assert.Equal(["9007199254740994", "3"], result.Global.Values);
        Assert.Equal("USD", result.Columns[0].CurrencyCode);
        Assert.Equal([null, "planned"], result.Groups.Select(group => group.Key));
        Assert.Equal([null, "1"], result.Groups[0].Summary.Values);
        Assert.Equal(["9007199254740994", "2"], result.Groups[1].Summary.Values);
        foreach (var privateValue in new[] { "Private status field", "Private budget field", "Private choice label",
            "issuer:reader", "hidden value", "done", engine.Candidates[0].Id.ToString(), "9007199254740993" })
            Assert.DoesNotContain(privateValue, json);

        ListRecord Row(string? key, decimal? amount, bool include)
        {
            var values = (JsonObject)engine.Record.Values.DeepClone();
            values[status.Id.ToString()] = key;
            values[engine.Boolean.ToString()] = include;
            if (amount is not null) values[budget.Id.ToString()] = amount.Value;
            return engine.Record with { Id = Guid.NewGuid(), Values = values };
        }
    }

    [Fact]
    public async Task Summary_rejects_bad_operators_fields_and_paging_before_querying()
    {
        await using var host = await Host.Create(o => o.EnableSummaries = true);
        var engine = host.Engine;
        var sum = new ListSummaryMeasure(engine.Integer, ListSummaryOperator.Sum);
        var request = new ListSummaryRequest(1, new(), [sum]);
        foreach (var invalid in new[]
        {
            request with { Measures = [new(engine.Text, ListSummaryOperator.Sum)] },
            request with { Measures = [new(Guid.NewGuid(), ListSummaryOperator.CountNonEmpty)] },
            request with { Measures = [new(engine.Integer, (ListSummaryOperator)99)] },
            request with { Measures = [sum, sum] },
            request with { Measures = [null!] },
            request with { GroupByFieldId = engine.Reference },
            request with { Query = new(AfterRecordId: Guid.NewGuid()) },
            request with { Query = new(Filters: [null!]) }
        })
        {
            using var response = await host.Post(SummaryPath, SummaryBody(invalid));
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        }
        using var cursor = await host.Post(SummaryPath + "?cursor=forbidden", SummaryBody(request));
        Assert.Equal(HttpStatusCode.BadRequest, cursor.StatusCode);
        using var stale = await host.Post(SummaryPath, SummaryBody(request with { SchemaVersion = 2 }));
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        using var exceeded = await host.Post(SummaryPath,
            SummaryBody(request with { Measures = Enumerable.Repeat(sum, ListSummaries.MaxMeasures + 1).ToArray() }));
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, exceeded.StatusCode);
        Assert.Contains("16 measure limit", await exceeded.Content.ReadAsStringAsync());
        Assert.Equal(0, engine.Queries);
    }

    [Fact]
    public async Task Summary_returns_a_conflict_without_aggregates_after_a_change_between_pages()
    {
        await using var host = await Host.Create(o =>
        {
            o.EnableSummaries = true;
            o.Limits = new ListLimits { MaxPageSize = 1 };
        });
        var engine = host.Engine;
        engine.Candidates = [engine.Record, engine.Record with { Id = Guid.NewGuid() }];
        engine.QueryWait = _ =>
        {
            if (engine.Queries == 2) engine.ExchangeVersion++;
            return Task.CompletedTask;
        };
        using var response = await host.Post(SummaryPath,
            SummaryBody(new(1, new(Limit: 1), [new(engine.Integer, ListSummaryOperator.Sum)])));
        Assert.Equal(HttpStatusCode.Conflict, response.StatusCode);
        Assert.Equal(2, engine.Queries);
        using var error = JsonDocument.Parse(await response.Content.ReadAsStringAsync());
        Assert.Equal("Conflict", error.RootElement.GetProperty("error").GetString());
        Assert.False(error.RootElement.TryGetProperty("global", out _));
        Assert.False(error.RootElement.TryGetProperty("groups", out _));
    }

    private static string SummaryBody(ListSummaryRequest request) => JsonSerializer.Serialize(request, SummaryJson);
}
