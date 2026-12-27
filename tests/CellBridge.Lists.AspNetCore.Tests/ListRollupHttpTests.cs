using System.Net;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
    private const string RollupPath = "/records/rollup";

    [Fact]
    public async Task Rollup_requires_opt_in_authentication_and_antiforgery()
    {
        await using var disabled = await Host.Create();
        using var missing = await disabled.Post(RollupPath, SeedRollup(disabled.Engine));
        Assert.Equal(HttpStatusCode.NotFound, missing.StatusCode);
        Assert.Equal(0, disabled.Engine.Calls);

        await using var host = await Host.Create(o => o.EnableRollups = true);
        var body = SeedRollup(host.Engine);
        host.Client.DefaultRequestHeaders.Remove("X-Test-Actor");
        using var unauthenticated = await host.Post(RollupPath, body);
        Assert.Equal(HttpStatusCode.Unauthorized, unauthenticated.StatusCode);
        host.Client.DefaultRequestHeaders.Add("X-Test-Actor", "issuer:reader");
        host.Client.DefaultRequestHeaders.Authorization = null;
        using var csrf = await host.Post(RollupPath, body);
        Assert.Equal(HttpStatusCode.BadRequest, csrf.StatusCode);
        Assert.Contains("antiforgery", await csrf.Content.ReadAsStringAsync());
        Assert.Equal(0, host.Engine.Calls);

        using var token = await host.Client.GetAsync("/csrf");
        host.Client.DefaultRequestHeaders.Add("X-CSRF-TOKEN", await token.Content.ReadAsStringAsync());
        host.Client.DefaultRequestHeaders.Add("Cookie", token.Headers.GetValues("Set-Cookie").Single().Split(';')[0]);
        using var accepted = await host.Post(RollupPath, body);
        Assert.Equal(HttpStatusCode.OK, accepted.StatusCode);
    }

    [Fact]
    public async Task Rollup_returns_ordered_buckets_without_child_or_parent_values()
    {
        await using var host = await Host.Create(o =>
        {
            o.EnableRollups = true;
            o.Limits = new ListLimits { MaxPageSize = 1 };
        });
        var engine = host.Engine;
        using var response = await host.Post(RollupPath, SeedRollup(engine));
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.True(response.Headers.CacheControl!.NoStore);
        Assert.True(response.Headers.CacheControl.Private);
        var json = await response.Content.ReadAsStringAsync();
        var result = JsonSerializer.Deserialize<ListRollupResult>(json, SummaryJson)!;
        Assert.Equal(engine.RollupParent!.Id, result.ParentListId);
        Assert.Equal(engine.Reference, result.ReferenceFieldId);
        Assert.Equal(3, result.ParentSchemaVersion);
        Assert.Equal(engine.RollupParentIds, result.Parents.Select(parent => parent.ParentRecordId));
        Assert.Equal([0, 2], result.Parents.Select(parent => parent.Summary.RecordCount));
        Assert.Equal([null, null], result.Parents[0].Summary.Values);
        Assert.Equal(["9007199254740994", "4503599627370497"], result.Parents[1].Summary.Values);
        Assert.Equal(4, engine.Queries);
        Assert.Equal(1, engine.RollupParentChecks);
        Assert.DoesNotContain("private parent", json);
        Assert.DoesNotContain("hidden value", json);
        foreach (var row in engine.Candidates!) Assert.DoesNotContain(row.Id.ToString(), json);
    }

    [Fact]
    public async Task Rollup_hides_missing_parent_records_and_denied_parent_lists()
    {
        await using var host = await Host.Create(o => o.EnableRollups = true);
        var body = SeedRollup(host.Engine);
        host.Engine.CanReadRollupParent = false;
        using var denied = await host.Post(RollupPath, body);
        Assert.Equal(HttpStatusCode.NotFound, denied.StatusCode);
        Assert.Equal(0, host.Engine.RollupParentChecks);

        host.Engine.CanReadRollupParent = true;
        host.Engine.RollupParentIds = [host.Engine.RollupParentIds[1]];
        using var missing = await host.Post(RollupPath, body);
        Assert.Equal(HttpStatusCode.NotFound, missing.StatusCode);
        Assert.Equal(await denied.Content.ReadAsStringAsync(), await missing.Content.ReadAsStringAsync());
        Assert.Equal(1, host.Engine.RollupParentChecks);
        Assert.Equal(0, host.Engine.Queries);
    }

    [Theory]
    [InlineData("child", HttpStatusCode.Conflict)]
    [InlineData("parent", HttpStatusCode.Conflict)]
    [InlineData("read-revoked", HttpStatusCode.NotFound)]
    public async Task Rollup_discards_aggregates_when_a_list_changes_between_pages(string change, HttpStatusCode status)
    {
        await using var host = await Host.Create(o =>
        {
            o.EnableRollups = true;
            o.Limits = new ListLimits { MaxPageSize = 1 };
        });
        var engine = host.Engine;
        var body = SeedRollup(engine);
        var reading = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var resume = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        engine.QueryWait = async ct =>
        {
            if (engine.Queries != 2) return;
            reading.SetResult();
            await resume.Task.WaitAsync(ct);
        };
        var pending = host.Post(RollupPath, body);
        try
        {
            await reading.Task.WaitAsync(TimeSpan.FromSeconds(10));
            switch (change)
            {
                case "child":
                    var changed = engine.Candidates!.Where(row => row.Values[engine.Boolean.ToString("D")]!.GetValue<bool>())
                        .MinBy(row => row.Id)!;
                    var values = (JsonObject)changed.Values.DeepClone();
                    values[engine.Decimal.ToString("D")] = 17;
                    engine.Candidates = engine.Candidates!.Select(row => row.Id == changed.Id
                        ? row with { Values = values, Revision = row.Revision + 1 } : row).ToArray();
                    engine.ExchangeVersion++;
                    break;
                case "parent":
                    engine.RollupParentIds = [engine.RollupParentIds[1]];
                    engine.RollupParentVersion++;
                    break;
                case "read-revoked":
                    engine.CanReadRollupParent = false;
                    break;
            }
        }
        finally { resume.TrySetResult(); }
        using var response = await pending;
        Assert.Equal(status, response.StatusCode);
        using var error = JsonDocument.Parse(await response.Content.ReadAsStringAsync());
        Assert.False(error.RootElement.TryGetProperty("parents", out _));
        Assert.False(error.RootElement.TryGetProperty("columns", out _));
    }

    [Fact]
    public async Task Rollup_rejects_excess_parents_and_arbitrary_projection_before_querying()
    {
        await using var host = await Host.Create(o => o.EnableRollups = true);
        var request = JsonNode.Parse(SeedRollup(host.Engine))!.AsObject();
        request["parentRecordIds"] = JsonSerializer.SerializeToNode(
            Enumerable.Range(0, ListRollups.MaxParents + 1).Select(_ => Guid.NewGuid()));
        using var tooMany = await host.Post(RollupPath, request.ToJsonString());
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, tooMany.StatusCode);
        Assert.Contains("100 parent record limit", await tooMany.Content.ReadAsStringAsync());

        request["parentRecordIds"] = JsonSerializer.SerializeToNode(host.Engine.RollupParentIds);
        request["parentListId"] = Guid.NewGuid().ToString();
        using var projection = await host.Post(RollupPath, request.ToJsonString());
        Assert.Equal(HttpStatusCode.BadRequest, projection.StatusCode);
        Assert.Equal(0, host.Engine.Calls);
    }

    [Fact]
    public async Task Rollup_rejects_an_oversized_child_query_even_when_only_one_child_belongs_to_a_selected_parent()
    {
        await using var host = await Host.Create(o => o.EnableRollups = true);
        var engine = host.Engine;
        var body = SeedRollup(engine);
        var unrelated = engine.Candidates![2];
        engine.Candidates = [engine.Candidates[0], .. Enumerable.Range(0, ListRollups.MaxChildRecords)
            .Select(_ => unrelated with { Id = Guid.NewGuid() })];
        using var response = await host.Post(RollupPath, body);
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, response.StatusCode);
        Assert.Contains("10,000 child query record limit", await response.Content.ReadAsStringAsync());
    }

    private static string SeedRollup(FakeEngine engine)
    {
        var parentListId = engine.Definition.Fields.Single(field => field.Id == engine.Reference).ReferenceListId!.Value;
        engine.RollupParent = new(parentListId, engine.Workspace, "private parent", 3, []);
        var project = Guid.NewGuid();
        engine.RollupParentIds = [Guid.NewGuid(), project];
        engine.Candidates = [Row(project, 9007199254740993m), Row(project, 1m), Row(Guid.NewGuid(), 42m),
            Row(null, 42m), Row(project, 42m, false)];
        return JsonSerializer.Serialize(new ListRollupRequest(1, 3, engine.Reference, engine.RollupParentIds,
            new([new(engine.Boolean, FilterOperator.Equal, JsonValue.Create(true))], Limit: 1),
            [new(engine.Decimal, ListSummaryOperator.Sum), new(engine.Decimal, ListSummaryOperator.Average)]), SummaryJson);

        ListRecord Row(Guid? parent, decimal amount, bool include = true)
        {
            var values = (JsonObject)engine.Record.Values.DeepClone();
            values[engine.Reference.ToString("D")] = parent?.ToString("D");
            values[engine.Boolean.ToString("D")] = include;
            values[engine.Decimal.ToString("D")] = amount;
            return engine.Record with { Id = Guid.NewGuid(), Values = values };
        }
    }

    private sealed partial class FakeEngine : IListRollupParentReader
    {
        public ListDefinition? RollupParent { get; set; }
        public Guid[] RollupParentIds { get; set; } = [];
        public bool CanReadRollupParent { get; set; } = true;
        public int RollupParentVersion { get; set; }
        public int RollupParentChecks { get; private set; }

        public async Task VerifyRollupParentsAsync(ListActor actor, Guid workspaceId, Guid listId, long schemaVersion,
            IReadOnlyList<Guid> recordIds, CancellationToken ct)
        {
            RollupParentChecks++;
            var definition = await GetListAsync(actor, workspaceId, listId, ct);
            if (definition.SchemaVersion != schemaVersion) throw new ListException(ListFailure.Conflict, "The list schema changed.");
            if (recordIds.Any(id => !RollupParentIds.Contains(id)))
                throw new ListException(ListFailure.NotFound, "private parent record");
        }
    }
}
