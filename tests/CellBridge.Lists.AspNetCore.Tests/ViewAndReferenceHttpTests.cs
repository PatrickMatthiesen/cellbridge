using System.Net;
using System.Net.Http.Json;
using System.Text.Json.Nodes;
using CellBridge.Lists;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
    [Theory]
    [InlineData("Timeline")]
    [InlineData("Gallery")]
    public async Task Presentation_json_round_trips_and_rejects_untyped_styles(string layout)
    {
        await using var host = await Host.Create();
        var path = host.Path + "/views";
        var rule = new JsonObject
        {
            ["condition"] = new JsonObject { ["fieldId"] = host.Engine.Integer, ["operator"] = "GreaterThan", ["value"] = 4 },
            ["style"] = "Highlight",
            ["color"] = "Green",
            ["targetFieldId"] = host.Engine.Text
        };
        var presentation = new JsonObject { ["layout"] = layout, ["formattingRules"] = new JsonArray(rule) };
        if (layout == "Timeline")
            presentation["timeline"] = new JsonObject { ["startFieldId"] = host.Engine.Date, ["scale"] = "Month" };
        else
            presentation["gallery"] = new JsonObject { ["titleFieldId"] = host.Engine.Text, ["detailFieldIds"] = new JsonArray((JsonNode)host.Engine.Date) };
        var body = new JsonObject
        {
            ["id"] = Guid.NewGuid(), ["name"] = "Projects", ["scope"] = "Personal",
            ["query"] = new JsonObject(), ["visibleFields"] = new JsonArray((JsonNode)host.Engine.Text),
            ["presentation"] = presentation
        };
        using var response = await host.Client.PutAsJsonAsync(path, body);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var saved = (await response.Content.ReadFromJsonAsync<JsonObject>())!;
        Assert.Equal("Personal", saved["scope"]!.GetValue<string>());
        Assert.Equal(1, saved["version"]!.GetValue<int>());
        var hints = saved["presentation"]!;
        Assert.Equal(layout, hints["layout"]!.GetValue<string>());
        if (layout == "Timeline")
            Assert.Equal("Month", hints["timeline"]!["scale"]!.GetValue<string>());
        else
            Assert.Equal(host.Engine.Date, hints["gallery"]!["detailFieldIds"]![0]!.GetValue<Guid>());
        Assert.True(JsonNode.DeepEquals(rule, hints["formattingRules"]![0]));

        rule["css"] = "color: red";
        Assert.Equal(HttpStatusCode.BadRequest, (await host.Client.PutAsJsonAsync(path, body)).StatusCode);
        rule.Remove("css");
        rule["style"] = "color: red";
        Assert.Equal(HttpStatusCode.BadRequest, (await host.Client.PutAsJsonAsync(path, body)).StatusCode);
        rule["style"] = "Highlight";
        ((JsonArray)presentation["formattingRules"]!).Add((JsonNode?)null);
        Assert.Equal(HttpStatusCode.BadRequest, (await host.Client.PutAsJsonAsync(path, body)).StatusCode);
        presentation["formattingRules"] = new JsonArray(Enumerable.Range(0, ListViewPresentation.MaxFormattingRules + 1)
            .Select(_ => rule.DeepClone()).ToArray());
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, (await host.Client.PutAsJsonAsync(path, body)).StatusCode);
    }

    [Fact]
    public async Task Native_cursor_binds_filter_mode_and_each_sort_field()
    {
        await using var host = await Host.Create();
        var query = new ListQuery(
            [new(host.Engine.Text, FilterOperator.Contains, JsonValue.Create("%_")),
             new(host.Engine.Text, FilterOperator.StartsWith, JsonValue.Create("A"))],
            Limit: 1, FilterMode: ListFilterMode.Any, SortFields: [new(host.Engine.Integer, true), new(host.Engine.Text)]);
        var path = host.Path + "/records/query";
        var result = await host.Client.PostAsJsonAsync(path, new { query });
        Assert.Equal(HttpStatusCode.OK, result.StatusCode);
        var cursor = (await result.Content.ReadFromJsonAsync<JsonObject>())!["nextCursor"]!.GetValue<string>();
        Assert.Equal(HttpStatusCode.OK, (await host.Client.PostAsJsonAsync(path, new { query, cursor })).StatusCode);
        Assert.Equal(HttpStatusCode.BadRequest, (await host.Client.PostAsJsonAsync(path, new
        {
            query = query with { FilterMode = ListFilterMode.All }, cursor
        })).StatusCode);
        Assert.Equal(HttpStatusCode.BadRequest, (await host.Client.PostAsJsonAsync(path, new
        {
            query = query with { SortFields = [new(host.Engine.Integer), new(host.Engine.Text)] }, cursor
        })).StatusCode);
        Assert.Equal(2, host.Engine.Queries);
    }

    [Fact]
    public async Task Conditional_view_delete_and_reference_batch_forward_only_valid_requests()
    {
        await using var host = await Host.Create(configure: o => o.Limits = new() { MaxReferenceResolutions = 1 });
        var view = Guid.NewGuid();
        var deletePath = host.Path + "/views/" + view;
        Assert.Equal(HttpStatusCode.BadRequest, (await host.Client.DeleteAsync(deletePath + "?expectedVersion=0")).StatusCode);
        Assert.Equal(HttpStatusCode.BadRequest, (await host.Client.DeleteAsync(deletePath + "?expectedVersion=2&scope=unknown")).StatusCode);
        Assert.Null(host.Engine.LastViewDelete);
        Assert.Equal(HttpStatusCode.NoContent,
            (await host.Client.DeleteAsync(deletePath + "?expectedVersion=2&scope=personal")).StatusCode);
        Assert.Equal((view, 2L, ListViewScope.Personal), host.Engine.LastViewDelete);

        var lookup = new ReferenceLookup(host.Engine.Record.Id, host.Engine.Reference);
        var resolvePath = host.Path + "/references/resolve";
        var tooMany = await host.Client.PostAsJsonAsync(resolvePath, new ResolveReferencesRequest([lookup, lookup]));
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, tooMany.StatusCode);
        Assert.Null(host.Engine.LastReferenceLookups);
        var resolved = await host.Client.PostAsJsonAsync(resolvePath, new ResolveReferencesRequest([lookup]));
        Assert.Equal(HttpStatusCode.OK, resolved.StatusCode);
        Assert.Equal(lookup, Assert.Single(host.Engine.LastReferenceLookups!));
        var item = Assert.Single((await resolved.Content.ReadFromJsonAsync<ReferenceResolution[]>())!);
        Assert.Equal(lookup.RecordId, item.RecordId);
        Assert.Equal(lookup.FieldId, item.FieldId);
    }
}
