using System.Net;
using System.Net.Http.Json;
using System.Text.Json.Nodes;
using CellBridge.Lists;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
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
