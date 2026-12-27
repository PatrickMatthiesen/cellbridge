using System.Net;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
    [Theory]
    [InlineData("native")]
    [InlineData("odata")]
    [InlineData("csv")]
    [InlineData("xlsx")]
    public async Task Maximum_unicode_actor_can_page_only_with_the_same_subject_and_tenant(string format)
    {
        var original = new ListActor(new string('界', 1024), new string('語', 1024));
        var actor = original;
        await using var host = await Host.Create(o => o.ActorResolver = _ => actor);
        using var first = await Page(null);
        first.EnsureSuccessStatusCode();
        var next = format switch
        {
            "native" => JsonNode.Parse(await first.Content.ReadAsStringAsync())!["nextCursor"]!.GetValue<string>(),
            "odata" => JsonNode.Parse(await first.Content.ReadAsStringAsync())!["@odata.nextLink"]!.GetValue<string>(),
            _ => first.Headers.GetValues(NextExportCursor).Single()
        };
        Assert.InRange(next.Length, 1, 8192);
        actor = original with { TenantId = original.TenantId![..^1] + "界" };
        using var differentTenant = await Page(next);
        Assert.Equal(HttpStatusCode.BadRequest, differentTenant.StatusCode);
        actor = original with { Subject = original.Subject[..^1] + "語" };
        using var differentSubject = await Page(next);
        Assert.Equal(HttpStatusCode.BadRequest, differentSubject.StatusCode);
        actor = original;
        using var resumed = await Page(next);
        Assert.Equal(HttpStatusCode.OK, resumed.StatusCode);
        Assert.Equal(host.Engine.Record.Id, host.Engine.LastQuery!.AfterRecordId);
        Assert.Equal(2, host.Engine.Queries);

        Task<HttpResponseMessage> Page(string? cursor) => format switch
        {
            "native" => host.Post("/records/query", JsonSerializer.Serialize(new { query = new { limit = 1 }, cursor })),
            "odata" => host.Client.GetAsync(cursor ?? host.Path + "/odata/Records"),
            _ => host.Client.GetAsync(host.Path + "/export." + format + "?limit=1" +
                (cursor is null ? "" : "&cursor=" + cursor))
        };
    }

    [Fact]
    public async Task Null_and_empty_tenants_do_not_share_cursors()
    {
        string? tenant = null;
        await using var host = await Host.Create(o => o.ActorResolver = _ => new ListActor("reader", tenant));
        using var first = await host.Client.GetAsync(host.Path + "/export.csv");
        var cursor = first.Headers.GetValues(NextExportCursor).Single();
        tenant = "";
        using var second = await host.Client.GetAsync(host.Path + "/export.csv?cursor=" + cursor);
        Assert.Equal(HttpStatusCode.BadRequest, second.StatusCode);
        Assert.Equal(1, host.Engine.Queries);
    }

    [Fact]
    public async Task Chunked_json_accepts_exact_limit_and_rejects_overflow_duplicates_and_excess_depth()
    {
        const int limit = 16385;
        await using var host = await Host.Create(o => o.MaxRequestBodyBytes = limit,
            requestSetup: context => Assert.Null(context.Request.ContentLength));
        var body = JsonSerializer.Serialize(new { query = new { filters = new[]
            { new { fieldId = host.Engine.Text, @operator = "Equal", value = "text" } } } }).PadRight(limit);
        Assert.Equal(HttpStatusCode.OK, await Send(body));
        Assert.Equal("text", Assert.Single(host.Engine.LastQuery!.Filters!).Value!.GetValue<string>());
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, await Send(body + " "));
        Assert.Equal(HttpStatusCode.BadRequest, await Send("""{"query":{"limit":1,"limit":2}}"""));
        Assert.Equal(HttpStatusCode.BadRequest, await Send(new string('[', 33) + new string(']', 33)));
        Assert.Equal(1, host.Engine.Queries);

        async Task<HttpStatusCode> Send(string json)
        {
            using var request = new HttpRequestMessage(HttpMethod.Post, host.Path + "/records/query")
            {
                Content = new ChunkedJson(Encoding.UTF8.GetBytes(json))
            };
            request.Headers.TransferEncodingChunked = true;
            request.Content.Headers.ContentType = new("application/json");
            using var response = await host.Client.SendAsync(request);
            return response.StatusCode;
        }
    }

    private sealed class ChunkedJson(byte[] bytes) : HttpContent
    {
        protected override bool TryComputeLength(out long length) { length = 0; return false; }
        protected override async Task SerializeToStreamAsync(Stream stream, TransportContext? context)
        {
            for (var offset = 0; offset < bytes.Length; offset += 4096)
                await stream.WriteAsync(bytes.AsMemory(offset, Math.Min(4096, bytes.Length - offset)));
        }
    }
}
