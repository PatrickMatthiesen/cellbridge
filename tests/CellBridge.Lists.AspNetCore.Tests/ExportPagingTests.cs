using System.IO.Compression;
using System.Net;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml.Linq;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
    private const string NextExportCursor = "X-CellBridge-Export-Next-Cursor";

    [Theory]
    [InlineData("csv", "csv")]
    [InlineData("xlsx", "xlsx")]
    [InlineData("csv", "xlsx")]
    public async Task Exports_follow_filtered_sorted_pages_across_formats(string firstFormat, string secondFormat)
    {
        await using var host = await Host.Create(configure: o => o.EnableOData = false);
        var engine = host.Engine;
        var highest = Row(9);
        var excluded = Row(2);
        engine.Candidates = [excluded, engine.Record, highest];
        var field = $"f_{engine.Integer:N}";
        var options = $"?fields={engine.Text}&limit=1&filter={field}%20ge%204&sort={field}%20desc";
        using var first = await host.Client.GetAsync(host.Path + "/export." + firstFormat + options, HttpCompletionOption.ResponseHeadersRead);
        Assert.Equal(HttpStatusCode.OK, first.StatusCode);
        Assert.Null(first.Content.Headers.ContentLength);
        Assert.Equal("true", first.Headers.GetValues("X-CellBridge-Export-Has-More").Single());
        var cursor = first.Headers.GetValues(NextExportCursor).Single();
        Assert.DoesNotContain(highest.Id.ToString(), cursor);
        Assert.Contains(highest.Id.ToString(), await ReadExport(first, firstFormat));

        using var next = await host.Client.GetAsync(host.Path + "/export." + secondFormat + options + "&cursor=" + cursor);
        Assert.Equal(HttpStatusCode.OK, next.StatusCode);
        Assert.Equal("false", next.Headers.GetValues("X-CellBridge-Export-Has-More").Single());
        Assert.False(next.Headers.Contains(NextExportCursor));
        Assert.Equal(highest.Id, engine.LastQuery!.AfterRecordId);
        var text = await ReadExport(next, secondFormat);
        Assert.Contains(engine.Record.Id.ToString(), text);
        Assert.DoesNotContain(highest.Id.ToString(), text);
        Assert.DoesNotContain(excluded.Id.ToString(), text);

        ListRecord Row(int value) => engine.Record with
        {
            Id = Guid.NewGuid(), Number = value,
            Values = new JsonObject { [engine.Integer.ToString()] = value }
        };

        static async Task<string> ReadExport(HttpResponseMessage response, string format)
        {
            if (format == "csv") return await response.Content.ReadAsStringAsync();
            using var archive = new ZipArchive(new MemoryStream(await response.Content.ReadAsByteArrayAsync()));
            using var sheet = archive.GetEntry("xl/worksheets/sheet1.xml")!.Open();
            return XDocument.Load(sheet).Root!.Value;
        }
    }

    [Fact]
    public async Task Export_cursor_binds_projection_query_and_tenant_and_cannot_page_native_records()
    {
        var tenant = "tenant-a";
        await using var host = await Host.Create(configure: o => o.ActorResolver = _ => new ListActor("reader", tenant));
        var field = $"f_{host.Engine.Integer:N}";
        var route = host.Path + "/export.csv";
        var options = $"?fields={host.Engine.Text}&limit=1&filter={field}%20ge%204&sort={field}%20desc";
        using var response = await host.Client.GetAsync(route + options);
        var cursor = response.Headers.GetValues(NextExportCursor).Single();
        foreach (var changed in new[]
        {
            options.Replace(host.Engine.Text.ToString(), host.Engine.Hidden.ToString()),
            options.Replace("limit=1", "limit=2"),
            options.Replace("ge", "gt"),
            options.Replace("desc", "asc"),
            options + "&cursor=duplicate"
        })
            Assert.Equal(HttpStatusCode.BadRequest, (await host.Client.GetAsync(route + changed + "&cursor=" + cursor)).StatusCode);

        var body = JsonSerializer.Serialize(new { query = host.Engine.LastQuery, cursor }, JsonSerializerOptions.Web);
        Assert.Equal(HttpStatusCode.BadRequest, (await host.Post("/records/query", body)).StatusCode);
        tenant = "tenant-b";
        Assert.Equal(HttpStatusCode.BadRequest, (await host.Client.GetAsync(route + options + "&cursor=" + cursor)).StatusCode);
        Assert.Equal(1, host.Engine.Queries);
    }

    [Fact]
    public async Task Export_options_enforce_filter_page_and_sort_bounds_before_query()
    {
        await using var host = await Host.Create(configure: o => o.Limits = new ListLimits { MaxPageSize = 1, MaxFilters = 1, MaxRecordBytes = 8 });
        var field = $"f_{host.Engine.Integer:N}";
        var route = host.Path + "/export.xlsx?";
        foreach (var options in new[] { "limit=2", "limit=0", "sort=unknown", $"sort={field}%20bad", "filter=bad", "cursor=bad", "afterRecordId=" + Guid.NewGuid() })
            Assert.Equal(HttpStatusCode.BadRequest, (await host.Client.GetAsync(route + options)).StatusCode);
        var filters = Uri.EscapeDataString($"{field} ge 1 and {field} le 7");
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, (await host.Client.GetAsync(route + "filter=" + filters)).StatusCode);
        var oversized = Uri.EscapeDataString($"f_{host.Engine.Text:N} eq 'too long'");
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, (await host.Client.GetAsync(route + "filter=" + oversized)).StatusCode);
        Assert.Equal(0, host.Engine.Queries);
    }

    [Fact]
    public async Task Csv_preserves_embedded_quotes_unicode_and_line_breaks_and_protects_formula_headers()
    {
        await using var host = await Host.Create();
        var engine = host.Engine;
        engine.Definition = engine.Definition with { Fields = [new(engine.Text, " +header", ListFieldType.Text)] };
        engine.Record.Values[engine.Text.ToString()] = "\t=1,\"🌿\"\r\nnext";
        var csv = await host.Client.GetStringAsync(host.Path + "/export.csv");
        Assert.Equal($"id,number,\"' +header\"\r\n{engine.Record.Id},42,\"'\t=1,\"\"🌿\"\"\r\nnext\"\r\n", csv);
    }
}
