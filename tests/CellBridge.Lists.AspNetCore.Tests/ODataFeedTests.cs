using System.Net;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;
using CellBridge.Lists;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Http.Features;
using Microsoft.AspNetCore.WebUtilities;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Odata_records_preserve_scalar_types_nulls_and_escaping(bool ieee754)
    {
        await using var host = await Host.Create(configureServices: services =>
            services.ConfigureHttpJsonOptions(options => options.SerializerOptions.Encoder = JavaScriptEncoder.Default));
        var engine = host.Engine;
        var timestamp = Guid.NewGuid();
        var choice = Guid.NewGuid();
        var missing = Guid.NewGuid();
        engine.Definition = engine.Definition with
        {
            Fields = [.. engine.Definition.Fields, new(timestamp, "Timestamp", ListFieldType.Timestamp),
                new(choice, "Choice", ListFieldType.Choice, Choices: [new("option", "Option")]),
                new(missing, "Missing", ListFieldType.Integer)]
        };
        const string text = "Quote \" backslash \\ newline \n <tag>& café";
        const string time = "2026-10-13T20:01:02.1234567Z";
        const string reference = "01234567-89ab-cdef-0123-456789abcdef";
        engine.Record.Values[engine.Text.ToString()] = text;
        engine.Record.Values[engine.Integer.ToString()] = JsonNode.Parse("9223372036854775807");
        engine.Record.Values[engine.Decimal.ToString()] = null;
        engine.Record.Values[engine.Reference.ToString()] = reference;
        engine.Record.Values[timestamp.ToString()] = time;
        engine.Record.Values[choice.ToString()] = "option";
        host.Client.DefaultRequestHeaders.Accept.ParseAdd($"application/json;IEEE754Compatible={ieee754.ToString().ToLowerInvariant()}");

        using var response = await host.Client.GetAsync(host.Path + "/odata/Records?$top=1");
        response.EnsureSuccessStatusCode();
        Assert.Equal("4.0", Assert.Single(response.Headers.GetValues("OData-Version")));
        Assert.Equal("application/json", response.Content.Headers.ContentType!.MediaType);
        Assert.Contains(response.Content.Headers.ContentType.Parameters,
            p => p.Name == "IEEE754Compatible" && p.Value == ieee754.ToString().ToLowerInvariant());
        var body = await response.Content.ReadAsStringAsync();
        Assert.Contains(@"\u003Ctag\u003E\u0026", body);
        using var document = JsonDocument.Parse(body);
        var row = Assert.Single(document.RootElement.GetProperty("value").EnumerateArray());
        Assert.Equal(engine.Record.Id, row.GetProperty("Id").GetGuid());
        Assert.Equal(ieee754 ? "\"42\"" : "42", row.GetProperty("Number").GetRawText());
        Assert.Equal(ieee754 ? "\"1\"" : "1", row.GetProperty("Revision").GetRawText());
        Assert.Equal(ieee754 ? "\"9223372036854775807\"" : "9223372036854775807",
            row.GetProperty("f_" + engine.Integer.ToString("N")).GetRawText());
        Assert.Equal(text, row.GetProperty("f_" + engine.Text.ToString("N")).GetString());
        Assert.True(row.GetProperty("f_" + engine.Boolean.ToString("N")).GetBoolean());
        Assert.Equal("2026-10-13", row.GetProperty("f_" + engine.Date.ToString("N")).GetString());
        Assert.Equal(time, row.GetProperty("f_" + timestamp.ToString("N")).GetString());
        Assert.Equal("option", row.GetProperty("f_" + choice.ToString("N")).GetString());
        Assert.Equal(reference, row.GetProperty("f_" + engine.Reference.ToString("N")).GetString());
        Assert.Equal(JsonValueKind.Null, row.GetProperty("f_" + engine.Decimal.ToString("N")).ValueKind);
        Assert.Equal(JsonValueKind.Null, row.GetProperty("f_" + missing.ToString("N")).ValueKind);
        Assert.False(row.TryGetProperty("f_" + engine.Hidden.ToString("N"), out _));
    }

    [Fact]
    public async Task Odata_next_links_keep_projection_filter_and_sort_across_pages()
    {
        await using var host = await Host.Create(configure: o => o.Limits = new ListLimits { MaxPageSize = 1 });
        var engine = host.Engine;
        var integer = "f_" + engine.Integer.ToString("N");
        var selection = "Id," + integer;
        const string text = "A&B + '50%'";
        var filter = "f_" + engine.Text.ToString("N") + " eq 'A&B + ''50%''' and " + integer + " gt 0";
        engine.Candidates = Enumerable.Range(1, 3).Select(number => engine.Record with
        {
            Id = Guid.NewGuid(),
            Values = new JsonObject { [engine.Text.ToString()] = text, [engine.Integer.ToString()] = number }
        }).ToArray();
        var url = host.Path + "/odata/Records" + QueryString.Create(new Dictionary<string, string?>
        {
            ["$select"] = selection,
            ["$filter"] = filter,
            ["$orderby"] = integer + " desc"
        });
        var context = host.Path + "/odata/$metadata#Records(" + selection + ")";
        Guid? previous = null;
        for (var number = 3; number >= 1; number--)
        {
            using var page = JsonDocument.Parse(await host.Client.GetStringAsync(url));
            Assert.Equal(context, page.RootElement.GetProperty("@odata.context").GetString());
            Assert.Equal(previous, engine.LastQuery!.AfterRecordId);
            var row = Assert.Single(page.RootElement.GetProperty("value").EnumerateArray());
            Assert.Equal(number, row.GetProperty(integer).GetInt32());
            Assert.Equal(2, row.EnumerateObject().Count());
            previous = row.GetProperty("Id").GetGuid();
            if (number == 1) Assert.False(page.RootElement.TryGetProperty("@odata.nextLink", out _));
            else
            {
                url = page.RootElement.GetProperty("@odata.nextLink").GetString()!;
                Assert.StartsWith(host.Path + "/odata/Records?", url);
                var args = QueryHelpers.ParseQuery(url[url.IndexOf('?')..]);
                Assert.Equal(selection, Assert.Single(args["$select"]));
                Assert.Equal(filter, Assert.Single(args["$filter"]));
                Assert.Equal(integer + " desc", Assert.Single(args["$orderby"]));
                Assert.NotEmpty(Assert.Single(args["$skiptoken"])!);
            }
        }
    }

    [Fact]
    public async Task Odata_long_and_invalid_filters_return_validation_errors()
    {
        await using var host = await Host.Create();
        var field = "f_" + host.Engine.Text.ToString("N");
        var prefix = field + " eq '";
        var filters = new[]
        {
            "",
            prefix + "value' and ",
            prefix + new string('\'', 8100) + "!",
            prefix + new string('a', 8192) + "'"
        };
        foreach (var filter in filters)
        {
            using var response = await host.Client.GetAsync(host.Path + "/odata/Records" + QueryString.Create("$filter", filter));
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
            using var error = JsonDocument.Parse(await response.Content.ReadAsStringAsync());
            Assert.Equal("Validation", error.RootElement.GetProperty("error").GetString());
        }
        Assert.Equal(0, host.Engine.Queries);
    }

    [Fact]
    public async Task Odata_large_rows_keep_the_json_envelope_valid_across_writes()
    {
        await using var host = await Host.Create();
        var engine = host.Engine;
        engine.Definition = engine.Definition with
        {
            Fields = engine.Definition.Fields.Select(field => field.Id == engine.Text ? field with { MaxLength = 20000 } : field).ToArray()
        };
        var text = "<value> \"" + new string('a', 18000);
        engine.Candidates = Enumerable.Range(1, 3).Select(number => engine.Record with
        {
            Id = Guid.NewGuid(),
            Values = new JsonObject { [engine.Text.ToString()] = text + number, [engine.Integer.ToString()] = number }
        }).ToArray();
        var body = await host.Client.GetStringAsync(host.Path + "/odata/Records?$orderby=f_" + engine.Integer.ToString("N"));
        Assert.Contains("<value>", body);
        using var document = JsonDocument.Parse(body);
        var rows = document.RootElement.GetProperty("value");
        Assert.Equal(3, rows.GetArrayLength());
        for (var i = 0; i < rows.GetArrayLength(); i++)
            Assert.Equal(text + (i + 1), rows[i].GetProperty("f_" + engine.Text.ToString("N")).GetString());
        Assert.False(document.RootElement.TryGetProperty("@odata.nextLink", out _));
    }

    [Fact]
    public async Task Odata_response_write_observes_request_deadline_after_headers()
    {
        using var responseBody = new HeldStream(read: false);
        var headersAtAbort = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        await using var host = await Host.Create(configure: o => o.RequestTimeout = TimeSpan.FromMilliseconds(200),
            requestSetup: context =>
            {
                if (!context.Request.Headers.ContainsKey("X-Slow-Response")) return;
                responseBody.BeforeHold = context.Features.Get<IHttpResponseBodyFeature>()!.StartAsync;
                context.Response.Body = responseBody;
                context.RequestAborted.Register(() => headersAtAbort.TrySetResult(context.Response.HasStarted));
            });
        using var request = new HttpRequestMessage(HttpMethod.Get, host.Path + "/odata/Records");
        request.Headers.Add("X-Slow-Response", "true");
        var response = host.Client.SendAsync(request);
        await responseBody.Entered.Task.WaitAsync(TimeSpan.FromSeconds(5));
        await AssertAborted(response);
        await responseBody.Cancelled.Task.WaitAsync(TimeSpan.FromSeconds(5));
        Assert.True(await headersAtAbort.Task.WaitAsync(TimeSpan.FromSeconds(5)));
        using var retry = await host.Client.GetAsync(host.Path + "/odata/Records");
        Assert.Equal(HttpStatusCode.OK, retry.StatusCode);
    }
}
