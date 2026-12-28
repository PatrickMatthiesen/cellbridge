using System.Net;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using CellBridge.Lists;
using Microsoft.AspNetCore.Http;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
    [Theory]
    [InlineData("csv")]
    [InlineData("xlsx")]
    public async Task Full_export_and_import_preserve_new_types_and_reject_a_currency_mismatch(string format)
    {
        await using var host = await Host.Create();
        var fields = AddTypedFields(host.Engine);
        var values = TypedFieldValues(fields);
        host.Engine.Candidates = [host.Engine.Record with { Values = values }];
        var ids = fields.Select(field => field.Id).ToArray();

        using var export = await host.Post("/export/full." + format, ExportBody(ids, new ListQuery()));
        Assert.Equal(HttpStatusCode.OK, export.StatusCode);
        var data = format == "xlsx" ? Convert.ToBase64String(await export.Content.ReadAsByteArrayAsync())
            : await export.Content.ReadAsStringAsync();
        var import = ImportBody(format, data, ids, firstColumn: 3);
        var rows = await ReadRows(await host.Post("/import/apply", import));
        Assert.Equal(["created"], Statuses(rows));
        var imported = Assert.Single(host.Engine.Created.Values).Values;
        Assert.True(JsonNode.DeepEquals(JsonNode.Parse(values.ToJsonString()), imported), imported.ToJsonString());

        // Simulate importing into a list that defines the amount column in EUR.
        host.Engine.Definition = host.Engine.Definition with
        {
            Fields = host.Engine.Definition.Fields.Select(field => field.Type == ListFieldType.Money
                ? field with { CurrencyCode = "EUR" } : field).ToArray()
        };
        var invalid = await ReadRows(await host.Post("/import/preview", import));
        Assert.Equal(["invalid"], Statuses(invalid));
        var error = Assert.Single(invalid[0]!["errors"]!.AsArray());
        Assert.Equal("invalidValue", error!["code"]!.GetValue<string>());
        Assert.Equal(fields.Single(field => field.Type == ListFieldType.Money).Id, error["fieldId"]!.GetValue<Guid>());
    }

    [Fact]
    public async Task Spreadsheet_import_reports_unsupported_spellings_and_duplicate_coordinates()
    {
        await using var host = await Host.Create();
        var fields = AddTypedFields(host.Engine);
        const string data = """
            Choices,URL,Money,Percentage,Duration,Location,Person,Group,Document,Note
            Label,ftp://example.test,10.25,0.12,PT1H,"{""latitude"":1,""latitude"":2,""longitude"":3}",123,group:1,https://example.test/test.docx,ABCDEF01-2345-6789-ABCD-EF0123456789
            """;
        var rows = await ReadRows(await host.Post("/import/preview", ImportBody("csv", data, fields.Select(field => field.Id).ToArray())));
        Assert.Equal(["invalid"], Statuses(rows));
        Assert.Equal(Enumerable.Range(1, fields.Length), rows[0]!["errors"]!.AsArray().Select(error => error!["column"]!.GetValue<int>()));
        Assert.Empty(host.Engine.Created);
    }

    [Fact]
    public async Task Native_http_accepts_structured_values_and_rejects_duplicate_nested_keys()
    {
        await using var host = await Host.Create();
        var fields = AddTypedFields(host.Engine);
        var values = TypedFieldValues(fields);
        using var create = await host.Post("/records", JsonSerializer.Serialize(new CreateRecordRequest(Guid.NewGuid(), 1, values), JsonSerializerOptions.Web));
        Assert.Equal(HttpStatusCode.Created, create.StatusCode);
        var location = fields.Single(field => field.Type == ListFieldType.Location).Id;
        var malformed = $$"""
            {"id":"{{Guid.NewGuid()}}","schemaVersion":1,"values":{
                "{{location}}":{"latitude":1,"latitude":2,"longitude":3}
            }
            }
            """;
        using var rejected = await host.Post("/records", malformed);
        Assert.Equal(HttpStatusCode.BadRequest, rejected.StatusCode);
        Assert.Single(host.Engine.Created);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Odata_types_match_metadata_and_unsupported_queries_fail_before_execution(bool ieee754)
    {
        await using var host = await Host.Create();
        var fields = AddTypedFields(host.Engine);
        foreach (var (key, value) in TypedFieldValues(fields)) host.Engine.Record.Values[key] = value?.DeepClone();
        host.Client.DefaultRequestHeaders.Accept.ParseAdd($"application/json;IEEE754Compatible={ieee754.ToString().ToLowerInvariant()}");
        var metadata = XDocument.Parse(await host.Client.GetStringAsync(host.Path + "/odata/$metadata"));
        XNamespace edm = "http://docs.oasis-open.org/odata/ns/edm";
        XElement Property(ListFieldType type) => metadata.Descendants(edm + "Property").Single(property => (string?)property.Attribute("Name") == Name(type));
        Assert.Equal("CellBridge.Lists.MultipleChoiceValue", (string?)Property(ListFieldType.MultipleChoice).Attribute("Type"));
        Assert.Equal("CellBridge.Lists.LocationValue", (string?)Property(ListFieldType.Location).Attribute("Type"));
        Assert.Equal("Edm.Int64", (string?)Property(ListFieldType.Duration).Attribute("Type"));
        Assert.Equal("Edm.Guid", (string?)Property(ListFieldType.Document).Attribute("Type"));
        Assert.Equal("Edm.Guid", (string?)Property(ListFieldType.Note).Attribute("Type"));
        Assert.Equal("USD", (string?)Property(ListFieldType.Money).Elements(edm + "Annotation")
            .Single(annotation => (string?)annotation.Attribute("Term") == "CellBridge.Lists.CurrencyCode").Attribute("String"));

        var endpoint = host.Path + "/odata/Records";
        using var response = await host.Client.GetAsync(endpoint + "?$top=1");
        response.EnsureSuccessStatusCode();
        using var document = JsonDocument.Parse(await response.Content.ReadAsStringAsync());
        var row = Assert.Single(document.RootElement.GetProperty("value").EnumerateArray());
        Assert.Equal("a", Assert.Single(row.GetProperty(Name(ListFieldType.MultipleChoice)).GetProperty("ids").EnumerateArray()).GetString());
        Assert.Equal(ieee754 ? "\"1.123456789012\"" : "1.123456789012",
            row.GetProperty(Name(ListFieldType.Location)).GetProperty("latitude").GetRawText());
        Assert.Equal(ieee754 ? "\"922337203685\"" : "922337203685", row.GetProperty(Name(ListFieldType.Duration)).GetRawText());
        Assert.Equal(ieee754 ? "\"12.345678901234\"" : "12.345678901234", row.GetProperty(Name(ListFieldType.Percentage)).GetRawText());
        Assert.Equal(ieee754 ? JsonValueKind.String : JsonValueKind.Number, row.GetProperty(Name(ListFieldType.Money)).ValueKind);
        Assert.Equal("=principal:42", row.GetProperty(Name(ListFieldType.Person)).GetString());
        Assert.Equal("abcdef01-2345-6789-abcd-ef0123456789", row.GetProperty(Name(ListFieldType.Document)).GetString());
        Assert.Equal("abcdef02-2345-6789-abcd-ef0123456789", row.GetProperty(Name(ListFieldType.Note)).GetString());

        foreach (var (parameter, expression) in new[]
        {
            ("$orderby", Name(ListFieldType.Location)),
            ("$filter", Name(ListFieldType.MultipleChoice) + " eq 'a'"),
            ("$filter", Name(ListFieldType.Person) + " gt 'a'")
        })
        {
            using var invalid = await host.Client.GetAsync(endpoint + QueryString.Create(parameter, expression) + "&$top=0");
            Assert.Equal(HttpStatusCode.BadRequest, invalid.StatusCode);
        }
        Assert.Equal(1, host.Engine.Queries);
        string Name(ListFieldType type) => "f_" + fields.Single(field => field.Type == type).Id.ToString("N");
    }

    private static ListField[] AddTypedFields(FakeEngine engine)
    {
        var fields = new[]
        {
            ListFieldType.MultipleChoice, ListFieldType.Url, ListFieldType.Money, ListFieldType.Percentage,
            ListFieldType.Duration, ListFieldType.Location, ListFieldType.Person, ListFieldType.Group,
            ListFieldType.Document, ListFieldType.Note
        }.Select(type => new ListField(Guid.NewGuid(), type.ToString(), type,
            Choices: type == ListFieldType.MultipleChoice ? [new("a", "Label")] : null,
            CurrencyCode: type == ListFieldType.Money ? "USD" : null)).ToArray();
        engine.Definition = engine.Definition with { Fields = [..engine.Definition.Fields, ..fields] };
        return fields;
    }

    private static JsonObject TypedFieldValues(IReadOnlyList<ListField> fields)
    {
        var values = new JsonObject();
        foreach (var field in fields)
            values[field.Id.ToString()] = field.Type switch
            {
                ListFieldType.MultipleChoice => JsonNode.Parse("""["a"]"""),
                ListFieldType.Url => JsonValue.Create("https://example.test/path"),
                ListFieldType.Money => JsonValue.Create(-1234567890123456.123456789012m),
                ListFieldType.Percentage => JsonValue.Create(12.345678901234m),
                ListFieldType.Duration => JsonValue.Create(922337203685L),
                ListFieldType.Location => JsonNode.Parse("""{"latitude":1.123456789012,"longitude":-180}"""),
                ListFieldType.Person => JsonValue.Create("=principal:42"),
                ListFieldType.Group => JsonValue.Create("@group:😀"),
                ListFieldType.Document => JsonValue.Create("abcdef01-2345-6789-abcd-ef0123456789"),
                ListFieldType.Note => JsonValue.Create("abcdef02-2345-6789-abcd-ef0123456789"),
                _ => throw new InvalidOperationException()
            };
        return values;
    }
}
