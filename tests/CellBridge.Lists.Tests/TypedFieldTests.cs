using System.Text.Json;
using System.Text.Json.Nodes;
using CellBridge.Lists;

namespace CellBridge.Lists.Tests;

public sealed class TypedFieldTests
{
    [Theory]
    [InlineData(ListFieldType.MultipleChoice, """["b","a"]""", """[]""")]
    [InlineData(ListFieldType.Url, """ "HTTPS://example.test/a%20b#c" """, """ "http://localhost:8080/" """)]
    [InlineData(ListFieldType.Money, "-9999999999999999999999999999", "1e-12")]
    [InlineData(ListFieldType.Percentage, "0", "100.000000000000")]
    [InlineData(ListFieldType.Duration, "0", "922337203685")]
    [InlineData(ListFieldType.Location, """{"latitude":90,"longitude":-180}""", """{"longitude":179.99,"latitude":-89.99}""")]
    [InlineData(ListFieldType.Person, """ "account:😀" """, """ "account:002" """)]
    [InlineData(ListFieldType.Group, """ "tenant group:alpha" """, """ "group:a" """)]
    public void Typed_values_accept_their_wire_domains(ListFieldType type, string first, string second)
    {
        var field = Field(type);
        ListValidation.ValidateValue(field, JsonNode.Parse(first));
        ListValidation.ValidateValue(field, JsonNode.Parse(second));
        ListValidation.ValidateValue(field, null);
        Reject(() => ListValidation.ValidateValue(field with { Required = true }, null));
    }

    [Theory]
    [InlineData(ListFieldType.MultipleChoice, """ "a" """)]
    [InlineData(ListFieldType.MultipleChoice, """["a","a"]""")]
    [InlineData(ListFieldType.MultipleChoice, """["Label A"]""")]
    [InlineData(ListFieldType.MultipleChoice, """["A"]""")]
    [InlineData(ListFieldType.MultipleChoice, """[null]""")]
    [InlineData(ListFieldType.MultipleChoice, """["\uD800"]""")]
    [InlineData(ListFieldType.Url, """ "javascript:alert(1)" """)]
    [InlineData(ListFieldType.Url, """ "//example.test/path" """)]
    [InlineData(ListFieldType.Url, """ "https://user:password@example.test/" """)]
    [InlineData(ListFieldType.Url, """ "https://example.test/a b" """)]
    [InlineData(ListFieldType.Url, """ "https://example.test/%00\n" """)]
    [InlineData(ListFieldType.Money, """ "12.34" """)]
    [InlineData(ListFieldType.Money, "0.0000000000001")]
    [InlineData(ListFieldType.Money, "10000000000000000000000000000")]
    [InlineData(ListFieldType.Percentage, "100.000000000001")]
    [InlineData(ListFieldType.Percentage, "-0.000000000001")]
    [InlineData(ListFieldType.Percentage, """ "15%" """)]
    [InlineData(ListFieldType.Duration, "-1")]
    [InlineData(ListFieldType.Duration, "922337203686")]
    [InlineData(ListFieldType.Duration, "1.5")]
    [InlineData(ListFieldType.Duration, "1e1")]
    [InlineData(ListFieldType.Location, """{"latitude":90.000000000001,"longitude":-180}""")]
    [InlineData(ListFieldType.Location, """{"latitude":10,"longitude":-180.000000000001}""")]
    [InlineData(ListFieldType.Location, """{"latitude":1,"latitude":2,"longitude":3}""")]
    [InlineData(ListFieldType.Location, """{"latitude":1,"lat":2}""")]
    [InlineData(ListFieldType.Location, """{"latitude":"1","longitude":2}""")]
    [InlineData(ListFieldType.Location, """{"latitude":1,"longitude":2,"label":"Office"}""")]
    [InlineData(ListFieldType.Location, """[1,2]""")]
    [InlineData(ListFieldType.Person, "1234")]
    [InlineData(ListFieldType.Person, """ " user:123" """)]
    [InlineData(ListFieldType.Group, """ "group:123 " """)]
    [InlineData(ListFieldType.Group, """ "group\u0000" """)]
    public void Typed_values_reject_wrong_shapes_and_out_of_range_values(ListFieldType type, string value) =>
        Reject(() => ListValidation.ValidateValue(Field(type), JsonNode.Parse(value)));

    [Theory]
    [InlineData(ListFieldType.Document, 16)]
    [InlineData(ListFieldType.Note, 17)]
    public void Resource_links_require_optional_fields_and_canonical_nonempty_guids(ListFieldType type, int ordinal)
    {
        Assert.Equal(ordinal, (int)type);
        const string canonical = "abcdef01-2345-6789-abcd-ef0123456789";
        var field = Field(type);
        var definition = Definition(field);
        ListValidation.ValidateDefinition(definition, new());
        ListValidation.ValidateValue(field, JsonValue.Create(canonical));
        ListValidation.ValidateValue(field, null);
        Reject(() => ListValidation.ValidateDefinition(Definition(field with { Required = true }), new()));
        Reject(() => ListValidation.ValidateDefinition(Definition(field with { ReferenceListId = Guid.NewGuid() }), new()));
        foreach (var value in new[] { canonical.ToUpperInvariant(), canonical.Replace("-", ""), "{" + canonical + "}",
            canonical + " ", Guid.Empty.ToString(), "https://example.test/" + canonical })
            Reject(() => ListValidation.ValidateValue(field, JsonValue.Create(value)));
        Reject(() => ListValidation.ValidateValue(field, new JsonObject { ["id"] = canonical, ["title"] = "Example" }));
        Reject(() => ListValidation.ValidateQuery(definition,
            new([new(field.Id, FilterOperator.GreaterThan, JsonValue.Create(canonical))]), new()));
    }

    [Fact]
    public void Published_currency_and_selection_constraints_are_immutable()
    {
        var money = Field(ListFieldType.Money);
        var choice = Field(ListFieldType.MultipleChoice) with { MaxSelections = 2 };
        var definition = Definition(money, choice);
        var renamed = choice with { Choices = [new("b", "B renamed"), new("a", "A")] };
        var next = definition with { SchemaVersion = 2, Fields = [money, renamed, Field(ListFieldType.Location)] };
        ListValidation.ValidateEvolution(definition, next, new());
        Reject(() => ListValidation.ValidateEvolution(definition, next with { Fields = [money with { CurrencyCode = "GBP" }, renamed] }, new()));
        Reject(() => ListValidation.ValidateEvolution(definition, next with { Fields = [money, renamed with { MaxSelections = 1 }] }, new()));
        Reject(() => ListValidation.ValidateEvolution(definition, next with { Fields = [money, renamed with { Choices = [new("a", "A"), new("c", "C")] }] }, new()));
        var wire = JsonSerializer.Serialize(definition);
        Assert.Equal(wire, JsonSerializer.Serialize(JsonSerializer.Deserialize<ListDefinition>(wire)));
        Assert.Equal(7, (int)ListFieldType.Reference);
    }

    [Fact]
    public void Typed_constraints_have_type_specific_bounds()
    {
        var money = Field(ListFieldType.Money);
        foreach (var code in new[] { null, "usd", "US", "U$D", "USD " })
            Reject(() => ListValidation.ValidateDefinition(Definition(money with { CurrencyCode = code }), new()));
        var choices = Field(ListFieldType.MultipleChoice);
        foreach (var limit in new[] { 0, 3, 65 })
            Reject(() => ListValidation.ValidateDefinition(Definition(choices with { MaxSelections = limit }), new()));
        Reject(() => ListValidation.ValidateDefinition(Definition(choices with { Choices = null }), new()));
        Reject(() => ListValidation.ValidateDefinition(Definition(money with { MaxSelections = 1 }), new()));
        Reject(() => ListValidation.ValidateDefinition(Definition(Field(ListFieldType.Url) with { CurrencyCode = "USD" }), new()));
        Reject(() => ListValidation.ValidateValue(choices with { MaxSelections = 1 }, JsonNode.Parse("""["a","b"]""")));
        Reject(() => ListValidation.ValidateValue(Field(ListFieldType.Url) with { MaxLength = 10 }, JsonValue.Create("https://example.test/")));
        Reject(() => ListValidation.ValidateValue(Field(ListFieldType.Person), JsonValue.Create(new string('u', 257))));

        var ids = Enumerable.Range(0, 65).Select(index => new FieldChoice("id" + index, "Label")).ToArray();
        choices = choices with { Choices = ids };
        ListValidation.ValidateDefinition(Definition(choices), new());
        ListValidation.ValidateValue(choices, JsonSerializer.SerializeToNode(ids.Take(64).Select(choice => choice.Id)));
        Reject(() => ListValidation.ValidateValue(choices, JsonSerializer.SerializeToNode(ids.Select(choice => choice.Id))));
    }

    [Fact]
    public void Receipt_and_merge_compare_structured_values_canonically()
    {
        var choice = Field(ListFieldType.MultipleChoice);
        var location = Field(ListFieldType.Location);
        var definition = Definition(choice, location);
        var original = Values("""["b","a"]""", """{"longitude":-0e-20000,"latitude":1.00}""");
        var current = Values("""["a","b"]""", """{"latitude":1e0,"longitude":0}""");
        var request = new CreateRecordRequest(Guid.NewGuid(), 1, original);
        Assert.Equal(ListValidation.CreateDigest(request), ListValidation.CreateDigest(request with { Values = current }));
        Assert.NotEqual(ListValidation.CreateDigest(request),
            ListValidation.CreateDigest(request with { Values = Values("[]", """{"latitude":1,"longitude":0}""") }));
        var record = new ListRecord(request.Id, definition.WorkspaceId, definition.Id, 1, 2, 1, current, default, default, "a", "a");
        var change = new FieldChange(choice.Id, JsonNode.Parse("""["b"]"""));
        var preview = ListMerge.Preview(definition, record, new(1, original, [change]), new());
        Assert.Equal(choice.Id, Assert.Single(preview.Fields).FieldId);
        Assert.False(preview.Fields[0].Conflict);
        Assert.Single(preview.SuggestedChanges);

        JsonObject Values(string selected, string coordinate) =>
            new() { [choice.Id.ToString()] = JsonNode.Parse(selected), [location.Id.ToString()] = JsonNode.Parse(coordinate) };
    }

    [Theory]
    [InlineData(ListFieldType.MultipleChoice, "[]")]
    [InlineData(ListFieldType.Location, """{"latitude":0,"longitude":0}""")]
    public void Structured_queries_distinguish_present_values_from_null_or_missing(ListFieldType type, string json)
    {
        var field = Field(type);
        var definition = Definition(field);
        ListRecord Record(JsonObject values) => new(Guid.NewGuid(), definition.WorkspaceId, definition.Id, 1, 1, 1, values, default, default, "a", "a");
        var records = new[] { Record(new()), Record(new() { [field.Id.ToString()] = null }), Record(new() { [field.Id.ToString()] = JsonNode.Parse(json) }) };
        var matches = ListQueryEvaluator.Query(definition, records, new([new(field.Id, FilterOperator.NotEqual)]), new());
        Assert.Equal(records[2].Id, Assert.Single(matches.Records).Id);
        Reject(() => ListValidation.ValidateQuery(definition, new([new(field.Id, FilterOperator.Equal, JsonNode.Parse(json))]), new()));
        Reject(() => ListValidation.ValidateQuery(definition, new(SortFieldId: field.Id), new()));
        Reject(() => ListValidation.ValidateQuery(definition, new(SortFields: [new(field.Id)]), new()));
    }

    private static ListField Field(ListFieldType type) => new(Guid.NewGuid(), type.ToString(), type,
        Choices: type == ListFieldType.MultipleChoice ? [new("a", "Label A"), new("b", "B")] : null,
        CurrencyCode: type == ListFieldType.Money ? "USD" : null);

    private static ListDefinition Definition(params ListField[] fields) => new(Guid.NewGuid(), Guid.NewGuid(), "Types", 1, fields);

    private static void Reject(Action action) => Assert.Equal(ListFailure.Validation, Assert.Throws<ListException>(action).Failure);

}
