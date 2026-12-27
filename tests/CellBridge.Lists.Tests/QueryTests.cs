using CellBridge.Lists;
using System.Text.Json.Nodes;
using static CellBridge.Lists.Tests.ValidationTests;

namespace CellBridge.Lists.Tests;

public class QueryTests
{
    private static ListRecord Record(int number, JsonObject values) => new(
        Guid.Parse($"{number:x8}-0000-0000-0000-000000000000"), Workspace, List, 1, 1, number, values,
        DateTimeOffset.UnixEpoch, DateTimeOffset.UnixEpoch, "issuer:editor", "issuer:editor");

    [Fact]
    public void Repeated_predicates_and_sort_normalize_parsed_and_clr_integer_values_equally()
    {
        var records = new[]
        {
            Record(1, new() { [Field.ToString("D")] = JsonValue.Create(9) }),
            Record(2, new() { [Field.ToString("D")] = JsonValue.Create(10L) }),
            Record(3, Values("10")),
            Record(4, new() { [Field.ToString("D")] = JsonValue.Create((short)11) }),
            Record(5, Values("null")), Record(6, new())
        };
        var query = new ListQuery(Filters:
            [new(Field, FilterOperator.GreaterOrEqual, JsonValue.Create(10)),
             new(Field, FilterOperator.LessThan, JsonNode.Parse("12"))], SortFieldId: Field, Descending: true, Limit: 2);
        var first = ListQueryEvaluator.Query(Definition(ListFieldType.Integer), records, query, new ListLimits());
        Assert.Equal(new long[] { 4, 3 }, first.Records.Select(record => record.Number));
        var second = ListQueryEvaluator.Query(Definition(ListFieldType.Integer), records,
            query with { AfterRecordId = first.NextRecordId }, new ListLimits());
        Assert.Equal(2, Assert.Single(second.Records).Number);
        Assert.Null(second.NextRecordId);
        Assert.Equal((short)11, records[3].Values[Field.ToString("D")]!.GetValue<short>());
    }

    [Fact]
    public void Decimal_sort_uses_numeric_comparison_across_integer_decimal_and_json_values()
    {
        var records = new[]
        {
            Record(1, new() { [Field.ToString("D")] = JsonValue.Create(2) }),
            Record(2, new() { [Field.ToString("D")] = JsonValue.Create(10L) }),
            Record(3, new() { [Field.ToString("D")] = JsonValue.Create(2.50m) }),
            Record(4, Values("2.5")), Record(5, Values("null"))
        };
        var query = new ListQuery(Filters: [new(Field, FilterOperator.LessThan, JsonValue.Create(10m))], SortFieldId: Field);
        var page = ListQueryEvaluator.Query(Definition(ListFieldType.Decimal), records, query, new ListLimits());
        Assert.Equal(new long[] { 1, 3, 4 }, page.Records.Select(record => record.Number));
    }

    [Fact]
    public void Timestamp_filter_and_sort_share_chronological_fraction_semantics()
    {
        var records = new[]
        {
            Record(1, Values("\"2026-01-01T00:00:00.1Z\"")),
            Record(2, new() { [Field.ToString("D")] = "2026-01-01T00:00:00Z" }),
            Record(3, Values("\"2026-01-01T00:00:00.2Z\""))
        };
        var query = new ListQuery(Filters: [new(Field, FilterOperator.GreaterOrEqual, JsonValue.Create("2026-01-01T00:00:00.1Z"))], SortFieldId: Field);
        Assert.Equal(new long[] { 1, 3 }, ListQueryEvaluator.Query(Definition(ListFieldType.Timestamp), records, query, new ListLimits()).Records.Select(record => record.Number));
    }

    [Fact]
    public void Default_uuid_order_and_empty_results_have_no_cursor()
    {
        var records = new[] { Record(3, Values("\"C\"")), Record(1, new()), Record(2, Values("null")) };
        Assert.Equal(new long[] { 1, 2, 3 }, ListQueryEvaluator.Query(Definition(), records, new(), new ListLimits()).Records.Select(record => record.Number));
        var page = ListQueryEvaluator.Query(Definition(), records,
            new(Filters: [new(Field, FilterOperator.Equal, JsonValue.Create("absent"))]), new ListLimits());
        Assert.Empty(page.Records);
        Assert.Null(page.NextRecordId);
    }

    [Fact]
    public void Text_search_or_and_mixed_sort_page_through_nulls_and_ties()
    {
        var rank = Guid.NewGuid();
        var definition = Definition() with { Fields = [new(Field, "Text", ListFieldType.Text), new(rank, "Rank", ListFieldType.Integer)] };
        var records = new[]
        {
            Candidate(1, "%_a ", 2), Candidate(2, "%_a ", 2), Candidate(3, "%_a ", null),
            Candidate(4, "x%_a ", 1), Candidate(5, "%_A ", null), Candidate(6, null, 2),
            Candidate(7, "xyya ", 2), Candidate(8, "pre😀", 1), Candidate(9, "Pre😀", 1)
        };
        var query = new ListQuery(
            [new(Field, FilterOperator.Contains, JsonValue.Create("%_a ")),
             new(Field, FilterOperator.StartsWith, JsonValue.Create("pre😀")),
             new(Field, FilterOperator.Equal, null)], Limit: 1, FilterMode: ListFilterMode.Any,
            SortFields: [new(rank, Descending: true), new(Field)]);
        Guid? cursor = null;
        foreach (var number in new[] { 6, 1, 2, 8, 4, 3 })
        {
            var page = ListQueryEvaluator.Query(definition, records, query with { AfterRecordId = cursor }, new());
            Assert.Equal(number, Assert.Single(page.Records).Number);
            cursor = page.NextRecordId;
        }
        Assert.Null(cursor);
        Assert.Empty(ListQueryEvaluator.Query(definition, records, query with { AfterRecordId = records[2].Id }, new()).Records);
        Reject(() => ListQueryEvaluator.Query(definition, records, query with { AfterRecordId = records[6].Id }, new()));

        ListRecord Candidate(int number, string? text, long? score) => Record(number,
            new JsonObject { [Field.ToString("D")] = text, [rank.ToString("D")] = score });
    }

    [Fact]
    public void Text_search_and_sort_specs_validate_field_types_ids_and_limits()
    {
        var definition = Definition();
        var limits = new ListLimits();
        Reject(() => ListValidation.ValidateQuery(definition,
            new([new(Field, FilterOperator.Contains)]), limits));
        Reject(() => ListValidation.ValidateQuery(Definition(ListFieldType.Date),
            new([new(Field, FilterOperator.StartsWith, JsonValue.Create("2026-01-01"))]), limits));
        Reject(() => ListValidation.ValidateQuery(definition, new(SortFieldId: Field, SortFields: [new(Field)]), limits));
        Reject(() => ListValidation.ValidateQuery(definition, new(SortFields: [new(Field), new(Field)]), limits));
        Reject(() => ListValidation.ValidateQuery(definition, new(FilterMode: (ListFilterMode)50), limits));
        Reject(() => ListValidation.ValidateQuery(definition, new(SortFields: [new(Field), new(Guid.NewGuid())]),
            new() { MaxSortFields = 1 }), ListFailure.Limit);
    }
}
