using System.Globalization;
using System.Text.Json.Nodes;

namespace CellBridge.Lists;

/// <summary>Bounded filtering, ordinal text comparisons, and a stable UUID tie breaker.</summary>
public static class ListQueryEvaluator
{
    public static RecordPage Query(ListDefinition definition, IReadOnlyList<ListRecord> records, ListQuery query, ListLimits limits)
    {
        ListValidation.ValidateQuery(definition, query, limits);
        ListValidation.Budget(limits.MaxRecordsPerList is null || records.Count <= limits.MaxRecordsPerList, "Query candidate count exceeds the configured limit.");
        var fields = definition.Fields.ToDictionary(f => f.Id);
        foreach (var record in records)
            ListValidation.Require(record.WorkspaceId == definition.WorkspaceId && record.ListId == definition.Id, "Query candidates must belong to the list.");

        var columns = new List<QueryColumn>();
        var columnIndices = new Dictionary<Guid, int>();
        int Column(Guid id)
        {
            if (columnIndices.TryGetValue(id, out var index)) return index;
            index = columns.Count;
            columns.Add(new QueryColumn(fields[id], id.ToString("D")));
            columnIndices.Add(id, index);
            return index;
        }
        var filters = (query.Filters ?? []).Select(filter => new QueryFilter(Column(filter.FieldId),
            filter.Operator, Normalize(fields[filter.FieldId], filter.Value))).ToArray();
        var sorts = ListValidation.QuerySorts(query);
        var sortColumns = sorts.Select(sort => Column(sort.FieldId)).ToArray();
        var matchAll = query.FilterMode == ListFilterMode.All;
        // Reuse these slots between records. A repeated predicate or the sort field
        // reads the same normalized scalar without another JSON conversion.
        var normalized = new object?[columns.Count];
        var loaded = new bool[columns.Count];
        var candidates = new List<QueryCandidate>(records.Count);
        foreach (var record in records)
        {
            Array.Clear(loaded);
            var matches = matchAll || filters.Length == 0;
            foreach (var filter in filters)
            {
                if (Matches(ReadColumn(record, filter.Column), filter.Value, filter.Operator) != matchAll)
                {
                    matches = !matchAll;
                    break;
                }
            }
            if (!matches) continue;
            var firstSortValue = sortColumns.Length == 0 ? null : ReadColumn(record, sortColumns[0]);
            object?[]? additionalSortValues = null;
            if (sortColumns.Length > 1)
            {
                additionalSortValues = new object?[sortColumns.Length - 1];
                for (var index = 1; index < sortColumns.Length; index++)
                    additionalSortValues[index - 1] = ReadColumn(record, sortColumns[index]);
            }
            candidates.Add(new QueryCandidate(record, firstSortValue, additionalSortValues));
        }
        candidates.Sort((left, right) =>
        {
            if (sorts.Count > 0)
            {
                var comparison = Compare(left.FirstSortValue, right.FirstSortValue);
                if (comparison != 0) return sorts[0].Descending ? -comparison : comparison;
                for (var index = 1; index < sorts.Count; index++)
                {
                    comparison = Compare(left.AdditionalSortValues![index - 1], right.AdditionalSortValues![index - 1]);
                    if (comparison != 0) return sorts[index].Descending ? -comparison : comparison;
                }
            }
            return query.Descending ? right.Record.Id.CompareTo(left.Record.Id) : left.Record.Id.CompareTo(right.Record.Id);
        });
        var offset = 0;
        if (query.AfterRecordId is { } after)
        {
            var index = candidates.FindIndex(candidate => candidate.Record.Id == after);
            ListValidation.Require(index >= 0, "Page cursor is no longer present in this filtered list.");
            offset = index + 1;
        }
        var count = Math.Min(query.Limit, candidates.Count - offset);
        var page = new ListRecord[count];
        for (var index = 0; index < count; index++) page[index] = candidates[offset + index].Record;
        var hasMore = candidates.Count - offset > count;
        return new RecordPage(page, hasMore ? page[^1].Id : null, definition.SchemaVersion);

        object? ReadColumn(ListRecord record, int index)
        {
            if (!loaded[index])
            {
                var column = columns[index];
                normalized[index] = Normalize(column.Field, record.Values[column.Key]);
                loaded[index] = true;
            }
            return normalized[index];
        }
    }

    internal static bool Matches(ListField field, JsonNode? value, RecordFilter filter) =>
        Matches(Normalize(field, value), Normalize(field, filter.Value), filter.Operator);

    private static bool Matches(object? left, object? right, FilterOperator op)
    {
        // Missing and explicit null both compare as null in queries, unlike merge snapshots.
        if (op is not FilterOperator.Equal and not FilterOperator.NotEqual && (left is null || right is null)) return false;
        if (op == FilterOperator.Contains) return ((string)left!).Contains((string)right!, StringComparison.Ordinal);
        if (op == FilterOperator.StartsWith) return ((string)left!).StartsWith((string)right!, StringComparison.Ordinal);
        var comparison = Compare(left, right);
        return op switch
        {
            FilterOperator.Equal => comparison == 0,
            FilterOperator.NotEqual => comparison != 0,
            FilterOperator.GreaterThan => comparison > 0,
            FilterOperator.GreaterOrEqual => comparison >= 0,
            FilterOperator.LessThan => comparison < 0,
            FilterOperator.LessOrEqual => comparison <= 0,
            _ => false
        };
    }

    private static object? Normalize(ListField field, JsonNode? node)
    {
        // Structured fields only support null comparisons.
        if (ListValidation.IsStructured(field.Type)) return node is null ? null : true;
        var scalar = ListValidation.Scalar(field, node);
        return field.Type == ListFieldType.Timestamp && scalar is string timestamp
            ? DateTimeOffset.Parse(timestamp, CultureInfo.InvariantCulture) : scalar;
    }

    private static int Compare(object? left, object? right)
    {
        if (left is null) return right is null ? 0 : -1;
        if (right is null) return 1;
        if (left is string text) return StringComparer.Ordinal.Compare(text, (string)right);
        return ((IComparable)left).CompareTo(right);
    }

    private readonly record struct QueryColumn(ListField Field, string Key);
    private readonly record struct QueryFilter(int Column, FilterOperator Operator, object? Value);
    private readonly record struct QueryCandidate(ListRecord Record, object? FirstSortValue, object?[]? AdditionalSortValues);
}
