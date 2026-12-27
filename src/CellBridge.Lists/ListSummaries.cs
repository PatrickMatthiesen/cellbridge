using System.Globalization;
using System.Numerics;
using System.Text;
using System.Text.Json.Nodes;

namespace CellBridge.Lists;

public static class ListSummaries
{
    public const int MaxRecords = CompleteListRead.MaxRows;
    public const int MaxGroups = 256;
    public const int MaxMeasures = 16;
    internal const string RowLimit = "The summary exceeds the 10,000 record limit.";
    internal const string GroupLimit = "The summary exceeds the 256 group limit.";
    internal const string MeasureLimit = "The summary exceeds the 16 measure limit.";
    internal const string Changed = "The list changed while the summary was being generated.";

    private static readonly BigInteger ScaleFactor = BigInteger.Pow(10, ListValidation.DecimalScale);

    /// <summary>
    /// Reads a complete authorized ListQuery using the engine's full-view export version.
    /// Pass the limits configured for the engine when they differ from the defaults.
    /// </summary>
    public static async Task<ListSummaryResult> SummarizeAsync(this IListEngine engine, ListActor actor,
        Guid workspaceId, Guid listId, ListSummaryRequest request, ListLimits? limits = null, CancellationToken ct = default)
    {
        ArgumentNullException.ThrowIfNull(request);
        limits ??= new ListLimits();
        if (request.SchemaVersion <= 0 || request.Query is null || request.Measures is null)
            throw Validation("A query, measures, and a positive schema version are required.");
        if (request.Query.AfterRecordId is not null)
            throw Validation("A complete summary cannot start from a record cursor.");
        if (request.Measures.Count > MaxMeasures) throw new ListException(ListFailure.Limit, MeasureLimit);

        var read = await CompleteListRead.BeginAsync(engine, actor, workspaceId, listId, Changed,
            "The engine does not track full-view summary consistency.", ct);
        var definition = await engine.GetListAsync(actor, workspaceId, listId, ct);
        if (definition.SchemaVersion != request.SchemaVersion)
            throw new ListException(ListFailure.Conflict, "The list schema changed.");

        ValidateCompleteQuery(definition, request.Query, limits);

        var fields = definition.Fields.ToDictionary(field => field.Id);
        var groupField = request.GroupByFieldId is { } id ? FindField(id) : null;
        if (groupField is not null && groupField.Type is not
            (ListFieldType.Choice or ListFieldType.Boolean or ListFieldType.Date or ListFieldType.Timestamp))
            throw Validation("Grouping requires a choice, boolean, date, or timestamp field.");
        var groupFieldKey = groupField?.Id.ToString("D");
        var measures = PrepareMeasures(request.Measures, fields);

        var global = new Bucket(measures.Length);
        var groups = new SortedDictionary<string, Bucket>(StringComparer.Ordinal);
        Bucket? nullGroup = null;
        await foreach (var row in read.ReadRecords(definition, request.Query, limits.MaxPageSize, RowLimit, ct))
        {
            if (row.WorkspaceId != workspaceId || row.ListId != listId)
                throw new ListException(ListFailure.Unavailable, "A query record is outside the summary scope.");
            var group = groupField is null ? null : GetGroup(GroupKey(groupField, row.Values[groupFieldKey!]));
            global.Add(row, measures, group);
        }

        var summaries = new List<ListSummaryGroup>();
        if (nullGroup is not null) summaries.Add(new ListSummaryGroup(null, nullGroup.Result(measures)));
        foreach (var group in groups) summaries.Add(new ListSummaryGroup(group.Key, group.Value.Result(measures)));
        var result = new ListSummaryResult(definition.SchemaVersion, request.GroupByFieldId, Columns(measures),
            global.Result(measures), summaries);
        await read.CheckVersionAsync(ct);
        ct.ThrowIfCancellationRequested();
        return result;

        ListField FindField(Guid id) => fields.TryGetValue(id, out var field)
            ? field : throw Validation("A summary field ID is unknown.");

        Bucket GetGroup(string? key)
        {
            if (key is null && nullGroup is not null) return nullGroup;
            if (key is not null && groups.TryGetValue(key, out var existing)) return existing;
            if (groups.Count + (nullGroup is null ? 0 : 1) == MaxGroups)
                throw new ListException(ListFailure.Limit, GroupLimit);
            var bucket = new Bucket(measures.Length);
            if (key is null) nullGroup = bucket;
            else groups.Add(key, bucket);
            return bucket;
        }
    }

    internal static void ValidateCompleteQuery(ListDefinition definition, ListQuery query, ListLimits limits)
    {
        ListValidation.ValidateQuery(definition, query, limits);
        foreach (var filter in query.Filters ?? [])
            if (filter.Value is { } value && Encoding.UTF8.GetByteCount(value.ToJsonString()) > limits.MaxRecordBytes)
                throw new ListException(ListFailure.Limit, "Record body limit exceeded.");
    }

    internal static Measure[] PrepareMeasures(IReadOnlyList<ListSummaryMeasure> specifications,
        IReadOnlyDictionary<Guid, ListField> fields)
    {
        var seen = new HashSet<ListSummaryMeasure>();
        return specifications.Select(specification =>
        {
            if (specification is null || !Enum.IsDefined(specification.Operator) || !seen.Add(specification))
                throw Validation("Measures must use known operators and unique field and operator pairs.");
            if (!fields.TryGetValue(specification.FieldId, out var field))
                throw Validation("A summary field ID is unknown.");
            if (specification.Operator != ListSummaryOperator.CountNonEmpty &&
                !ListValidation.IsInteger(field.Type) && !ListValidation.IsDecimal(field.Type))
                throw Validation("Sum, average, min, and max require a numeric field.");
            return new Measure(field, specification.Operator);
        }).ToArray();
    }

    internal static ListSummaryColumn[] Columns(Measure[] measures) =>
        measures.Select(measure => new ListSummaryColumn(measure.Field.Id, measure.Operator,
            measure.Operator == ListSummaryOperator.CountNonEmpty ? null : measure.Field.CurrencyCode)).ToArray();

    private static bool NonEmpty(JsonNode value) =>
        value is not JsonArray { Count: 0 } &&
        !(value is JsonValue scalar && scalar.TryGetValue<string>(out var text) && text.Length == 0);

    private static string? GroupKey(ListField field, JsonNode? value) => ListValidation.Scalar(field, value) switch
    {
        null => null,
        bool flag => flag ? "true" : "false",
        // List timestamps are stored in UTC and start with their ISO date.
        string text when field.Type == ListFieldType.Timestamp => text[..10],
        string text => text,
        _ => throw new ListException(ListFailure.Unavailable, "A group value is invalid.")
    };

    private static BigInteger ScaleNumber(ListField field, JsonNode value)
    {
        var scalar = ListValidation.Scalar(field, value);
        if (scalar is long integer) return integer * ScaleFactor;

        // Scale the fractional part separately so multiplying a large decimal cannot
        // overflow or discard fractional digits. All stored numeric types fit this scale.
        var number = (decimal)scalar!;
        var whole = decimal.Truncate(number);
        var fraction = (number - whole) * (decimal)ScaleFactor;
        if (fraction != decimal.Truncate(fraction))
            throw new ListException(ListFailure.Unavailable, "A numeric value exceeds the supported summary scale.");
        return new BigInteger(whole) * ScaleFactor + new BigInteger(fraction);
    }

    private static BigInteger RoundedAverage(BigInteger sum, int count)
    {
        var quotient = BigInteger.DivRem(sum, count, out var remainder);
        var twiceRemainder = BigInteger.Abs(remainder) * 2;
        return twiceRemainder > count || twiceRemainder == count && !quotient.IsEven
            ? quotient + remainder.Sign : quotient;
    }

    private static string FormatNumber(BigInteger number)
    {
        var whole = BigInteger.DivRem(BigInteger.Abs(number), ScaleFactor, out var fraction);
        var sign = number.Sign < 0 ? "-" : "";
        var wholeText = sign + whole.ToString(CultureInfo.InvariantCulture);
        return fraction.IsZero ? wholeText : wholeText + "." +
            fraction.ToString($"D{ListValidation.DecimalScale}", CultureInfo.InvariantCulture).TrimEnd('0');
    }

    private static ListException Validation(string message) => new(ListFailure.Validation, message);

    internal sealed record Measure(ListField Field, ListSummaryOperator Operator)
    {
        internal string Key { get; } = Field.Id.ToString("D");
    }

    internal sealed class Bucket(int measureCount)
    {
        private int recordCount;
        private readonly Aggregate[] values = new Aggregate[measureCount];

        internal void Add(ListRecord row, Measure[] measures, Bucket? group = null)
        {
            recordCount++;
            if (group is not null) group.recordCount++;
            for (var index = 0; index < measures.Length; index++)
            {
                var measure = measures[index];
                var value = row.Values[measure.Key];
                if (value is null) continue;
                var number = BigInteger.Zero;
                if (measure.Operator != ListSummaryOperator.CountNonEmpty) number = ScaleNumber(measure.Field, value);
                else if (!NonEmpty(value)) continue;
                values[index].Add(measure.Operator, number);
                if (group is not null) group.values[index].Add(measure.Operator, number);
            }
        }

        internal ListSummaryBucket Result(Measure[] measures) =>
            new(recordCount, measures.Select((measure, index) => values[index].Result(measure.Operator)).ToArray());
    }

    private struct Aggregate
    {
        private int count;
        private BigInteger value;

        internal void Add(ListSummaryOperator operation, BigInteger sample)
        {
            value = operation switch
            {
                ListSummaryOperator.Min => count == 0 ? sample : BigInteger.Min(value, sample),
                ListSummaryOperator.Max => count == 0 ? sample : BigInteger.Max(value, sample),
                ListSummaryOperator.Sum or ListSummaryOperator.Average => value + sample,
                _ => value
            };
            count++;
        }

        internal readonly string? Result(ListSummaryOperator operation) => operation switch
        {
            ListSummaryOperator.CountNonEmpty => count.ToString(CultureInfo.InvariantCulture),
            _ when count == 0 => null,
            ListSummaryOperator.Average => FormatNumber(RoundedAverage(value, count)),
            _ => FormatNumber(value)
        };
    }
}
