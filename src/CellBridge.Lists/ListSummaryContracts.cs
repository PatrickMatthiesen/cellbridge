namespace CellBridge.Lists;

public enum ListSummaryOperator { CountNonEmpty, Sum, Average, Min, Max }

public sealed record ListSummaryMeasure(Guid FieldId, ListSummaryOperator Operator);

/// <summary>Summarizes an entire query. An empty set of measures returns record counts.</summary>
public sealed record ListSummaryRequest(long SchemaVersion, ListQuery Query,
    IReadOnlyList<ListSummaryMeasure> Measures, Guid? GroupByFieldId = null);

public sealed record ListSummaryColumn(Guid FieldId, ListSummaryOperator Operator, string? CurrencyCode);

/// <summary>Values match the response's column order and use invariant decimal strings.</summary>
public sealed record ListSummaryBucket(int RecordCount, IReadOnlyList<string?> Values);

public sealed record ListSummaryGroup(string? Key, ListSummaryBucket Summary);

public sealed record ListSummaryResult(long SchemaVersion, Guid? GroupByFieldId,
    IReadOnlyList<ListSummaryColumn> Columns, ListSummaryBucket Global, IReadOnlyList<ListSummaryGroup> Groups);
