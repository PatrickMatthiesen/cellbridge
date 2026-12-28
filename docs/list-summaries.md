# List summaries

Summarize every matching record in an active list with `IListEngine.SummarizeAsync` (an extension in `CellBridge.Lists`). It uses the engine's existing `ListQuery` filters, authorization and complete-view export version. Pass the engine's `ListLimits` when you configure limits other than the defaults.

```csharp
var result = await engine.SummarizeAsync(actor, workspaceId, listId,
    new ListSummaryRequest(definition.SchemaVersion, query,
        [new(budgetFieldId, ListSummaryOperator.Sum),
         new(budgetFieldId, ListSummaryOperator.Average)], statusFieldId),
    limits, cancellationToken);
```

The request must specify the current schema version. You can pass the query from a saved view. Remove any `AfterRecordId` before calling. The query's `Limit` must be valid for the host, and the summary uses its own batch size to read all matches.

## Results

- `Global` always contains the record count and requested measures for all matches. Use an empty `Measures` array for record counts alone.
- Optional `GroupByFieldId` adds a bucket for each observed choice ID, boolean, date, or UTC timestamp day. Keys are strings. Booleans use `"false"` and `"true"`, and days use `YYYY-MM-DD`. Missing and null values share a single null bucket. The null bucket comes first when present, followed by keys in ordinal order.
- `CountNonEmpty` works on any field. It skips missing values, nulls, empty strings, and empty arrays. It counts zero, false, and whitespace.
- `Sum`, `Average`, `Min`, and `Max` accept Integer, Decimal, Money, Percentage, and Duration. They skip missing and null values and return null when there are no numeric samples. Percentage values use the stored 0–100 units. Durations use seconds.
- Each bucket's `Values` array follows the order of `Columns`. The measures use invariant decimal strings, so sums above the .NET decimal range and integers above JavaScript's safe integer range remain exact. Averages round to 12 decimal places with midpoint ties going to the even last digit. Trailing fractional zeros are omitted.
- A numeric Money column includes its currency code. Each measure uses a single field, whose currency is fixed by the schema. Different currencies can appear in separate columns.

## HTTP

Set `options.EnableSummaries = true` in `AddCellBridgeLists` and map the regular Lists endpoints. Send a JSON `POST /api/workspaces/{workspaceId}/lists/{listId}/records/summary` with the usual Lists authentication and antiforgery handling. This is a read operation with a request body. Responses are private and marked `no-store`.

```json
{
  "schemaVersion": 1,
  "query": {},
  "measures": [
    { "fieldId": "fe08a147-aee9-440c-888d-385330c6b4a1", "operator": "Sum" }
  ],
  "groupByFieldId": "3359b138-8a4c-425c-8d8c-a848532f2589"
}
```

The endpoint returns `schemaVersion`, `groupByFieldId`, `columns`, `global`, and `groups`. A group contains `key` and `summary`. Each summary contains `recordCount` and `values`. The response contains no field names, choice labels, record IDs, or link targets. Resolve choice labels from the list schema when needed.

## Limits and consistency

A summary can read up to 10,000 matching records and return up to 256 groups, including the null bucket, and 16 distinct measures. A limit violation returns `ListFailure.Limit` or HTTP 413. Invalid fields, operators, or cursor parameters return validation errors or HTTP 400. An engine without `IListExportVersionProvider` returns `NotSupported` or HTTP 501.

The traversal reads authorized pages of up to 500 records, subject to the host's lower page limit. It checks the schema and archive generation across pages and reauthorizes the list read when checking the final version. If that check detects a version change, it returns a conflict (HTTP 409) with no partial summary. The built-in providers also change the export version on some writes elsewhere in the workspace. An archived or inaccessible list returns the standard Lists access error, which maps to HTTP 404. The adapter applies the host's configured request timeout.
