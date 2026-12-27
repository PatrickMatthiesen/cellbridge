# Lists rollups

A rollup counts matching child records and calculates measures for a selection of parent records. For example, a Tasks list can have a Project field of type `Reference` pointing to the Projects list. A rollup on Tasks can return each selected project's open task count, total budget, and average budget.

## SDK and HTTP

Call `engine.RollupAsync(actor, workspaceId, tasksListId, request, limits, cancellationToken)` from the `CellBridge.Lists` SDK. The PostgreSQL and SQL Server engines implement the required `IListRollupParentReader` and `IListExportVersionProvider` capabilities. Pass the engine's `ListLimits` when it uses custom values.

Set `EnableRollups = true` in the host's `AddCellBridgeLists` options to expose `POST /api/workspaces/{workspaceId}/lists/{listId}/records/rollup`. The route defaults to disabled. The URL identifies the child list, and its reference field determines the parent list in the same workspace. Use the existing authenticated Lists session and antiforgery token, or the host's configured non-cookie bearer integration.

## Example

Suppose Tasks has Project, Open, and Budget fields with IDs ending in `101`, `102`, and `103`. Budget is a Money field in DKK. Use the Projects and Tasks schema versions from current list definitions and project IDs from an authorized Projects read.

```json
{
  "childSchemaVersion": 3,
  "parentSchemaVersion": 2,
  "referenceFieldId": "00000000-0000-0000-0000-000000000101",
  "parentRecordIds": [
    "00000000-0000-0000-0000-000000000201",
    "00000000-0000-0000-0000-000000000202"
  ],
  "query": {
    "filters": [
      { "fieldId": "00000000-0000-0000-0000-000000000102", "operator": "Equal", "value": true }
    ]
  },
  "measures": [
    { "fieldId": "00000000-0000-0000-0000-000000000103", "operator": "Sum" },
    { "fieldId": "00000000-0000-0000-0000-000000000103", "operator": "Average" }
  ]
}
```

If the first project has three open tasks with budgets of 10 DKK, 15 DKK, and a blank value, and the second project has zero matching tasks, the response is:

```json
{
  "childSchemaVersion": 3,
  "parentSchemaVersion": 2,
  "referenceFieldId": "00000000-0000-0000-0000-000000000101",
  "parentListId": "00000000-0000-0000-0000-000000000301",
  "columns": [
    { "fieldId": "00000000-0000-0000-0000-000000000103", "operator": "Sum", "currencyCode": "DKK" },
    { "fieldId": "00000000-0000-0000-0000-000000000103", "operator": "Average", "currencyCode": "DKK" }
  ],
  "parents": [
    {
      "parentRecordId": "00000000-0000-0000-0000-000000000201",
      "summary": { "recordCount": 3, "values": ["25", "12.5"] }
    },
    {
      "parentRecordId": "00000000-0000-0000-0000-000000000202",
      "summary": { "recordCount": 0, "values": [null, null] }
    }
  ]
}
```

Pass `[]` for `measures` to get counts alone. Each bucket covers child rows whose reference matches that parent ID and whose fields satisfy `query`. The response preserves the order of requested parents and measures. It includes the matching child count even when measure cells are blank. `CountNonEmpty` counts values other than null, empty strings, and empty arrays. `Sum`, `Average`, `Min`, and `Max` use the summary numeric rules and return invariant decimal strings, or `null` for a bucket with no numeric samples. Averages round ties to even at 12 decimal places. Money columns identify the field currency.

## Access, consistency, and limits

- Both lists must be active and readable under the workspace's authorization mode. The engine verifies all selected parent IDs in one batch. An inaccessible or missing list or selected record fails the whole request with HTTP `404`. The response contains only IDs, version numbers, measure metadata, and aggregates.
- The engine checks both lists' authorized export versions before and after the child traversal. A schema mismatch or a committed change detected by those versions fails the request with HTTP `409`. The built-in engines also invalidate a rollup when another write advances the workspace counters.
- A request accepts 1 to 100 distinct parent IDs, up to 16 distinct field and operator pairs, and up to 10,000 rows matching the child query. The scan budget includes matching rows with blank references or references outside the selection. Add selective child filters for large lists. Exceeding a size limit returns HTTP `413`.
- Use a complete `ListQuery` with its normal filter and sort limits. Leave the cursor unset. The SDK validates the query's page limit and traverses the full query in pages of at most 500 records or the configured maximum page size, whichever is smaller. The HTTP adapter also applies the host's request body limit and deadline, which default to 128 KiB and 30 seconds.
