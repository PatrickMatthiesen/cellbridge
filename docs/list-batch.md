# Atomic Lists record batches

Use a record batch to patch or delete up to 32 distinct existing records in one
list. PostgreSQL and SQL Server apply the operations in request order and commit
them together. Each operation requires the record's expected revision, and the
request requires the list's current schema version, including for delete-only
batches.

## HTTP

Set `CellBridgeListsOptions.EnableRecordBatchMutations` to `true` and use
`POST /api/workspaces/{workspaceId}/lists/{listId}/records/batch-mutations` with
JSON and the host's normal authentication and antiforgery credentials. The
default request body limit is 128 KiB. The endpoint accepts no query parameters.

```json
{
  "schemaVersion": 7,
  "operations": [
    {
      "recordId": "18300af1-d0fe-493b-a89d-102e4710668d",
      "expectedRevision": 4,
      "operation": "patch",
      "changes": [
        { "fieldId": "a14eb271-99ed-4813-a6d5-d370957b3822", "value": "Reviewed" }
      ]
    },
    {
      "recordId": "972a12ba-f5b0-4b79-9f42-8c28e0d03af2",
      "expectedRevision": 2,
      "operation": "delete"
    }
  ]
}
```

A patch requires at least one field change. Use `"remove": true` to remove a
value or `"value": null` to store an explicit null where the schema permits it.
Omit `changes` on a delete. The normal field, record size, workspace storage and
audit limits apply. A patch requires `Read` and `Write` on the source list and
`Read` on any newly assigned reference target lists. A delete-only batch
requires `Write` on the source list. The engine checks current workspace
membership or the host's authorization decisions.

Place reference removals before any delete that depends on them. If a surviving
record still references the target at the point of deletion, the batch fails.
Assigned reference targets must exist when the patch runs.

HTTP 200 confirms the commit. The response includes `schemaVersion` and an
`operations` array in request order. Each result includes `recordId`,
`operation` and `revision`. The revision advances once per operation.
For a delete, it identifies the deletion and can be used as `expectedRevision`
when [restoring the record](lists-history.md). Each committed operation writes
its own ordinary audit event and appears in the [change feed](list-changes.md)
as `record.update` or `record.delete`.

One operation failure rolls back the batch, including record history, reference
changes, quota charges and audit events. EF Core interceptors run through the
ordinary save pipeline. Database changes they make in the same transaction roll
back with the batch. Validation returns HTTP 400. Missing or
inaccessible resources return HTTP 404. Stale versions and reference conflicts
return HTTP 409. Limits return HTTP 413. A host whose engine lacks the batch
capability returns HTTP 501. No per-operation results are returned on failure.

The engine does not retry the transaction. If a timeout or dropped connection
leaves the commit outcome unknown, read the current records, deletion history
or change feed before deciding whether to submit another batch. The original
revision preconditions prevent a repeat from silently overwriting newer values.

## .NET SDK

Call `IListRecordBatchMutations.ApplyRecordBatchAsync` on either provider with a
`ListRecordBatchRequest`. Supply the authenticated `ListActor`, workspace ID,
list ID and cancellation token. The result uses the same fields as the HTTP
response. The SDK operation uses an exclusive workspace lock while writing so
concurrent requests in that workspace can wait for the batch to finish.

The [spreadsheet exchange](list-spreadsheet-exchange.md) route
`POST /records/batch` supports creates and conditional patches with individual
row commits. Use `POST /records/batch-mutations` when existing records must
change together.
