# Lists record history

PostgreSQL and SQL Server implement the optional `IListRecordHistory` contract.
The ASP.NET Core adapter uses the same engine, actor resolution and write
protection as the existing record routes.

Paths are relative to `/api/workspaces/{workspaceId}/lists/{listId}`.

| Method and path | Result |
| --- | --- |
| `GET /records/{recordId}/history` | Revision metadata in descending order. Use `beforeRevision` from `nextBeforeRevision` to continue. `currentRevision` and `isDeleted` describe the record's current state. |
| `GET /records/{recordId}/history/{revision}` | The values and saved schema version for that revision. |
| `GET /records/deleted` | Deleted records ordered by their original number. Use `afterNumber` from `nextAfterNumber` to continue. |
| `POST /records/{recordId}/restore` | Restore values from a retained revision and return the new current record. |

Both collection routes take an optional `limit`. The default is 20 and the
maximum is 100, both subject to the host's lower page limit. Each request
requires current list read access. Restore also requires write access and
current read access to any lists referenced by the restored values.

Send `{"revision":1,"expectedRevision":3,"schemaVersion":2}` to restore revision
1 when the current record or deletion is at revision 3 and the list schema is at
version 2. A stale revision or schema returns 409. Restore validates the saved
values and reference targets against the current schema. A successful restore
increments the revision and keeps the original ID, number and creation
metadata. Deletion also increments the revision. Its revision identifies the
deleted state and serves as the restore precondition. Restore a value-bearing
revision from the history page.

Current reads, queries and exports exclude deleted records. History preserves
the current values and available value snapshots from the preceding 20 revision
numbers. A mutation prunes older snapshots for that record. Deleted records
remain recoverable until restored. Archived snapshots and deletion metadata
count toward the workspace storage quota. A mutation that would exceed the
quota leaves the record and history unchanged.

Install the `RecordHistory` migration and refresh runtime grants through the
normal [Lists setup](lists.md). Each existing live record starts with its
current revision. Records deleted before the migration retain their reserved
IDs. Their values were removed by the earlier deletion and cannot be recovered.
