# Archive and restore a list

Archive hides a complete list from ordinary discovery, schema and record access,
history, queries, views, exports and reference lookups. Restore makes the same
list visible according to its current permissions. List and record IDs, record
numbers, schema and record revisions, deletion history, saved views and grants
stay in place. Create receipts keep their existing expiry times.

## Permission and recovery

- Built-in authorization requires current workspace membership and the list's
  `Design` grant for archive, archived discovery and restore. `Read` and
  `Write` alone give no access to an archive. Workspace grant administrators can
  change grants on archived list IDs, including assigning a designer to recover
  a list after its original designers leave. Membership removal revokes the
  subject's grants on both active and archived lists.
- Host authorization requires workspace `UseLists` and per-list `Design`.
  Archived discovery checks `Design` per candidate, independent of any blanket
  `Read` decision. The host can grant or revoke recovery access through its own
  authority. Restore gives the caller the definition. Subsequent record access
  requires the usual permissions.
- Another active list's live record references block archive. Archive the source
  first or remove its live links. Archived sources retain their links and still
  protect linked records from deletion. If an archived source links to another
  archived list, restore the target first. Self-references stay with the list.
  Existing reference field definitions and history retain stored IDs. New
  assignments and label resolution require an active target list.

## SDK and HTTP

Both database engines implement the optional `IListArchive` interface.
`ArchiveListAsync` returns an `ArchivedList` summary.
`GetArchivedListsPageAsync` returns only summaries and an optional continuation.
`RestoreListAsync` returns the active `ListDefinition`.

The HTTP routes are relative to `/api/workspaces/{workspaceId}/lists`.

| Method and path | Request |
| --- | --- |
| `POST /{listId}/archive` | `expectedSchemaVersion` and `expectedLifecycleVersion` from the active list definition |
| `GET /archived` | Optional `pageSize` (1 to 256) and `continuation` |
| `POST /{listId}/restore` | `expectedSchemaVersion` and `expectedLifecycleVersion` from the archived summary |

Both POST requests take a JSON object with the two versions. Existing and newly
created lists start at lifecycle version 1. Every archive or restore increments
that version and preserves the schema version. A stale condition or a request
against the wrong archive state returns HTTP 409. Ordinary HTTP routes return 404
while the list is archived. Record query cursors issued before archive expire
when the list is restored. The archived and active discovery routes use separate
continuations scoped to the workspace and caller. A host-authorized page can be
empty and still have a continuation.

## Storage and upgrades

Each transition takes the workspace authorization lock exclusively, checks both
versions and records one `list.archive` or `list.restore` audit event in the same
transaction. The audit revision contains the new lifecycle version. Every archived
list still counts against the list limit. Its retained data still consumes its
original storage and identity allocations. The transition charges ordinary audit
and storage quota for its audit event. If that charge fails, the transaction rolls
back. A hard delete or archive expiry is outside this API.

Apply EF migration `20261227100000_ListArchive` before starting the updated host.
It adds the archive timestamp and lifecycle version to the existing lists table
and initializes previously stored lists as active. PostgreSQL setup advances the
schema marker to version 7. SQL Server checks the updated EF migration history.
Both providers use the existing table grants and workspace isolation policies.
