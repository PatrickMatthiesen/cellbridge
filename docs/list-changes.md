# Lists change feed

Set `options.EnableChangeFeed = true` in `AddCellBridgeLists` to enable the
HTTP route. In WebDemo set `Lists:EnableChangeFeed` when you configure Lists
storage. The PostgreSQL and SQL Server engines implement `IListChangeFeed`.
The optional adapter is independent of the [document feed](document-changes.md).
Server-side .NET hosts can use [page refresh](list-refresh.md) to reload
one query window and preview conflicts without replacing unsaved edits.

## Read and refresh

1. Send `GET /api/workspaces/{workspaceId}/lists/{listId}/changes` to obtain
   an empty page and a protected cursor. Then load the current records. In
   this order, a change during loading can be received twice but cannot fall
   between the initial load and subscription.
2. Send the cursor as the `cursor` query parameter to that same endpoint.
   The optional `limit` defaults to 50. It cannot exceed 100 or the configured
   maximum page size. Process each page before storing its new cursor. While
   `hasMore` is true, continue immediately. Otherwise wait until the next poll.
3. Use `record.create`, `record.update`, `record.restore` and `record.delete` to
   refresh or remove affected records. A `schema.publish` invalidates the
   schema and any queries that use it. A `record.discussion` invalidates the
   [discussion threads](list-discussions.md) for the indicated record. Reload
   the threads even if the record revision is unchanged. A change includes
   `kind`, `createdUtc`, a nullable `recordId` and a decimal string `revision`. Schema events carry
   the schema version. Never replace local unsaved edits with a refresh.
4. On `resetRequired`, discard the cursor and stale local state and repeat
   step 1. This covers a missing retained checkpoint, a list archive cycle,
   or a change to the caller's stored membership or grant. A host policy is
   checked on each read. A host that needs to capture transient changes to
   its own external policy must invalidate client state on those changes.

An invalid, expired or out-of-scope cursor returns HTTP 400. Cursors expire
after 24 hours and bind the subject, tenant, route, workspace and list. Share
Data Protection keys among instances serving the same routes. An unauthorized
or missing list returns 404. Drop cached data and stop polling until the caller
has access again. A cursor confers no permission. Never send the raw SDK
checkpoint to a client. It contains an internal workspace audit position.

## Cost and scope

No separate write or delivery queue is added. Every poll runs a read
transaction with membership, grant and list checks. The feed reads the
existing workspace audit key range and projects only allowed actions.
It omits values, author and grant identities, private views and unrelated
lists. Discussion invalidations carry the current record revision and omit
thread IDs, versions, resolution status, and message content. The two providers
acquire the workspace quota row before allocating
the audit identity for each publication. Preserve this order in custom
writers. Operator pruning must remove only an old prefix of the audit log.

The empty path uses indexed lookups. A busy workspace can require scanning
unrelated events between the previous and current positions even when a
particular list is idle. Poll only visible lists, back off when idle, and
stop when the view is hidden. Use this feed for cache invalidation and
incremental refresh. It provides neither a keystroke stream nor guaranteed
delivery of every event to an external system.
