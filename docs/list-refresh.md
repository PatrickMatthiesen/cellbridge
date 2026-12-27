# Refresh a visible Lists page in .NET

`RefreshPageAsync` is an opt-in helper in `CellBridge.Lists`. It uses
`IListEngine` with `IListChangeFeed`, implemented by the PostgreSQL and SQL
Server engines. A call reads one bounded feed batch and queries at most one
page. An idle poll only reads the feed. A discussion event identifies the
record whose discussions to reload, even when its revision has stayed the
same. A discussion-only batch skips the record query.

## Host flow

1. Authenticate the request and derive the `ListActor` from the host identity.
   Open the visible window with a `ListQuery` and a null checkpoint. The helper
   takes the feed baseline before issuing the record query. A mutation during
   the initial load can appear in the page and again in a later poll.
2. Keep the returned checkpoint with that caller, tenant, workspace, list,
   and query, including its filters, sort keys, page size and `AfterRecordId`.
   Keep it server-side or protect it as a unit with that context and an
   expiration. Treat client-supplied route and query changes as a new window.
   A checkpoint confers no permission. See the [List change feed](list-changes.md)
   for the feed's authorization and retention behavior.
3. Serialize polls for each window. On `Reloaded`, replace the server page
   with `Page`, including its new `NextRecordId`. Every record mutation
   reruns the query so changed filters, sort positions or records outside the
   previous page can affect the visible window. On `Unchanged`, keep the
   server page. For either result, handle the discussion IDs and draft
   impacts before advancing the checkpoint. Schedule the next bounded poll
   promptly when `HasMore` is true. Otherwise back off when idle and stop
   polling when the window closes.
4. On `RebaselineRequired`, discard the checkpoint and cached server rows,
   schema and discussions. Refresh the authorized schema and query as needed,
   then reopen with a null checkpoint. If a keyset anchor disappeared or
   stopped matching the filter, obtain a valid anchor or reopen the first
   page. On `AccessLost`, clear the same data and stop polling until the
   caller has access again. In either case keep unsaved work private to the
   same caller and list. Apply the same invalidation when the host learns of a
   change to its external authorization policy.

This example shows a single poll. The `window` operations represent host code
that maintains the visible view and its separate local editor state.

```csharp
using CellBridge.Lists;

var result = await engine.RefreshPageAsync(
    actor, workspaceId, listId, window.Query,
    checkpoint: window.Checkpoint, // null on open
    drafts: window.DirtyRows,      // optional, scoped to this window
    limits: listsLimits,           // pass the engine's limits if customized
    ct: requestAborted);

switch (result.Status)
{
    case ListPageRefreshStatus.Reloaded:
    case ListPageRefreshStatus.Unchanged:
        if (result.Page is { } page)
            window.ReplaceServerPage(page);
        window.InvalidateDiscussions(result.InvalidatedDiscussions);
        window.MarkAffectedDrafts(result.AffectedDrafts);
        window.Checkpoint = result.Checkpoint;
        window.ScheduleNextPoll(immediate: result.HasMore);
        break;

    case ListPageRefreshStatus.RebaselineRequired:
        window.ClearServerData();
        window.Checkpoint = null;
        window.ReopenWithAuthorizedQuery();
        break;

    case ListPageRefreshStatus.AccessLost:
        window.ClearServerData();
        window.Checkpoint = null;
        window.StopPolling();
        break;
}
```

The feed, record query and optional schema read each use the current caller's
authorization. A refresh can span separate reads. If authorization is
unavailable, hide cached server data until the caller can load a fresh
authorized baseline. A failed or canceled call supplies no new checkpoint.
Retry a canceled call from the previous checkpoint if the same caller and
window are still active.

Use the same `ListLimits` as the engine for custom limits. The default feed batch is
50 changes, capped by the engine's maximum page size. An explicit
`changeLimit` can be at most 100 and must fit that page size. The query page
and supplied draft count must also fit `MaxPageSize`.

## Preserve unsaved edits

Keep the draft with the caller's editor. Refresh accepts no drafts, dirty
record IDs with their original revisions, or those IDs and revisions plus a
`MergeRequest` with the original field values and proposed edits. Supply
distinct IDs for dirty rows belonging to this window. Hosts that keep drafts
entirely in the client can reconcile them with the returned page there.

`AffectedDrafts` identifies dirty rows whose revisions changed, whose edits
use an older schema, or that are outside the refreshed window. A row outside
the window may have stopped matching the filter, moved to another page, or
been deleted. `DeleteObserved` means the latest mutation for that row in this
batch was a newer deletion. Keep off-page drafts so the caller can decide
what to do with them.

For a changed row still in view, the helper can use `ListMerge.Preview` to
show conflicting fields and suggest edits that still apply. An incomplete
draft or one that needs a schema rebase can return `PreviewFailure` while the
server page still refreshes. The server page contains no applied draft
values. Review the preview before saving through the usual authorized
revision-checked update. Draft values can appear in the preview, so include
the preview only in results for the caller who supplied those values.
