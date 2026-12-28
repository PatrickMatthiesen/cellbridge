# Lists views, queries and reference labels

## Saved views

A saved view contains a query, a name, an ordered set of visible field IDs and
optional presentation hints. The caller supplies the view ID. Use a fresh ID
when creating a view after deleting a previous one.

- Use `PUT /{listId}/views` with `expectedVersion: 0` to create a view. The
  response starts at version 1. Update by sending the last returned version
  and the full view settings. The response advances the version by one.
  Existing saved views load as shared views at version 1.
- Use `DELETE /{listId}/views/{viewId}?expectedVersion=2&scope=Personal` for a
  conditional delete. The default scope is `Shared`. Stale versions return
  HTTP 409. A missing view returns HTTP 404. Successful deletes free the saved
  view's slot and its storage charge. Normal audit quotas apply to both writes.
- Shared views are visible to list readers and writable by actors with Design
  permission. Personal views require Read permission and are visible and
  writable only by their creator. Scope is part of the view identity. A shared
  view and separate actors' personal views can use the same ID. Both scopes
  count against `MaxViewsPerList`.
- A table can group by any field. A board requires a choice field in
  `groupByFieldId`. A calendar requires a date or timestamp
  `calendarStartFieldId` and can use a distinct `calendarEndFieldId` of the same
  type. These settings guide the caller's display. Record queries still return
  ordinary pages. Save a query without a page cursor.

See [timeline, gallery and conditional formatting](list-view-presentation.md)
for the other presentation settings and examples.

The .NET equivalents are `GetViewsAsync`, `SaveViewAsync` and `DeleteViewAsync`.
SQL Server deployments with a manually provisioned runtime role need
`GRANT DELETE ON OBJECT::cellbridge_lists.saved_views TO cellbridge_lists_runtime`
or the equivalent grant to their role. The Lists setup tool includes the grant.

## Native record queries

Pass a `ListQuery` inside the request body for `POST /{listId}/records/query`, or
call `QueryAsync` with that query. The existing `sortFieldId` and `descending`
options continue to work. Use `sortFields` to apply several keys in order, each
with its own direction. An ascending key orders nulls first. A descending key
orders nulls last. Multi-field sorts break ties by ascending record UUID.
Single-field and UUID-only legacy sorts use the requested direction for the
UUID tie breaker. Sort fields must be distinct and the default limit is four.

Filters default to `filterMode: "All"` for AND. Set `filterMode: "Any"` for OR
across the supplied filters. Omitted or empty filters match every record.
`Contains` and `StartsWith` accept literal, case-sensitive text on text fields.
Whitespace and wildcard characters are significant. An empty string matches
every non-null text value. Search terms are limited to 4,000 UTF-16 code units
and to the field's own maximum length.

Send the same query with the returned `nextCursor` for the next HTTP page.
Changing filter mode, filters or sort keys invalidates the cursor. The anchor
must still be present and match the query. Record edits during paging can
change the results. The database providers bind filter terms and page anchors
as parameters and evaluate the filters, ordering and page limit in SQL.

## Resolve reference labels in a batch

Use `POST /{listId}/references/resolve` with a body containing
`lookups: [{ "recordId": "...", "fieldId": "..." }]`. The .NET equivalent is
`ResolveReferencesAsync`. Each lookup names a record in the source list and a
reference field on that list. A batch contains at least one lookup and defaults
to a maximum of 100 via `MaxReferenceResolutions`. Results preserve lookup
order, including repeated lookups.

The actor needs Read permission on the source list and every target list
named by those fields. A denied target fails the whole request. An unset
reference or missing source record returns null for both `targetRecordId`
and `target`. A stale reference returns the stored `targetRecordId` and a null
`target` after the target permission check. A live target includes its record
number and its configured display value, which can be null. The existing
single-reference endpoint returns HTTP 404 when there is no live target.
