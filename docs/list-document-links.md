# Link a document or note from a list record

Use an optional `Document` or `Note` field to link a record to a supporting
resource. A record stores one resource ID per field. Reading or writing a list
does not grant access to the linked resource. The destination still authorizes
opening, downloading and editing it.

## Field values and exchange

Use the stable resource ID assigned by the document or note host. For CellBridge
documents this is the resource ID returned when the document is created. For
CellBridge browser notes use the underlying document resource ID, the same ID
accepted by the notes route. The host must preserve identity across renames
and avoid reusing IDs for different resources.

In the Lists JSON API, the value is a nonempty GUID encoded as a lowercase
hyphenated string, for example `"abcdef01-2345-6789-abcd-ef0123456789"`. The
field type distinguishes `Document` from `Note`, even when the GUID is the same.
Omit the field value or use `null` for no link. These field definitions have
`required: false` and take no target list or display field.

Lists checks the value format on write and accepts IDs without contacting the
target host. This allows imported links and links to resources that disappear
or become inaccessible. Record reads, history, CSV, XLSX and OData carry the ID
only. Spreadsheet input expects the canonical ID as text or an empty cell.
Native filters support equality and inequality against the ID or `null`.
Sorting uses the canonical ID string. OData exposes both types as nullable
`Edm.Guid` properties.

## Resolve labels

Send an authenticated `POST` to
`/api/workspaces/{workspaceId}/lists/{listId}/resource-links/resolve`.
Use the same antiforgery or integration authentication as other Lists POST
routes. The body contains source record and field IDs.

```json
{
  "lookups": [
    {
      "recordId": "c1543c81-35eb-4bc5-8a78-6c8c2f49469b",
      "fieldId": "35042a60-b32f-489a-9bd3-d537a0fe159d"
    }
  ]
}
```

Each entry counts against `ListLimits.MaxReferenceResolutions` (100 by default).
Lists requires read access to the active list and checks that all requested
fields are `Document` or `Note` fields in its current schema. An inaccessible or
archived list returns 404. An unknown field or other field type returns 400.
Lists looks up live records in that workspace and list. It sends at most one
batch to the host per request and deduplicates targets by field type and GUID.

The response contains one `{recordId, fieldId, label}` per lookup in request order.
A missing or deleted source record, empty value, absent resolver, or omitted
target label returns `label: null`. An inaccessible target and a missing target
have the same response. The endpoint returns no target URLs or target metadata
besides the verified labels. It does not cache or persist labels and sends
`Cache-Control: private, no-store`.

## Host resolver contract

Register a request-scoped implementation with
`services.AddScoped<IListResourceLinkResolver, YourResolver>()`. PostgreSQL
and SQL Server implement `IListResourceLinks`. A .NET caller can use that
interface and pass a resolver directly.

The resolver receives the authenticated `ListActor`, including its exact stable
subject and nullable tenant ID, plus the source workspace ID and list ID in
`ListResourceLinkScope`. Resolve each typed target inside the host namespace
mapped to that tenant and workspace. Treat a null tenant as a distinct scope
and omit a result when the tenant or workspace mapping cannot be verified.
Verify that each resource exists in that workspace with the requested type
and that this actor currently has read permission on it. Use the same target
authorization as a direct read. Source list access, authorship of the link
and the ability to find a resource by GUID supply no target permissions.

Return a `ListResourceLinkLabel` with the exact input scope and typed target
only after these checks pass. Use a nonblank plain-text label of at most 512
UTF-16 code units with no control characters. Omit a target if any required
check lacks a result. Lists accepts only matching, unique labels and discards
foreign, duplicate and malformed entries. The resolver runs outside the Lists
database transaction. Before returning any labels, Lists rechecks source list
read access and compares the requested source values.
Respect cancellation and use the request deadline to bound host work. A
resolver failure returns 503.

Lists has no package dependency on the document or notes implementation. The
host owns the mapping and target permission check. Clients should render
labels as plain text and use the host's normal authorized resource routes to
open links.
