# Document change feed

Hosts can opt in to an authenticated change feed for a single document.
It uses the same CellBridge subject claim, document read permissions, request
timeout and admission limits as other CellBridge document endpoints.

```csharp
using CellBridge.AspNetCore;
using Microsoft.Extensions.DependencyInjection;

// In the host's service registration, alongside the existing CellBridge registration.
builder.Services.AddDataProtection();

// After building the host and configuring authentication and authorization.
app.MapCellBridgeDocumentChanges();
```

The mapping signature is `MapCellBridgeDocumentChanges(this IEndpointRouteBuilder endpoints, string audience = "documents")`.
Set a distinct, stable `audience` for independent feeds that share a Data Protection
key ring. Instances serving the same feed must share their Data Protection keys and
application name and use the same audience and request path base.

## Poll for changes

With stored grants, a baseline or idle poll reads one current document head.
A page of new revisions adds one bounded history read and one final head
check. External authorization is evaluated afresh and can require additional
reads. Polling does not renew or expire presence, read package content or
write a separate notification log. WebDemo maps the endpoint. Embedded hosts
choose whether to map it. See also [Lists changes](list-changes.md).

Send `GET /api/documents/{resourceId}/changes` without a cursor to establish a
baseline at the current saved revision. The response has an empty `changes` array
and a cursor. Pass the cursor back unchanged as the `cursor` query parameter to
read after that baseline. `limit` defaults to 50 and accepts 1 through 100.

```json
{
  "changes": [
    { "kind": "saved", "revision": "42", "createdUtc": "2026-12-27T09:30:00Z" }
  ],
  "cursor": "<opaque cursor>",
  "hasMore": false,
  "resetRequired": false
}
```

Saved revisions appear in ascending revision order. A restore that creates a
revision appears as `saved`. Revision numbers are decimal strings, so clients can
handle them without loss of integer precision. The response contains no document
content or author information. Lease, presence and uncommitted changes do not
appear in the feed.

Use the returned cursor after processing the page. Continue with it immediately
when `hasMore` is true. When `hasMore` is false, keep the cursor for the next poll.
The feed checks read permission on every poll and rechecks the current document
before returning a page. An unknown, deleted or unreadable resource returns `404`.
Endpoint responses use `Cache-Control: no-store`.

When a reader still has access after a stored grant change, rename or move, the
feed emits an `invalidated` entry with `revision` and `createdUtc` both set to
`null`. Refresh the document metadata and permissions on receiving it. Each page
can include one such entry, before any saved revisions. These entries summarize
changes visible in the document head. An intervening rename that restores the
same path and leaves the same retired path count can pass undetected. External
authorization decisions are checked on each poll. The feed only emits an
invalidation for external authority changes reflected in the document head.

## Recover a cursor

Cursors expire after 24 hours. They are scoped to the authenticated subject,
resource, audience and request path base, and to the document tenant and workspace
when configured. A malformed, expired or out-of-scope cursor returns `400`.

A lifecycle mismatch or a gap in saved revisions returns `200` with
`resetRequired: true`, an empty `changes` array, `cursor: null` and `hasMore: false`.
The client should discard its old cursor, request a new baseline, then refresh
the document state. Start polling from the new baseline to catch saves that occur
during the refresh.

Server-side callers can use
`CellBridgeDocumentService.ReadDocumentChangesAsync(resourceId, actor, checkpoint, limit, cancellationToken)`.
Keep the returned `DocumentChangeCheckpoint` on the server or protect it before
giving it to a client. Pass `null` to establish a baseline.
