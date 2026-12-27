# Browser editor discussions

Open an Office document in the browser, select a location in the saved document
and choose **Discuss**. Start a thread on a Word body paragraph, a visible Excel
worksheet range or a PowerPoint slide or object. In [Browser Notes](browser-notes.md),
select a source line or line range in a saved Markdown or plain-text note.
Use **@Mention people** to pick
recipients who already have access. Typing a name in the message leaves it as
plain text. You can also assign an open thread, reply, resolve or reopen it.

The **Inbox** lists notifications for documents you can currently read that have
an editor mounted in the same route group. Open a notification to see its thread and use **Mark as read**
to clear its unread indicator. The editor checks for updates while the tab is
visible. Mentions and assignments live inside CellBridge.

Each thread records the saved revision and location. **Go to location** works
while that revision is current. **Open revision** opens the saved revision,
subject to normal revision access and retention. In Notes it opens the anchored
lines in version history. Save local edits and select a new location to start
a thread on the new revision. Discussion
changes use separate optimistic versions. If another reviewer changes the
discussion first, refresh and check the new state before retrying.

## WebDemo

WebDemo uses its existing accounts and document grants. Readers can see threads
and their own notifications. Writers can post. To let read-only collaborators
post and manage threads too, set `EditorDiscussions__AllowReadersToPost=true`.
Grant them read access through the library first. Their file access stays
read-only.

Single-instance WebDemo enables discussions by default. It stores a protected
snapshot outside the web root under the service account's local application data
directory, scoped to the WebDemo content root. Set `EditorDiscussions__Root` to
choose a private persistent directory. Preserve that directory and the Identity
Data Protection keys together. On Windows, give the service account access
through the directory ACL. On Unix, use a directory accessible only to the
service account.

For several instances, set `EditorDiscussions__Enabled=true` and give every
instance the same private root on a filesystem that supports exclusive locks
and atomic replacement. Use the same Data Protection keys and application name
on each instance. Set `EditorDiscussions__Enabled=false` to hide the panel and
disable its endpoints.

Discussion data has a separate lifecycle from saved document bytes, including
native Word comments. Deleting or replacing a document hides discussions and notices
for its prior lifetime. The file store retains that data for host-managed
retention. The WebDemo snapshot holds up to 256 document lifetimes and 16 MiB
of protected data. The editor allows 40 threads per lifetime, 23 replies per
thread, 2,000 characters per message, eight mentions per message, and 200
notification entries per lifetime. New notifications can replace an older
notification of the same kind for that recipient and thread. The store can
discard older read notifications to make room.

## Embedded editors

Opt in by registering `AddCellBridgeEditorDiscussions<TStore>()` alongside
`AddCellBridgeEditors()` for Office editors or `AddAntiforgery()` for a host
using only Notes. Map the editors with `MapCellBridgeEditors` and/or
`MapCellBridgeNotes`. Implement `IEditorDiscussionStore` with atomic
snapshot version checks and invoke its authorization callback immediately
before publication. Register an `IEditorDiscussionDirectory` for up to 64
trusted candidates per document. CellBridge checks each candidate's document
access before offering them as a recipient. A custom
`IEditorDiscussionReaderPolicy` can allow current readers to post without
changing their document grant.

Discussion endpoints follow the mounted editor routes. They use the editor's
antiforgery token for reads, writes and inbox actions. Every request checks
current document access, and each inbox entry is checked against its own
document before being shown.

Browser Notes supports discussion threads, replies, mentions, assignments
and resolution. [Suggestions and review decisions](review-decisions.md) are
available in the Office browser editors.
