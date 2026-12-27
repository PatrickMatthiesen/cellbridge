# Browser Notes

Browser Notes opens UTF-8 `.md` and `.txt` documents up to 256 KiB. Markdown
notes have a source editor and a preview with tables and checklists. Edit
checklists in the source. Plain-text notes use a text editor. Readers can
open both formats and view their saved revisions.
Edits preserve uniform line endings and convert mixed line endings to LF.

Notes use the host's CellBridge document store, permissions and retained
revisions. Native OneNote uses its own Office integration.

## Editing and recovery

Notes autosave after a one-second pause. **Save now** saves immediately.
The status shows pending edits, saves in progress and failed saves. If a
save fails, **Retry save** sends it again. When a different writer has saved
first, **Copy local edits** or **Download local edits** preserves your text.
Use **Reopen saved note** to load the current revision after saving your
local copy. Closing or reloading the tab clears unsaved edits from memory.

Open **Version history** to preview a saved revision. If you have write
access and your edits are saved, **Restore this revision** saves the
previewed text as the current note. Restoration checks the current revision
again before publishing.

When the host enables shared refresh, Notes checks for saved revisions and
changes to document metadata or permissions about every five seconds while the
tab is visible. It slows down after failures and checks again when you return
to the tab. A clean note refreshes in place. Close version history to let Notes
refresh the current note. If you have local edits when the note changes, Notes
keeps your text and pauses autosave. Copy or download your edits before choosing
**Reopen saved note**. If the server has yet to confirm a save or restore, retry
that operation to check its outcome. If you lose read access, Notes hides the
saved view and keeps any local edits available to copy or download.

The Markdown renderer treats embedded HTML as text and displays image
descriptions without fetching images. Links to web pages and relative
paths open separately from the note. All preview assets are bundled with
the editor package.

## Enable Notes in an ASP.NET Core host

Register antiforgery with `AddAntiforgery()` or `AddCellBridgeEditors()`
alongside the normal CellBridge services and host authentication. Map the
editor and its API where you mount the other host routes.

```csharp
using CellBridge.Editors.AspNetCore;

app.MapCellBridgeNotes(libraryPath: "/library");
```

Open `/notes/{id}` using the document's resource ID. An optional
`returnUrl` query parameter can override the back link with a local URL.
Notes route URLs include the host route group or `PathBase`. The library
path is relative to the application root. The host can create new notes by
creating regular CellBridge documents with empty UTF-8 content and a
`.md` or `.txt` filename.

For shared refresh, register ASP.NET Core Data Protection and map the
[document change feed](document-changes.md) alongside Notes on the same origin
and route group. The browser establishes a feed baseline before reading the
note so it can observe saves that overlap the read. The default Notes mapping
opens the note directly and does not poll.

```csharp
using CellBridge.AspNetCore;
using CellBridge.Editors.AspNetCore;

app.MapCellBridgeNotes(libraryPath: "/library", enableChangeFeed: true);
app.MapCellBridgeDocumentChanges();
```

| Method | Path | Purpose |
| --- | --- | --- |
| GET | `/api/notes/{id}` | Read current text, revision, lifecycle and edit capability |
| POST | `/api/notes/{id}` | Save UTF-8 note text against the supplied revision and lifecycle |
| GET | `/api/notes/{id}/versions?offset=0` | List a page of saved revisions |
| GET | `/api/notes/{id}/versions/{revision}` | Read a saved revision |
| POST | `/api/notes/{id}/versions/{revision}/restore` | Save a historical revision's text against the current revision and lifecycle |

Both POST requests take JSON with `revision` and `lifecycleGeneration`
as decimal strings and `operationId` as a 32-digit hexadecimal GUID. A save
also takes `text`. Send the current note's `csrfToken` in the
`X-CellBridge-CSRF` header. Keep the operation ID if retrying the same
request after a lost response. An outdated revision or lifecycle returns
HTTP 409.
