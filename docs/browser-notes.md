# Browser Notes

Browser Notes opens UTF-8 `.md` and `.txt` documents up to 256 KiB. Markdown
notes have a source editor and a preview with tables and checklists. With
write access, select a checkbox in the current preview to update its task
marker in the source. This works for nested tasks and tasks with identical
labels. Checkboxes in saved history and read-only views are disabled.
Plain-text notes use a text editor. Readers can open both formats and view
their saved revisions.
Edits preserve uniform line endings and convert mixed line endings to LF.

Notes use the host's CellBridge document store, permissions and retained
revisions. Native OneNote uses its own Office integration.

## Editing and recovery

Notes autosave after a one-second pause. **Save now** saves immediately.
The status shows pending edits, saves in progress and failed saves. If a
save fails, **Retry save** sends it again.

When a different writer saves first, **Review saved changes** compares the
revision you edited, your current draft and the latest saved revision you have
access to. The comparison works by lines. Changes to different lines can be
combined, and identical edits are included once. Preview the merged text, then
select **Apply to editor**. Notes checks the saved revision and your write
access again. Select **Save now** to publish the merged draft. If another
revision appeared in the meantime, review the new comparison first.

For overlapping changes, the review shows the original lines, your edits and
the saved edits. You can revise your draft and run the review again. If Notes
cannot offer a merge, you can still inspect the saved text when you have read
access. **Copy local edits** and **Download local edits** preserve your draft.
**Reopen saved note** loads the current revision and clears the draft after
confirmation.

To keep unsaved edits through a reload, open **Draft recovery** and select
**Keep recovery drafts from this tab** while signed in and connected. Notes
stores encrypted checkpoints in this browser. After reopening the same
editable note, choose a checkpoint and select **Review draft**. Use
**Recover to editor** to load the edits into a clean editor. Select **Save now**
to publish them.

If a newer revision exists, recovering the draft pauses saving and offers
**Review saved changes**. Notes uses the draft's original revision for the
three-way comparison. If that revision is no longer available, select
**Export as text** to keep a copy. **Discard draft** removes the selected
checkpoint. See the [draft recovery guide](editor-draft-recovery.md) for access
requirements and retention limits.

Open **Version history** to preview a saved revision. If you have write
access and your edits are saved, **Restore this revision** saves the
previewed text as the current note. Restoration checks the current revision
again before publishing.

When the host enables shared refresh, Notes checks for saved revisions and
changes to document metadata or permissions about every five seconds while the
tab is visible. It slows down after failures and checks again when you return
to the tab. A clean note refreshes in place. Close version history to let Notes
refresh the current note. If you have local edits when the note changes, Notes
keeps your text and pauses autosave so you can review saved changes. If the
server has yet to confirm a save or restore, retry that operation to check its
outcome. If you lose read access, Notes hides the saved view and keeps any local
edits available to copy or download.

## Import and download

**Download saved note** fetches the latest saved revision with your read access
and downloads it with the note's `.md` or `.txt` filename. Use **Download local
edits** to download the draft in the editor.

With write access, **Import text** opens a UTF-8 `.md` or `.txt` file from your
device. Confirm to replace the editor text, including any unsaved edits. The
import keeps the note's filename and format and follows its current line endings.
The browser rejects unsupported file types, invalid UTF-8, unsupported control
characters and text over the 256 KiB limit. Imported text autosaves during
normal editing. If you have applied a merge, use **Save now**.

## Markdown preview

The Markdown renderer treats embedded HTML as text and displays image
descriptions without fetching images. Links to web pages and relative
paths open separately from the note. All preview assets are bundled with
the editor package.

## Discuss a saved note

When your host enables editor discussions, place the caret on a source line or
select a range in the Markdown source or plain text. Open **Discuss** and use
**Start thread**. To start a thread, save any local edits and select the location
again in the current revision. Readers can select text in the read-only editor.
Your host decides whether readers can post.

Use **@Mention people**, **Assign to** and **Post reply** in the discussion
panel. **Inbox** opens a thread from a mention or assignment. **Go to
location** selects the source lines while the anchored revision is current
and your editor is clean. **Open revision** shows the original lines in version
history if that revision is still available to you. Line numbers stay with
their saved revision when the note changes.

See the [discussion guide](editor-discussions.md) for permissions and hosting.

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

To enable discussions, register a store with
`AddCellBridgeEditorDiscussions<TStore>()` before building the host. Map
`MapCellBridgeNotes` as usual. A Notes-only host can register
`AddAntiforgery()` and map Notes with this store. The default mapping without
a store serves the Notes page and file API with no discussion endpoint.

| Method | Path | Purpose |
| --- | --- | --- |
| GET | `/api/notes/{id}` | Read current text, revision, lifecycle and edit capability |
| POST | `/api/notes/{id}` | Save UTF-8 note text against the supplied revision and lifecycle |
| POST | `/api/notes/{id}/draft-key` | Issue or reopen a browser draft key for an authorized writer |
| GET | `/api/notes/{id}/versions?offset=0` | List a page of saved revisions |
| GET | `/api/notes/{id}/versions/{revision}` | Read a saved revision |
| POST | `/api/notes/{id}/versions/{revision}/restore` | Save a historical revision's text against the current revision and lifecycle |
| POST | `/api/notes/{id}/discussions` | Read or change threads and inbox entries when the host configures a store |

Save and restore take JSON with `revision` and `lifecycleGeneration`
as decimal strings and `operationId` as a 32-digit hexadecimal GUID. A save
also takes `text`. Send the current note's `csrfToken` in the
`X-CellBridge-CSRF` header. Keep the operation ID if retrying the same
request after a lost response. An outdated revision or lifecycle returns
HTTP 409.

Editable current note responses include `draftScope`. Draft key requests
send that scope, the current `X-CellBridge-CSRF` header and the sealed envelope
when opening an existing checkpoint. The response includes the current
saved revision as `version`.

When discussions are enabled, the current note response includes
`discussionVersion` and issues `csrfToken` to readers as well as writers.
Successful saves and restores return the saved `discussionVersion`. To start
a thread, send `action: "create"`, the discussion snapshot `version`, the
note's `discussionVersion` as `documentVersion`, `text`, and an `anchor` with
one-based `line` and optional inclusive `endLine`. Use the same
`X-CellBridge-CSRF` header for discussion requests. Thread and inbox actions
require current document access. Only users with file write access can save
or restore the note.
