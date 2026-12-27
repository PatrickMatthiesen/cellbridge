# Browser editor draft recovery

Open **Draft recovery** in the live Word, Excel, PowerPoint or Notes editor and select **Keep recovery drafts from this tab**. Turn it on while signed in and connected. The editor keeps encrypted checkpoints in this browser as you work, including during a connection interruption. Each tab needs its own opt-in. Turn it off to remove the checkpoint from that tab.

After a reload, crash, or sign-in expiry, sign in with the same account and reopen the same editable file on the same host in the same browser profile. Open **Draft recovery**, choose a dated checkpoint, and select **Review draft**. In Word, Excel and PowerPoint, **Recover and save** uses the normal editor save and requires the original saved revision and a clean editor. If a newer revision exists, **Export as text** lets you copy the edits back manually.

In Notes, **Recover to editor** loads the draft into a clean editor and keeps it unsaved until you select **Save now**. If the saved note has changed, **Review saved changes** offers a three-way comparison when the original revision is still available. You can export the draft if you cannot recover it.

**Discard draft** removes the selected checkpoint. The text export is a plain file and can include sensitive content.

## Supported edits

- Word saves changed body paragraphs, including paragraph insertion or removal and supported run formatting.
- Excel saves pending cell values, formulas, and supported cell formatting. It includes an open cell edit once the input has reached the editor model.
- PowerPoint saves edits to existing shape paragraphs and their supported formatting.
- Notes saves the edited text of the current Markdown or plain-text note.

Separate authoring forms, review drafts, Word table and object edits, Excel dimensions and workbook structure, and PowerPoint notes, table cells, and newly materialized shapes use the editor's existing in-tab workflows. Text exports include edit descriptions and their text or values in plain text.

## Access and retention

The browser stores the encrypted checkpoint and its sealed key in IndexedDB. Sign-in credentials, antiforgery tokens, and save history proofs are kept out of the checkpoint. Opening a draft requires current read and write access. The server checks the account, host, editor path, resource, and document lifecycle before it releases the key. Historical views have no recovery controls. The normal save endpoint checks document access and the exact revision again when committing a recovered draft.

Keys expire 24 hours after opt-in. The browser removes expired ciphertext the next time it checks draft storage. Checkpoints are limited to 256 KiB of serialized draft data each and 12 per browser origin. A confirmed save removes its checkpoint or updates it with edits still outstanding. Separate tabs keep separate checkpoints. A stale, rejected, or unconfirmed save leaves the checkpoint available for review while access and expiry permit.

Draft recovery requires a secure browser context with Web Crypto and IndexedDB. Hosts with several server instances need their normal shared ASP.NET Core Data Protection key ring. If browser storage is blocked, cleared, full, or interrupted before a checkpoint finishes, the most recent edits may only exist in the open tab. Drafts stay in the browser profile that captured them.
