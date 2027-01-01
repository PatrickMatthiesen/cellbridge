# Demo document library

The Razor Pages library lets you create, browse, download and open Office files
stored by CellBridge. `src/CellBridge.WebDemo` serves Razor Pages and protocol
endpoints in one process, available as Aspire's `webdemo` resource at `/library`.

## Run

From the repository root:

```sh
aspire start --isolated --apphost src/CellBridge.AppHost/CellBridge.AppHost.csproj --non-interactive
aspire wait webdemo --apphost src/CellBridge.AppHost/CellBridge.AppHost.csproj --non-interactive
aspire describe --apphost src/CellBridge.AppHost/CellBridge.AppHost.csproj --non-interactive
```

[Provision an account](authentication.md#first-setup), open
the HTTPS endpoint shown for `webdemo`, followed by `/library`, and sign in.
The library shows files you can read, with their size, saved version, modification time and active sessions.
Search filters by filename across the library. Each page shows up to 24
files. Use **Next page** to continue or **First page** to restart the search.
Each page continues after the last file shown. Restart the search to see new
files that sort earlier. Page links are specific to your account and search
and expire after one hour.

For Markdown and plain-text notes, [Find notes](find-notes.md) also searches
the saved text, filters by tag and lists backlinks.

## Recover a saved file

Choose **Saved history** on a file to see up to 25 retained revisions per page.
Use **Older revisions** for the next page. If the file changes while paging,
return to the first page. Download an older revision to inspect it separately.
Opening the history page leaves the live file unchanged.

For OneNote, open the history of the section's `.one` file. **Check download**
tests whether CellBridge can export that revision. If a save was still arriving
or the export is unsupported, check the next older revision. Open a complete
copy separately in OneNote. The `.onetoc2` file contains the index. OneNote's
own **Page Versions** command depends on version links within a section.
When a section contains linked prior pages, the online section can still
sync while the standalone download returns 422. For a copy of the current
section, use [**File** > **Export** in OneNote for Windows](https://support.microsoft.com/en-us/onenote/send-onenote-notes-in-email).
See the
[section history limits](onenote-online.md#section-history-and-page-versions).

## Follow saved activity

On an enabled host, choose **Follow activity** on a file and then **Follow**.
Open **Following** from the library to see your followed files and how many have
unread saves. Each file shows how many revisions were saved after your last read
position, including your own saves. Following starts at the current saved
revision. **Mark as read** advances through the revision shown on that page.
A save that arrives after the page read remains unread. **Unfollow** removes
the file and read position from your list.

The page supports Markdown and plain-text notes, Office files recognized by the
library, and OneNote `.one` sections. Follow each OneNote section you want to
track. The notebook index does not aggregate section activity. Reading or opening
a file leaves its read position alone. The page shows committed saved revisions,
including restores, and refreshes on request. Drafts, live edits and push
notifications are outside this feature.

To opt in on a single WebDemo instance, set these values in the WebDemo
configuration:

- `DocumentFollows:Enabled` to `true`.
- `DocumentFollows:Root` to a persistent local directory outside the web root.
  Give only the service account access. On Windows, configure the directory ACL
  for that account.
- `DocumentFollows:Scope` to a stable identifier unique to this deployment and
  document store. Use a new scope when replacing the document store.

Preserve the directory and the host's [Data Protection keys](authentication.md#protect-authentication-keys)
across restarts. An in-memory document store still loses its files when the host
restarts. The follow directory contains protected per-account files with up to 32
resource IDs, lifecycle generations and read positions each. Names and activity
are looked up on the Following page under current read permissions. Deleted,
replaced and inaccessible resources are omitted from the page and its counts.
The host can reclaim their slots when adding a follow at the limit. The setting
is off by default and the file store supports a single WebDemo instance.

## Create and edit a document

Choose **New document**, select Word, Excel or PowerPoint and enter a filename.
CellBridge shows the new file on its own, even if other filenames contain the same text.
Choose **Clear** to see all files again. Duplicate names are rejected.
The `POST /api/documents` response includes the created file's resource ID,
so API clients can open the editor directly.

Use the Office open button to open the server URL in the matching desktop app.
Edit and save normally. The download button retrieves the latest stored file.

**Copy link / access** opens a read-only page with the document URL. Copying it
does not grant access. The owner can also see the existing recipients and their
roles when the host supplies a trusted recipient resolver.

Owners can choose **Delete**, review the confirmation page, and confirm deletion.
The server checks current write permission and rejects deletion while an editor
or lock is active. Deletion removes the document from the library and retains its
stored history and tombstone. The library does not currently provide an undo or
restore-deleted-document control.

Office must be installed on the client computer and trust the server's HTTPS
endpoint. Word may require approval of its forms-sign-in host; see
[Office sign-in](authentication.md#desktop-validation).
[Client coverage](interoperability.md#client-coverage) lists tested scenarios.

## Create and open a OneNote notebook

OneNote notebook creation and launch are experimental and disabled by default.
For the development AppHost, set `Parameters__EnableOneNoteDiscovery=true`
in the environment before starting Aspire. For a directly configured WebDemo
host, set `Protocol:EnableOneNoteDiscovery` to `true`. The launch link uses the
configured `Authentication:PublicOrigin` and the application's path base. The
Aspire AppHost uses its allocated HTTPS endpoint unless you set
`Parameters__PublicOrigin` to an HTTPS origin reachable by desktop OneNote.

Sign in with an account that can create documents. Choose **New OneNote
notebook**, enter a new notebook folder name and a first section name without
`.one`, then choose **Create notebook**. The library shows the new notebook.
Choose **Open in OneNote** and sign in to the host from desktop OneNote if
prompted. For a browser note, choose **New document** and select Markdown or
plain text.

The demo creates `Open Notebook.onetoc2` and the named `.one` section under
`/shared/<notebook name>/`. Each file starts with the creator as owner and has
separate access permissions. Grant access to both files to share the notebook.
A notebook folder name already in use is rejected. If creation stops after the
index is committed, refresh the library to see what was stored. An index with
no readable synchronized section has no launch button. The owner can remove
an incomplete index using the file's **Delete** action. Standalone uploads
keep their ordinary download links. For a synchronized section, the file
card shows the stored size and links to **Saved history** to check available
downloads.

The index owner can add more sections in desktop OneNote when the host uses
stored grants and the account can create documents. Grant access to each new
section separately. In OneNote, choose **File** > **Info** > **View Sync Status**
to check that the notebook is up to date. If an initial sync fails, keep the
notebook open and preserve a local copy of any unsynced edits before retrying.
If you paste the HTTPS notebook folder into the desktop **Open Notebook**
dialog, choose **Open Notebook.onetoc2** when OneNote lists the folder contents.
Use the [Microsoft Entra setup](authentication.md#microsoft-entra-sign-in)
for native OAuth. Keep the public host and port stable between runs so OneNote
can reopen the same location.
See [native notebook support](onenote-online.md#tested-scope).

## Build and install the document CLI

Pack the `CellBridge.Cli` .NET tool and install its `cellbridge` command in a
local directory. Run these commands from the repository root.

```sh
dotnet pack tools/CellBridge.Cli -o artifacts/cli-packages
dotnet tool install CellBridge.Cli --prerelease --source "$PWD/artifacts/cli-packages" --tool-path artifacts/cli-tools
./artifacts/cli-tools/cellbridge --help
```

The examples below assume `cellbridge` is on your `PATH`. The tool runs on
Windows and Linux. On Windows, the same package includes
[personal OneDrive sign-in](#sign-in-to-personal-onedrive-on-windows) through
Windows Web Account Manager.

## Edit an Excel workbook with the CLI

Copy the workbook URL from **Copy link / access**. Set `CELLBRIDGE_LOGIN` and
`CELLBRIDGE_PASSWORD` for a WebDemo account or set `CELLBRIDGE_BEARER_TOKEN`
for a host that accepts bearer authentication. Give the account write access
before attempting a save. Start the interactive client and use `sheets` to find
the sheet ID.

```sh
cellbridge interactive "$WORKBOOK_URL"
```

For a desktop Excel capture, use a disposable workbook and distinct accounts
for desktop Excel and the CLI. Start the capture, open the workbook in
desktop Excel, then save one cell with the CLI. Enable server capture
with `Protocol:CaptureDirectory` to record the CLI request alongside
Excel's traffic when using Windows process-local capture. In this example the
sheet ID is `1` and the new value in `B2` is the number `42`. Start with a
different value in `B2` so the CLI sends a `PutChanges` request.

```sh
cellbridge --backend office save "$WORKBOOK_URL" 1 B2 42
```

Before reopening, record whether Excel shows the new value, prompts to reload,
or reports repair. Save a disjoint edit from desktop Excel and reopen the
workbook to check that both values survived. Close Excel and let the RTC
connection close before stopping and validating the capture.
Confirm the CLI sent `PutChanges` and record any channel 3 notifications
and their `FullSaveId` or `SavRev` fields. Record if no matching notification
appeared. [Capture workflow](capture-kit.md)

CLI and MCP saves publish the edited workbook. The server sends an
[RTC hint](interoperability.md#file-publication-notifications) to connected
Office clients even when the writer has no RTC connection. For an open Excel
session with a matching native revision pointer, the host can also publish
[cell edits through OCS](office-protocol-profiles.md#excel-cell-edits-from-other-writers).
To check consecutive saves, start with a workbook edited and saved by desktop
Excel. Keep the same Excel window open and change the cell twice.

If Excel shows **Refresh Recommended**, reopen
to load the committed workbook before making more edits. If Excel already has
unsaved edits, keep its unmerged copy before closing the merge conflict pane.

Excel can report `Workbook.Saved = true` before all the requests for an edit
finish. A peer can publish a replacement between two of those requests. If
the second request returns `CoherencyFailure`, Excel can show **Merge Conflict**
after `Save` returns. Check the edited cells in a fresh server download. A new
ETag alone can reflect the peer's edit. Reopen the current workbook and reapply
any missing changes from the unmerged copy.

Two captured native Excel `PutChanges` requests had two revision roots in
the file partition. Root `2:84defab9-aaa3-4a0d-a3a8-520c77ac7073` carried the
saved workbook. Root `1:6385c870-7f8d-428c-9445-de467fcdaebf` carried a
separate ZIP with an empty `xl/workbook.xml`. Its workbook relationship
pointed to `xl/revisionEx/revIndex.xml`, which referenced `revStream1.xml`.
For each captured cell edit, the stream contained a forward record and an
undo record with the same revision number and worksheet UID. The saved
workbook's `revIDLastSave` and `uidLastSave` agreed with the index's saved
revision number and the stream's revision UID in the first capture.

The package writer emits only the saved workbook root. MS-FSSHTTPD defines
the primary content root and leaves other streams to the client.
[MS-FSSHTTPD Cell Properties](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttpd/62ba389e-e8f4-4a03-b00b-42d75bec605c)

The captures do not establish how to advance the second file root or map
a channel 3 `FullSaveId` to a revision UID. The server supplies a separate
OCS dictionary for supported edits. The package writer still omits Excel's
runtime pointer as required by MS-XLSX.
[MS-XLSX revision pointer definition](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5082e3cf-b020-4599-b656-3b4207f0470d)

## Run protocol simulations and watch a session

`simulate` runs the coauthor or conflict scenario directly over the Office
protocol. Use a disposable workbook. The scenarios save changes and use
numbered credentials such as `CELLBRIDGE_LOGIN_1` and `CELLBRIDGE_PASSWORD_1`.
Use `diagnostics watch` to observe a separate session. Pass `--editor` to
join it as an editor.

```sh
cellbridge simulate "$WORKBOOK_URL" coauthor 2 1
cellbridge simulate "$WORKBOOK_URL" conflict 1 B2
cellbridge diagnostics watch "$WORKBOOK_URL"
```

These commands and the existing Office editing commands default to the
Office backend. You can also select it with `--backend office`.

## Test the CLI against SharePoint

Use a disposable `.xlsx` file and its direct document URL. The test account
needs read access for the first open and edit access for the save. Live
CLI compatibility with SharePoint Server and SharePoint Online still
needs verification.

For a SharePoint Server farm that uses Integrated Windows Authentication,
run the CLI on a machine that can reach the farm while signed in as the
test user. Use PowerShell to set the environment variables and start the client.

```powershell
$env:CELLBRIDGE_SHAREPOINT = '1'
$env:CELLBRIDGE_USE_DEFAULT_CREDENTIALS = '1'
cellbridge interactive $env:WORKBOOK_URL
```

Set `WORKBOOK_URL` to the direct document URL first. If you know the web's
CellStorage URL, set `CELLBRIDGE_CELLSTORAGE_ENDPOINT` to that full URL on the
same origin. The reference farm accepted `/_vti_bin/cellstorage.svc/CellStorageService`.
Leave the WebDemo login variables unset.

For SharePoint Online, use an approved Microsoft Entra application and sign in
as the test user. Supply a short-lived access token for the tenant's SharePoint
resource through `CELLBRIDGE_BEARER_TOKEN` with `CELLBRIDGE_SHAREPOINT=1`. Leave
`CELLBRIDGE_USE_DEFAULT_CREDENTIALS` unset. A successful authenticated request
to the site's `/_api/web` verifies SharePoint REST access. The CellStorage
POST separately tests whether that endpoint accepts the token.
[SharePoint REST authentication](https://learn.microsoft.com/en-us/sharepoint/dev/sp-add-ins/get-to-know-the-sharepoint-rest-service)

1. Run `sheets` and `read <sheet-id> B2` in the interactive session. Record
   the original value and the observed endpoint, HTTP status, and SOAP error
   code if the open fails.
2. Run `set <sheet-id> B2 42` with a value that differs from the original, then
   run `quit`. Download the file independently through SharePoint and verify
   the saved value.
3. Open a fresh CLI session and check the same cell. Test two users and
   lock renewal after the single-user save and reopen pass.

## Edit Word and PowerPoint files with the CLI

Copy the document URL from **Copy link / access** and use the same login or
bearer environment variables as for Excel. The account needs write access to
save. Each command opens a session that joins Coauth on its first write by
default. Pass `--editor` to join when the session opens.

```sh
cellbridge word "$DOCUMENT_URL"
cellbridge powerpoint "$PRESENTATION_URL"
```

In Word, use `summary`, `headings` and `read [start-index [max-paragraphs]]`
to inspect direct main-body paragraphs. For example, `append "Review draft"`
adds a paragraph. `replace`, `insert-before`, `insert-after`, `delete` and
`comment` take a zero-based paragraph index or `index:paragraph-id` from the
read results. Text arguments are JSON strings. For example,
`comment 0 ["Check this claim","Reviewer"]` anchors a comment to the first
paragraph. When the main body changes, edit targets and paragraphs bordering
an insertion point need matching IDs that are unique in both revisions.
Appending needs no paragraph ID.

In PowerPoint, use `slides` and `read <slide-id>` to find slide and shape IDs.
Use `set-text <slide-id> <shape-id> <json-text>` to replace text in an editable
shape and `set-notes <slide-id> <json-text>` to replace speaker notes.
If the target contains a soft line break, these tools reject changes to
its text.
`add-slide [layout-source-slide-id]` appends a blank slide using an existing
layout. `delete-slide <slide-id>` removes a slide.

Both modes have `help`, `editors`, `revision`, `sync` and
`diff <before> <after> [max-changes]`. Edits use the current local revision by
default. Use `mark <name>` to save a revision and `base @name` to keep using
it as the base across edits and syncs. Use `base current` to restore the
default. Changed targets and ambiguous matches can return `Conflict`.
Use `--script <file>` for a command file or `--script -` for standard input.
Scripts expect `Success` for each edit unless `expect <status> <edit-or-retry>`
specifies another status.

## Execute typed Excel and PowerPoint commands

Use `excel execute` or `powerpoint execute` with `--backend office` or
`--backend native`. The CLI reads one JSON command from standard input and
writes one JSON result to standard output. Close standard input after the
command. The `operation` field uses a string such as `listSheets` or
`listSlides`.

Office uses the direct document URL and the Office session credentials.
Native uses the WebDemo login and password. Pass the HTTPS browser editor URL
or pass the document GUID with `--server <origin>`. Use `--prefix` when the
host maps the editor routes under a separate route group. Set
`CELLBRIDGE_PATH_BASE` if the application has a path base. Use
`CELLBRIDGE_PASSWORD` for cookie sign-in because the command uses standard input.

```sh
printf '%s\n' '{"operation":"listSheets"}' |
  cellbridge --backend office excel execute "$WORKBOOK_URL" --json
printf '%s\n' '{"operation":"listSlides"}' |
  cellbridge --backend native powerpoint execute "$PRESENTATION_ID" --server "$SERVER_ORIGIN" --json
```

Use the returned sheet, slide and shape IDs when addressing part of a document.
Excel supports `listSheets`, `readRange`, `setCells`, `clearRange` and
`addSheet`. Use the `sheets` array with `setCells` to submit edits across
worksheets as one batch. PowerPoint supports `listSlides`, `readSlide`,
`setShapeText`, `setSlideNotes`, `addSlide` and `deleteSlide`. Run
`excel execute --help` or `powerpoint execute --help` for command examples.

Writes require the exact `version` returned by a read on the same backend
and document. For example, use the Office workbook version from
`listSheets` and the target sheet ID to set `B2` to the number 42.

```sh
jq -nc --arg version "$VERSION" --argjson sheetId "$SHEET_ID" \
  '{operation:"setCells",version:$version,sheets:[{sheetId:$sheetId,edits:[{address:"B2",value:{type:"number",rawValue:"42"}}]}]}' |
  cellbridge --backend office excel execute "$WORKBOOK_URL" --json
```

The exit code is 0 for success, 2 for invalid input, 130 for cancellation
and 1 for other failures. Diagnostics go to standard error. Read the
document again after `conflict` or `baseRevisionUnavailable`. If the result
was `outcomeUnknown`, `acknowledgedButUnverified` or `contentMismatch`,
check whether the write took effect before submitting a new command.

SDK callers can sign in once with `NativeDocumentClient.SignInAsync` and
bind a document with `ForWordReview`, `ForWorkbook` or `ForPresentation`.
Each accepts a resource GUID or an editor URL on the configured origin and
route. The bound sessions share the client's cookies. Finish pending operations
before signing in again. Dispose the client when finished.

Use HTTPS except for loopback development. The client owns its HTTP handler.
The default handler recycles pooled connections after five minutes. A custom
handler must preserve cookies and disable automatic redirects and retries.

## Review tracked Word changes

Select a backend for `word revisions`. Office uses the direct document URL and
the Office session credentials. Native uses a document GUID, an explicit HTTPS
server and WebDemo login credentials. Set `--prefix` if the host mounts its
editor routes at a separate path.

```sh
cellbridge --backend office word revisions list "$DOCUMENT_URL" --json
cellbridge --backend native word revisions list "$DOCUMENT_ID" --server "$SERVER_ORIGIN" --json
```

`accept` and `reject` require `--version`, `--source` and `--id` from a list
result for the same document and backend. List again after a conflict or an
unknown outcome. Changes require a server that supports conditional review.

For example, after selecting one insertion in the native list, use its
`source` and `id` and the response's `version`. The source counts tables as
well as paragraphs. Accepting an inserted break keeps it. Rejecting that
break joins the paragraphs.

```sh
cellbridge --backend native word revisions accept "$DOCUMENT_ID" \
  --server "$SERVER_ORIGIN" --version "$VERSION" --source "$SOURCE" --id "$CHANGE_ID" --json
```

For review commands, read the JSON result on standard output and diagnostics
on standard error. Exit code 0 means success, 2 means invalid arguments and
130 means cancellation. Other failures return 1. If the result reports
`outcomeUnknown`, `acknowledgedButUnverified` or `contentMismatch`, reopen
the document and check whether the change is still pending before attempting
a new decision.

Each one-shot Office invocation opens a new protocol participant. For
repeated edits alongside a long-running desktop session, use a persistent
SDK session. A server can count departed participants toward its session
limit until the last coauthor leaves.

## Sign in to personal OneDrive on Windows

Use the direct document URL at `https://d.docs.live.net` with `--wam`.
This option requires Windows 10 version 2004 or later. Windows Web Account
Manager must be able to sign in silently with your
personal Microsoft account. The CLI selects SharePoint transport
automatically and keeps the sign-in ticket in memory for the session.

```powershell
'summary', 'quit' | cellbridge word $env:DOCUMENT_URL --wam --script -
```

Set `DOCUMENT_URL` to the direct Word document URL before running the example.
`--wam` also works with `powerpoint`, `diagnostics watch`, `interactive` and `save`.
Leave login, password, password stdin, default credentials, bearer token and
manual WLID ticket settings unset. Use numbered credentials for scenarios or
`--account`. WAM supports personal OneDrive on the default HTTPS port.
The CLI reports an error if Windows requires interaction. It acquires
one ticket per run. Start a new run if the ticket expires.

## Import existing files

After provisioning an owner, supply the admin command with the same database
connection and `Storage` configuration as the web host:

```sh
dotnet run --project tools/CellBridge.Admin -- import-directory \
  --directory /absolute/path/to/documents --owner local:operator
```

Top-level files become `/shared/<filename>`. Subdirectories and Office
`~$` lock files are skipped. Imports create missing files only, preserving
existing saved content and ownership.

For a restartable import, add `--resume-directory /private/import-checkpoints`.
Choose a private persistent directory separate from the documents, then run
the same command after an interruption. The command hashes files at existing
paths only if the resume directory contains `.part` or `.blocks` files at
startup, so it can clean up matching imports. The service rechecks the saved
blocks locally and transfers only the missing suffix. See
[large Office packages and storage limits](storage-providers.md#stream-large-office-packages).

Saves update CellBridge storage and leave the import directory unchanged.
Aspire uses persistent PostgreSQL storage. An explicitly configured in-memory
provider loses documents and edits on restart.

## Connect another computer

Set Aspire's `Parameters__PublicOrigin` to the HTTPS origin reachable by the
browser and Office. Local runs use the allocated HTTPS endpoint; another
computer needs a hostname that resolves to the server and a trusted certificate.
See [Tailscale setup](automated-testing.md#connect-the-windows-laptop-through-tailscale).

For a reverse proxy that needs a stable local upstream, set
`Parameters:WebDemoHttpPort` in the AppHost's ignored `apphost.settings.json`.
This fixes Aspire's HTTP proxy port while the application's target port remains
managed by Aspire. Keep the relay or reverse proxy pointed at this proxy port,
not the application's target port. Start without `--isolated` for this setup,
because isolation randomizes ports. Set `Parameters:PublicOrigin` to the trusted
external HTTPS origin; the local HTTP hop does not change that public origin.

## API and document identity

The page uses the document service in process. HTTP consumers can call
`GET /api/documents` and create documents with
`POST /api/documents` using JSON such as
`{ "name": "My test", "type": "docx" }`. The other types are `xlsx` and
`pptx`. Creation returns 201, invalid input returns 400 and duplicate names
return 409. Requests use the signed-in caller's cookies and antiforgery token.

`MapCellBridgeDocumentDeletion()` maps authenticated
`DELETE /api/documents/{resourceId}` for reusable hosts. Its JSON body requires
`expectedLifecycleGeneration` and `expectedStateVersion` from the document's
current metadata. Cookie-authenticated callers must send the host's antiforgery
header and paired cookie. Only the current owner with write access can delete;
stale state, active editors, locks, or pending deliveries return 409. Deletion
returns 204, and unavailable or unauthorized documents return 404. This endpoint
does not implement a native Office Delete command.

A supplied protocol ResourceID takes precedence over the URL. Unknown IDs fail;
lookup never creates a document or redirects an obsolete ID to another file.
The in-memory provider loses documents when the process stops. After a restart,
create a new document; it receives a new resource ID.
GET and HEAD return content and headers from one saved revision.

## Test the demo

With Aspire stopped:

```sh
dotnet test tests/CellBridge.WebDemo.Tests
```

The [integration fixtures](automated-testing.md) also exercise catalog and
session requests against real PostgreSQL hosts.
