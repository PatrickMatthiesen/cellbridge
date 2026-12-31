# CellBridge

![CellBridge logo](https://raw.githubusercontent.com/PatrickMatthiesen/cellbridge/main/src/CellBridge.WebDemo/wwwroot/images/cellbridge-logo.png)

CellBridge implements MS-FSSHTTP and MS-FSSHTTPB for ASP.NET Core hosts on .NET 11.
It is experimental software. The packages contain the protocol
libraries, reusable host and storage providers. API and storage compatibility
may change before a stable release.

Install `CellBridge`, `CellBridge.AspNetCore` and a storage provider. Core
contains SOAP/MTOM handling, document execution and storage contracts.
`CellBridge.AspNetCore` contains HTTP, login and dependency-registration code.
Providers depend on core, not the HTTP package. `CellBridge.FssHttpB` is a
standalone binary protocol package. PostgreSQL is the
sample host's default storage. `CellBridge.Storage.InMemory` loses its contents
when the process stops. Applications provide authentication and
document permissions. `AddCellBridgeIdentityLogin<TUser>` reuses existing Identity
accounts and cookies, with packaged browser pages, authenticator codes
and recovery codes. `AddCellBridgeCookieLogin` sets up a cookie and connects custom account systems
through `ICellBridgeLoginAuthenticator`. Use `AddCellBridgeLogin` when a host
already registers that cookie. These integrations supply CSRF protection. Custom HTML
is optional. Enable MS-OFBA separately with
`AddCellBridgeOfficeFormsAuthentication` for the same cookie scheme, using the
packaged pages or an existing complete login flow. OAuth-to-MS-OFBA fallback is
a separate opt-in and defaults to disabled. WebDemo explicitly enables forms
authentication for testing; its configuration is not the library default.
Native Office Entra authentication is included in `CellBridge.AspNetCore`.
Enable it in the `AddCellBridge` hosting callback with `Authentication`,
`UseIdentity<TUser>` (or a custom `ICellBridgeExternalIdentityMapper`) and
`UseEntra`. `MapCellBridge()` maps the enabled native exchange automatically.
Hosts explicitly configure the selected cookie, provision and link accounts,
and choose browser sign-in providers. Fixed-tenant native authentication needs
no client secret. Opt into `DiscoverAccountTypes` with a credential for the
read-only Microsoft Graph registration lookup to follow Azure's supported
account types without code changes or restarts. Expired discovery failures
return 503; account links and document permissions still apply. This server
policy support does not enable direct personal-account sign-in. Direct personal
Microsoft accounts are currently unsupported in CellBridge's native Office
integration.
The sample account database is not packaged.

`CellBridge.Client` opens stateful document sessions over MS-FSSHTTP and
MS-FSSHTTPB. Pass a caller-owned `HttpClient` with automatic redirects disabled
and the host's public origin to `HttpCellBridgeTransport`. Use HTTPS except for
loopback development. For bearer authentication, the constructor and
`ForSharePoint` accept a `bearerTokenProvider` that returns a raw token for
each request, including real-time negotiation and WebSocket upgrade.
Use `InProcessCellBridgeTransport` with a
`CellBridgeRequestProcessor` and a host-resolved actor. Reader sessions can
sync document snapshots. Writer sessions can submit a package against the
revision they read. Read `CellBridgeDocumentSession.Revision` for the local
revision. Use `SyncRevisionAsync()` to pull changes and return the new revision
without copying the package. `GetSnapshot()` and `SyncAsync()` return detached
packages for callers that need the bytes.

Check the result before sending another edit. The raw session reports
`Committed` and typed edits report `Success` when verification succeeds.
A confirmed `Conflict` means the server rejected the proposal.

If a response was lost and the original proposal is still pending,
keep the same session and retry that proposal. The raw `TryCommitAsync()`
returns `OutcomeUnknown` with `HasPendingCommit` set to true.
Call it again with the original revision and package. For typed edits,
use `RetryPendingCommitAsync()` for a pending
package edit or `RetryPendingOperationAsync()` for an Excel or PowerPoint
operation. If a retry reports HTTP 401 or 403, restore the original user's
access first. Submitting a new edit can duplicate a change that the server
already accepted.

Three results require special care to avoid duplicate edits.

- `OutcomeUnknown` means the original upload may have succeeded. Check for
  a pending proposal. A retry can conflict after the first response was lost.
- `AcknowledgedButUnverified` means the server acknowledged the upload but
  the client could not verify persistence.
- `ContentMismatch` means a full readback after acknowledgement returned
  different content. Another writer may already have changed the file.

If no proposal is pending, read `Detail`, call `SyncAsync()` and check
whether the edit is already present before submitting it again.

For Word, a full query can verify a change from ZIP writer version 2.0 to
4.5 on `word/document.xml` when every other byte matches. After a successful
save, `GetSnapshot()` returns the verified bytes.

If a binary stream header fails to parse during a query, report
`CellBridgeQueryException.Context`. It identifies the query stage, partition,
page index, reader buffer length and position without including the file URL
or contents. The inner exception retains the parser call stack.

`ExcelWorkbookSession` reads and edits supported `.xlsx` and `.xlsm` cells
and reports conflicts when edits overlap. The Word and PowerPoint clients
can also edit supported content in existing `.docm` and `.pptm` files.
CellBridge preserves the original VBA without running it. Check the
[desktop save limits and read-only formats](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/macro-enabled-office.md)
before accepting uploads.

Hosts can enable [browser notes](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/browser-notes.md)
for UTF-8 Markdown and plain text. The editor uses conditional saves and
supports history, conflict resolution and refresh through a
[document change feed](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/document-changes.md).

Desktop [OneNote notebooks](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/onenote-online.md)
use a separate experimental protocol implementation. Enable notebook
discovery and provision the index and sections with the online APIs. Storing
an uploaded `.one` file as an ordinary file preserves its bytes but does
not make it a synchronized section.

`WordDocumentSession` reads and edits direct main-body paragraphs and adds
paragraph comments in `.docx` files. `PowerPointPresentationSession` reads
slides and edits shape text, speaker notes and the slide list in `.pptx` files.
Both wrap a caller-owned `CellBridgeDocumentSession`, compare retained revisions
and require the base revision for each edit. They rewrite affected Open XML
package parts through the raw ZIP layer and report conflicts when changes
overlap or a target cannot be matched safely. Parsed Word and PowerPoint
models share the session's retention budget with revision history and
pending edits. If a model would exceed the remaining allowance, subsequent
reads parse it again.

`CellBridge.Editors.AspNetCore` is an optional browser editor package for an
existing authenticated CellBridge app. The app supplies authentication,
`CellBridgeDocumentService` and document permissions. The package embeds its
HTML, JavaScript and CSS and runs without Razor or WebDemo.

```csharp
using CellBridge.Editors.AspNetCore;

// Before building the app.
services.AddCellBridgeEditors();

// After building the app.
app.MapGroup("/edit").MapCellBridgeEditors(options => options.LibraryPath = "/files");
```

Link to `/edit/word/{id}`, `/edit/workbooks/{id}` or `/edit/slides/{id}` with
the document's resource GUID. `EnableWord`, `EnableWorkbook` and `EnableSlides`
default to `true`. Set a switch to `false` to omit that editor. Include the
app's path base in links. The package includes it in generated URLs and the
`LibraryPath` fallback for Back. Pass a URL-encoded local `returnUrl` query
value to choose a Back destination. Include the path base in that value too.

Press Alt+Q, Alt+/ or Ctrl+Shift+P to search for commands and jump to
headings, worksheets, named ranges or slides. The Office shortcut scheme
uses Ctrl+K for links. Select **Modern** in the search footer for Ctrl+K
to search and Ctrl+Shift+K to edit links. On macOS, use Command instead of
Ctrl. The browser remembers the scheme across editors.

Press Alt+F10 to reach the ribbon. Select a table, chart, shape or picture
to show its tools. Use the arrow at the bottom right of the ribbon to
choose **Classic Ribbon** or **Single-Line Ribbon**. Narrow screens use
one row automatically. Swipe or use the arrows to reach more commands.
Choose **System**, **Light** or **Dark** in **View**. The browser saves
these preferences per account. In Word's dark theme, **Switch Background**
changes only the on-screen page.

In Word and Slides, choose a table size on the grid or enter exact row
and column counts, then choose **Insert**.
Double-click a supported divider to fit the row or column to its contents.
Use **File** > **Download a copy** to save and download the current file. Undo and
Redo for structural edits use retained revisions in the current tab.
Restoring an earlier state writes a new revision. Word keeps up to eight
local editor snapshots in each direction and drops older ones sooner for
large documents. Reloads and concurrent changes can end the tab's history.

Word and Slides accept PNG and JPEG uploads up to 1.4 MiB each. Saved
pictures load through the document API's `/images/{digest}` route, including
under `/versions/{revision}` in a historical preview. Keep the same authentication
and path base on these routes. The host checks access even when the browser
can reuse cached bytes.

**File** > **Version history** lists the saved revisions retained by the document
store, including saves made outside this tab. Choose a revision to open
a read-only preview and download that version. Editors with write access
can confirm **Restore this version** to add it as a new revision. If the
current file changed, reload the history before deciding whether to restore.

- **Word.** Choose **File** > **Export as HTML** to download the document
  body as a web page. Export embeds each picture and stops if a picture
  fails to load or loading takes longer than 30 seconds. For PDF output,
  choose **Save as PDF via Print** and select the PDF destination in your
  browser's print dialog.
  In **Editing** mode, apply text highlighting from the palette or
  choose **No color**. Set paragraph line spacing to 1, 1.15, 1.5 or 2,
  or choose **Use style spacing**. Open **Paragraph settings** to adjust
  indents, spacing and exact or minimum line heights. Use **Page setup**
  to edit dimensions, margins, one to three equal columns, a different
  first page and footer numbering.
  Double-click a supported header or footer to edit it above or below the
  dashed guide. Press Enter to save or Escape to cancel.
  Edit a linked heading in place. Matching contents labels follow it on save.
  Use the table of contents button to insert or update links and browser
  page numbers from heading styles. Open its options to reorder or customize
  entries. Use **Edit style** to change a paragraph style throughout the file.
  Set **Outline level** on a custom style to include its paragraphs as headings.
  Use the link shortcut on selected text to insert a web link. Place the cursor
  in an editable paragraph to insert a table or picture there. You can
  paste a PNG or JPEG or drop it onto text. Use **Insert footnote or endnote**
  to add a native note. Select its number to edit it in place.
  **Find and replace** supports case-sensitive search and regular expressions
  within a paragraph. Regex search requires Blob workers. Select text in a
  supported table cell to apply character formatting. Drag a picture's
  corner to resize it. **Table layout** also controls alignment, cell padding,
  repeated header rows and whether a row can split across pages.
  Right-click a supported table cell or
  picture, or focus it and press Shift+F10, for object actions. Text editing
  keeps the browser's native context menu. General field editing still
  requires desktop Word.
- **Excel.** While writing a formula, click a cell or drag a range to insert
  a reference. Drag a row or column divider to resize it without leaving
  the cell, or double-click to fit the contents, including your draft.
  Open **fx** with Shift+F3 to look up a function or insert it.
  **Edit formula** returns to an invalid formula. Unrelated results stay
  visible while you fix it. Use **View** to freeze panes and toggle gridlines.
  Choose **Named ranges** beside the address box to define and edit workbook
  or worksheet names. Choose **Insert** > **Table** to preview a range
  and any duplicate header changes before creating a table.
  Use **Table tools** to rename a table, change banded
  rows or replace a calculated column with its verified values.
  Open **Validation options** and choose **Dropdown** on a simple worksheet to create a
  list of allowed values. Use **Data validation** to set number limits
  or edit list choices. **Filter view** can filter one column in the current
  tab or save value filters in the workbook on supported worksheet ranges.
  Choose **Page Layout** > **Print worksheet** or press Ctrl+P or Command+P
  to preview the worksheet or selection. Press
  Shift+F2 on a cell to add a note that saves in the workbook. Click
  the cell's red triangle to open the note.
  Set font, fill, alignment, wrapping and number format on editable cells.
  Choose **No fill** in the fill color menu to restore default gridlines
  without clearing the rest of the formatting.
  Choose a currency, edit a supported custom format or change decimal places
  and the thousands separator. **Cell format options** also adjusts indentation.
  The grid shows raw values for unsupported number formats.
  The file keeps formats and styles you leave alone. Use **Borders** to
  change individual edges and desktop Excel to edit patterned fills.
  Use **Manage conditional formatting rules** to edit or remove a rule.
  Press F2 on a supported chart to edit its title, legend, colors and data
  ranges. Right-click a cell, heading or supported chart, or focus it and
  press Shift+F10, for its actions. Text inputs keep
  the browser's native context menu. **Paste copied cells** carries supported
  formatting and adjusts relative references. **Paste values** and
  **Paste formatting** transfer one or the other. **Transpose** swaps rows
  and columns. Drag a row or column divider or double-click to fit
  the contents. If you have unsaved cell
  edits, the new size saves together with them.
- **Slides.** Open the arrow beside **New slide** for eight layouts. Use
  **Text box** to start typing or open **Shapes** to choose a shape.
  Choose **Draw** beside a text box or shape to place it by clicking or dragging.
  Use **Insert chart** to create a column, bar, line or pie chart with an
  embedded workbook. Enter values or paste a table with series names and
  category labels. Move or resize a supported chart with its handles. Choose
  **Duplicate slide** on **Home** or in the thumbnail menu. Open the
  menu with right-click or Shift+F10. Press Ctrl+D or Command+D with a
  thumbnail focused to duplicate its slide or with an object selected
  to duplicate the object. **Change slide layout** keeps populated fields.
  Drag a table by its border. Drag across cells to copy them or apply
  **Cell fill**. Choose **Table** > **Copy table** for the whole table.
  Adjust a rounded rectangle with its diamond handle.
  Use the ribbon to change shape fills, linear gradients,
  outlines and slide backgrounds. Use **Theme colors** to change the accent
  palette across supported presentations. In **Align objects**, distribute
  three or more selected objects evenly between the outer two.
  Flip a supported object from its context menu.
  Drag either endpoint of a straight line to change its direction.
  Edit line widths, dash patterns and arrowheads. Crop or
  replace a supported picture and change its alternative text. Use the
  link shortcut to attach a web link to a supported object. Double-click
  an editable section name to rename it. **Speaker notes** stores notes
  in the presentation. **Presenter view** shows notes, elapsed time and
  the next slide privately while a second window shows the current slide.
  Edit category labels, series names, values and
  series appearance in supported charts.
  Supported editable charts are copied with
  independent embedded workbooks. The browser blocks duplication for slides
  with unsupported charts, other embedded objects or comments.

  Apply bullets, numbering, bold, italic, underline, strikethrough,
  font, size from 1 to 400 pt, text color and
  alignment to the active paragraph or a supported table cell. Use text box
  settings for insets, wrapping and vertical alignment. The preview uses the
  first nonempty text run's formatting for mixed paragraphs. Saves keep run
  differences for properties you leave alone and preserve omitted content such
  as pictures. If a paragraph has several text colors,
  changing its alignment preserves the colors. Applying one color replaces
  them. After saving, Undo cannot restore the original colors or a font size
  above 400 pt that you replaced. Use desktop PowerPoint to edit individual
  runs or see the full layout.

Visible browser editors check the stored document version about every five
seconds. They refresh automatically after a save when there is no local draft
or pending editor action. If the editor is busy, the update waits. The checks
report saved versions only. Position updates contain no draft text.

**Also here** shows other browser users with read access to that document,
including readers. Set a display name on the authenticated CellBridge actor
to make that user visible. The list shows one entry per other account and
omits missing names and names that match the account's login or subject ID.
Choose a name to jump to the person's cursor or selection when both editors
can locate it in the same saved version. Desktop Office users do not join
browser presence.

The browser sends numeric positions for Word body text and table cells,
worksheet cells and ranges, and slide objects, table cells and text.
Positions and saved-version notifications travel over a same-origin WebSocket
at the editor API's `/presence/live` route. The host rechecks access about
every four seconds while idle. Visible tabs use HTTP `/presence` checks
while the socket is unavailable. A healthy socket suppresses duplicate polling.
Neither path saves cursors to the document.

Browser presence lives in each host process. The host tracks up to 2,048 tabs,
32 per document generation under an editor route and 8 per account in that
group. At capacity, new tabs can still check for saved versions.
With a load balancer, keep an open editor's document and presence requests on
the same process. Route collaborators on the same document there if they
need to see each other. Desktop Office Redis coordination is separate.

Hidden or closing tabs try to leave. Entries expire 20 seconds after their
last check-in, or sooner when the authentication ticket expires. Visible tabs
resume checks on reconnect and retry temporary failures with increasing delays.
If the host restarts or the editor reaches another process, copy any unsaved
edits and reopen the document. If sign-in expired, sign in again before reopening.

Word stores suggestions and comments in the DOCX. The editor autosaves ordinary
edits. A user must submit a suggestion or comment before the editor saves it.
When Track Changes is on, the editor opens in Suggesting mode for writers.
The host supplies the author's display name through the authenticated CellBridge
actor. Each review action checks the document version and write permission.

The native Word review route is `/api/word/{id}/revisions` under the editor
route group. GET returns the current version, revisions, review permission
and antiforgery token. POST takes `version`, `source`, `id` and a `decision`
of `accept` or `reject`. Send the same session cookies and the token in
`X-CellBridge-CSRF`. Copy the source and ID from the same response. Source
is a body block index that counts tables. A stale base requires a fresh read.

Use `CellBridge.Client.Word.IWordReviewSession` to review the same document
through either provider. For native access, sign in with
`NativeDocumentClient.SignInAsync` and call `ForWordReview(resourceId)`.
For Office, pass a caller-owned `CellBridgeDocumentSession` to
`new OfficeWordReviewSession(document)`. Open it in `LazyWriter` mode for
decisions. Use `ListAsync` and pass the returned version, source and ID to
`DecideAsync`. Versions belong to one provider. After an uncertain outcome,
reopen the document and check the remaining revisions before deciding again.

`CellBridge.Mcp.AspNetCore` adds opt-in Model Context Protocol tools for
existing `.xlsx`, `.docx` and `.pptx` files. Register them with `AddCellBridgeMcp`
and expose the Streamable HTTP endpoint with `MapCellBridgeMcp("/mcp")`. Configure a
host-validated bearer scheme. Each tool call checks the current document grants
of the authenticated user or dedicated agent account. Sessions join Coauth on
their first write. Session state lives in the serving process and requires
sticky routing across replicas. See
[MCP Office document hosting](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/mcp-workbooks.md).

`CellBridge.Storage.SqlServer` supplies document state and content. It is
independent of PostgreSQL and `CellBridge.Lists.SqlServer`. Use the same version
for all CellBridge packages. Configure
`DbContextOptions<SqlServerDocumentDbContext>` with EF Core `UseSqlServer`, then
call `await new SqlServerStorageMigrator(setupOptions, limits).MigrateAsync()`
from a separate initializer with setup credentials. Construct both runtime stores
with the same restricted runtime options instance.
Registration, health checks and requests never migrate schemas. The hosting guide
below has complete examples and permission requirements. SQL Server has not been tested with live Office editing or every provider contract.

Hosts can map the HTTP endpoints or execute parsed SOAP requests through
`CellBridgeRequestProcessor`. They can supply GUID resource identities, apply
document-scoped request permission limits and inspect accepted-save receipts.
A request permission limit only restricts the configured access evaluator;
it cannot grant access by itself. Receipts identify committed revisions, but
do not replace external publication. Opt-in ordered delivery requires a destination
with atomic revision comparison and stored operation receipts.

The core `CellBridge.OfficeDocumentTemplates` API creates blank Office files:
`CreateWordDocument()`, `CreateExcelWorkbook()` and
`CreatePowerPointPresentation()`. Each returns an independently owned `byte[]`
for `documentService.CreateAsync(path, bytes, actor, cancellationToken)` with the
current authenticated actor. Word uses an empty paragraph and compatibility mode
15, the Word 2013+ model supported by current Word. Excel has one empty `Sheet1`;
PowerPoint has one blank slide with its master, layout and theme. File compatibility
metadata is independent of negotiated Office protocol versions. Imported files
and custom templates remain unchanged. See the embedding guide below for usage.

Desktop Word, Excel and PowerPoint have been tested for authenticated editing,
saving and reopening on a PostgreSQL-backed host. Native two-writer runs on
Windows verified OCS in Excel, PowerPoint and Word for eligible files.
OCS is enabled by default for eligible Word, Excel and PowerPoint files.
Set `EnableOfficeCollaboration = false` to disable it for all three.
Word negotiates `ocsb2` for supported single-section text and direct formatting.
Other Word documents continue to use MS-FSSHTTP.

PostgreSQL and SQL Server store pending edits across host restarts. An owner
with write access can discard an abandoned room once all participants,
editors and locks have expired or left. Multiple hosts use a shared
document database, content, Data Protection configuration and canonical HTTPS URL.
Office RTC uses Redis coordination across hosts. Multi-host tests covered
simulated clients and desktop Excel, Word and PowerPoint on Windows.
OneNote desktop synchronization and
Office Online Server integration remain unqualified. True partial and
unsupported non-file uploads are rejected.
Shared base-lock authority, recoverable external publication and
conditional document lifecycle APIs are available for hosts to adopt. Their
presence does not qualify every external backend or desktop client.

This beta requires document schema version 2. Run setup with hosts stopped.
Setup initializes a fresh database or upgrades normalized schema version 1 in
place. Keep prior binaries, database backups and all referenced content together.

- [Hosting and provider contracts](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/storage-providers.md)
- [Embedding in another host](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/package-integration.md)
- [Office collaboration setup](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/package-integration.md#office-collaboration)
- [Capabilities and limitations](https://github.com/PatrickMatthiesen/cellbridge/blob/main/README.md)
- [Multi-host RTC setup and limits](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/multi-host-rtc.md)
- [Package consumer example](https://github.com/PatrickMatthiesen/cellbridge/tree/main/examples/NuGetConsumer)
- [HostAuthorizedLists example](https://github.com/PatrickMatthiesen/cellbridge/tree/main/examples/HostAuthorizedLists)
- [DocumentLibrary example](https://github.com/PatrickMatthiesen/cellbridge/tree/main/examples/DocumentLibrary)

## License

Licensed under the [MIT License](https://github.com/PatrickMatthiesen/cellbridge/blob/main/LICENSE).

### Microsoft protocol licensing

CellBridge implements Microsoft Office interoperability protocols, including
MS-FSSHTTP and MS-FSSHTTPB, based on Microsoft's publicly available Open
Specifications.

CellBridge is distributed under the MIT License. This license does not grant
rights to patents held by Microsoft or other third parties.

Microsoft provides an Interoperability Principles Patent Pledge for Open Source
Developers, under which Microsoft agrees not to assert certain patent claims
against qualifying open-source developers implementing covered specifications,
subject to the pledge's terms and limitations. See
[Microsoft's patent pledge](https://learn.microsoft.com/en-us/openspecs/dev_center/ms-devcentlp/d84cac00-b312-44ee-9156-23bde6477c3d#interoperability-principles-patent-pledge-for-open-source-developers).

The pledge does not automatically extend to all downstream uses of the software.
Users should review the applicable terms when evaluating their own deployment
or distribution requirements.

CellBridge is an independent project and is not affiliated with or endorsed by
Microsoft.
