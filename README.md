# CellBridge

<p><img src="src/CellBridge.WebDemo/wwwroot/images/cellbridge-logo.png" alt="CellBridge logo" width="420" height="112" /></p>

[![Build and tests](https://github.com/PatrickMatthiesen/cellbridge/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/PatrickMatthiesen/cellbridge/actions/workflows/ci.yml)
[![.NET 11](https://img.shields.io/badge/.NET-11-512BD4?logo=dotnet&logoColor=white)](src/CellBridge/CellBridge.csproj)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

Edit Microsoft Office documents in their desktop apps and save them to your own
ASP.NET Core server. CellBridge implements MS-FSSHTTP and MS-FSSHTTPB, the
protocols Office uses to open documents, send changes and coordinate editing.

The repository ships fourteen libraries and the `CellBridge.Cli` .NET tool
through NuGet. It also includes a development AppHost and three examples.
The libraries are `CellBridge`, `CellBridge.FssHttpB`,
`CellBridge.AspNetCore`, `CellBridge.Client`, `CellBridge.Mcp.AspNetCore`,
`CellBridge.Storage.InMemory`, `CellBridge.Storage.PostgreSql`, `CellBridge.Storage.SqlServer`,
`CellBridge.Storage.FileSystem`, `CellBridge.Editors.AspNetCore`, `CellBridge.Lists`,
`CellBridge.Lists.PostgreSql`, `CellBridge.Lists.SqlServer` and
`CellBridge.Lists.AspNetCore`. The `CellBridge` core package contains SOAP/MTOM
handling, document execution and storage contracts. `CellBridge.AspNetCore` adds HTTP endpoints,
login integration and dependency registration. Storage providers depend on
core, not the HTTP package. `CellBridge.FssHttpB` remains standalone.

The examples cover document hosting with NuGet packages, Lists-only hosting
with HostAuthorizedLists, and Documents plus Lists composition with
DocumentLibrary. WebDemo is the richer development application for desktop
editing and manual protocol checks.

CellBridge is experimental. The APIs may change, and CellBridge has not been
tested at production scale.

Optional [customer workspace list libraries](docs/lists.md) provide typed schemas,
company templates, [versioned records](docs/lists-history.md), [saved views](docs/list-views-and-queries.md),
[linked documents and notes](docs/list-document-links.md), [summaries](docs/list-summaries.md)
and [spreadsheet imports and exports](docs/list-spreadsheet-exchange.md).
They use independent PostgreSQL or SQL Server storage and a native HTTP API.
Hosts provide their own customer lifecycle and user interface.

## Features

| Feature | Current support |
| --- | --- |
| Word editing | Open, edit, save and reopen tested while signed in. |
| Excel editing | Open, edit, save and reopen tested while signed in on the PostgreSQL-backed host. |
| PowerPoint editing | Save and reopen presentations, including complex Copilot-generated slides. |
| Macro-enabled files | Edit supported cells, paragraphs and slides in existing `.xlsm`, `.docm` and `.pptm` files. CellBridge preserves the original VBA without running it. See [supported desktop saves and read-only files](docs/macro-enabled-office.md). |
| OneNote | [Experimental desktop notebooks](docs/onenote-online.md) synchronize sections and the notebook index over HTTPS. Opt in to folder discovery. The [standalone file API](docs/notes-storage.md) preserves original file bytes. |
| Browser Notes | Edit [Markdown and plain text](docs/browser-notes.md) with autosave, checklists, saved revisions and merge review. [Find notes](docs/find-notes.md) by text, tag or backlink. |
| Review and discussion | [Discuss saved content](docs/editor-discussions.md), mention people, assign follow-ups and check the inbox. [Office editor review](docs/review-decisions.md) supports suggestions and revision-specific decisions. |
| Change feeds | Opt in to [document changes](docs/document-changes.md) or [Lists changes](docs/list-changes.md). Both check current access on every read. |
| Document library | Create blank Office files, import existing documents and download saved files. |
| Accounts and permissions | Local and optional [Microsoft Entra sign-in](docs/authentication.md), document ownership, read-only/editing access and revocation. |
| Persistent storage | PostgreSQL with database or filesystem content, or SQL Server with database content. |
| Revision history | Native Word, Excel and PowerPoint version listing, historical open and restore tested on Microsoft 365 16.0.20527. Authorized SOAP and reusable APIs use the same history. Hosts can opt in to [retaining recent revisions](docs/revision-history.md#retention-and-upgrades). |
| Incremental transfers | Reuse stored file parts and send parts the client does not already have. |
| Coauthoring | Two Windows desktops exchanged saved Word, Excel and PowerPoint changes under distinct accounts with AutoSave. Independent downloads retained both editors' changes. See [client coverage](docs/interoperability.md#client-coverage). |
| Office RTC | Enabled by default for stored grants and immutable versioned policies. It carries presence, typing and client notifications. The server also [signals committed file changes](docs/interoperability.md#file-publication-notifications). Multiple hosts require [Redis coordination](docs/multi-host-rtc.md). Set `CellBridgeOptions.EnableOfficeRealTime = false` to disable it, or `Protocol:EnableOfficeRealTime=false` in WebDemo. |
| Office collaboration | OCS is on by default for eligible `.docx`, `.xlsx` and `.pptx` files. Set `EnableOfficeCollaboration = false` to disable OCS for all three formats. Other files use MS-FSSHTTP. PostgreSQL and SQL Server store pending edits separately from published files. See [configuration and recovery](docs/package-integration.md#office-collaboration) and [desktop evidence](docs/interoperability.md#office-collaboration). |
| Programmatic Office editing | The .NET client, CellBridge CLI and opt-in MCP endpoint support targeted edits to existing `.xlsx`, `.docx` and `.pptx` files. See the [demo guide](docs/demo-library.md), [MCP Office tools](docs/mcp-workbooks.md) and [migration plan](docs/document-client-migration.md). The .NET client also supports [macro-enabled Office files](docs/macro-enabled-office.md). |

Direct personal Microsoft accounts are currently unsupported in CellBridge's
native Office integration. Got a personal account through the maze? Send us a
tested PR. We'll happily retire this footnote.

Some advanced synchronization options and automatic graph pruning remain
unimplemented or disabled. See [revision history](docs/revision-history.md),
[protocol support and compatibility](docs/interoperability.md) and the
[requirements ledger](docs/protocol-requirements.md) for exact coverage and open work.

## Try the demo

The development application `src/CellBridge.WebDemo` hosts the protocol endpoints
and a Razor Pages library at `/library`. It creates blank documents and uses
the sample Identity accounts.

Install the .NET 11 SDK pinned in `global.json`, Node.js 24 with npm, Docker
and Python 3.12 or newer.
Use an Aspire CLI compatible with the preview packages pinned in
`src/CellBridge.AppHost/CellBridge.AppHost.csproj`.
Desktop editing requires Office on Windows.

From the repository root:

```sh
aspire start --isolated --apphost src/CellBridge.AppHost/CellBridge.AppHost.csproj --non-interactive
aspire wait webdemo --apphost src/CellBridge.AppHost/CellBridge.AppHost.csproj --non-interactive
aspire ps --non-interactive
```

Aspire starts PostgreSQL with persistent storage, runs setup and then starts
WebDemo. Setup initializes document schema version 2 or upgrades an existing
normalized version 1 database in place. See the
[storage guide](docs/storage-providers.md#updating-a-host).
[Provision an account](docs/authentication.md#first-setup), then open
the HTTPS endpoint shown for `webdemo`, followed by `/library`. Sign in, create
a document and use its Office open link to edit and save it.

Choose **Edit in browser** on a Word document, Excel workbook or PowerPoint
presentation. Browser editors and desktop Office use the same files, permissions
and revision history. The server reads embedded pictures on demand and can
reuse their stored chunks when you edit text. See
[package reads and validation](docs/storage-providers.md#package-reads-and-validation).
The editors autosave after a 1.5-second pause. Choose
**Save** to save immediately. If a panel shows a **Draft**, apply or cancel
that edit first. **Back** saves pending changes before returning to the
opening page or the library. If a save fails, the editor keeps your
changes on the page and **Back** stays in the editor. A compatible coauthor
can stay connected. If another application holds an incompatible lock, wait
for it to release the lock and retry.

Use **Draft recovery** to opt into encrypted browser checkpoints for supported
unsaved edits. See [browser editor draft recovery](docs/editor-draft-recovery.md).

Use **Home** for formatting and **Insert** to add content. Select a table,
chart, picture or shape to show its tools. Undo, Redo, search and Save
stay at the top when you change tabs. The zoom slider and **Fit** sit
on the status bar.

On desktop, use the arrow at the bottom right of the ribbon to switch
between **Classic Ribbon** and **Single-Line Ribbon**. Below 1024 CSS pixels
the ribbon uses one row automatically. Swipe or use the arrows to reach
more commands. In **View**, choose **System**, **Light** or **Dark**.
The browser remembers your layout and theme across editors for this account.
In Word's dark theme, **Switch Background** previews the page on white
paper without changing the saved document or its printed colors.

Choose **File** > **Download a copy** to save your browser edits and download
the current Office file. Word copies include accepted desktop collaboration
edits even before the next published revision. Open **File** > **Version history** to see who saved each
revision and when. Select an earlier version to inspect it read-only or
download an exact copy. Choose **Back to current** to return. Writers can
choose **Restore this version** and confirm to make that copy current as a
new revision. This keeps the intervening versions and checks for newer
saves before restoring.

Choose **Discuss** to review a saved paragraph, worksheet range, slide or
object in WebDemo. See the [browser discussion guide](docs/editor-discussions.md)
for mentions, assignments and reviewer access.

Press Alt+Q, Alt+/ or Ctrl+Shift+P to open **Search tools**. Search for
a command or jump to a heading, worksheet, named range or slide. Use the
arrow keys and Enter to choose an item. Unavailable commands explain which
selection they need. The Office shortcut scheme uses Ctrl+K for links.
Switch to **Modern** in the search footer to use Ctrl+K for search and
Ctrl+Shift+K for links. Use Command in place of Ctrl on macOS. The browser
remembers your scheme across the three editors and recent actions per editor.

Undo and Redo follow edits in the current tab, including structural edits.
Sheets and Slides each keep up to 200 actions. A paste that changes several
cells counts as one action.
You can keep clicking or pressing the shortcuts while the editor restores a
saved change. It processes the requests in order and stops if a restore
fails. Each successful restore writes a new revision. Reloading, another
writer's changes or removal of a required revision can end that history.
In all three editors, drag a supported table divider to resize it or
double-click it to fit its contents. In Excel, use the row and column
headings. In Word and Slides, use the dividers between cells.

Press Tab from the top of the page to reach the **Skip to document**,
**Skip to worksheet** or **Skip to slide** link. Press Alt+F10 from the editor
to reach the ribbon. Escape closes an open ribbon menu and returns focus to
its button. With menus closed, Escape can return focus to the editor.

A browser save takes a shared lock for the duration of the write. When RTC
is enabled, the server asks connected Office clients to refresh after commit.
With OCS enabled, an open Excel workbook can also [merge consecutive cell
edits](docs/interoperability.md#excel-cell-edits-from-other-writers) if it has
an Excel revision pointer. A workbook first saved by another editor can lack
that pointer. If Excel shows **Refresh Recommended**, preserve any unsaved
edits before reopening the workbook. Read-only windows may need to reopen
to see a change.

A visible editor checks for saved changes over its live connection and refreshes
automatically when idle. During quiet periods the host checks about every four
seconds. If the connection drops, the editor falls back to HTTP checks about
every five seconds. Keystrokes stay in your tab until a save or autosave.
If you have an unsaved draft or a save in progress, the editor keeps your work
on the page and shows that an update is pending.

Open **Also here** in the header to see who else has the file open in the
browser. Choose a name to jump to that person's Word paragraph or table
cell, worksheet range or slide. Their initials match the color of their
cursor or selection.
People on a different saved version stay listed without a jump target.
Position updates contain no draft text. Desktop Office users do not
appear in the list. Collaborators must connect to the same host process.
Each host tracks live cursors for up to 32 tabs per file, eight per person
in that file and 2,048 across all files. Additional tabs can still open
the editor and check for saved changes. They join live presence as space
becomes available. Concurrent writes still need a matching document version.
Hidden tabs stop checking and try to leave. An entry
expires after 20 seconds without a check-in, or sooner if sign-in expires.
Checks resume when the tab is visible and back online. A host restart or
sign-in expiry can end the editing session. If the editor blocks saving,
copy any unsaved edits first. **Reopen in a new tab** lets you check the
saved file while keeping the original tab open.

If another writer saves first, the browser checks whether it can combine
your edits with theirs. In Word, autosave checks a pending update before
writing. It can combine edits to different paragraphs if the document
structure and permissions still match. Sheets can combine edits to
different cells in the same workbook.

If two people change the same paragraph or cell, the browser keeps your
draft and reports a conflict. When **Review local edits** appears, compare
your draft with the original saved state or the latest saved state available
from the conflict check. **Copy local edits** and **Download local edits**
export a text summary. On narrow phones the buttons read **Copy** and
**Download**. Keep the original picture file so you can select it again.
Unless you enabled [draft recovery](docs/editor-draft-recovery.md) for this
tab, unsaved edits live only in the open editor. Copy or download the summary
before reopening, especially for changes outside recovery coverage. If the
browser loses the save response, check the reopened file before reapplying edits.

* **Word.** Create a `.docx`, type a heading and choose **Heading 1**.
  Scroll the style previews or choose **Expand paragraph styles** to see
  the full gallery. The built-in choices stay available after the first
  save. In imported files, a choice may be missing if adding it would also
  reformat other content, such as a header that references a missing style.
  Select a preview to apply it. Choose the pencil beside a supported
  style or focus it and press F2 to change that style throughout the document.
  For a custom heading style, set
  **Outline level** to include it in the outline and table of contents.
  Choose **Body text** to exclude it. Use
  **Text highlight color** on selected text or set it
  before typing in **Editing** mode. Choose **No color** to remove highlighting.
  **Clear formatting** removes direct formatting from selected text.
  With the cursor in a paragraph or the whole paragraph selected, it also
  changes that paragraph to **Normal**. Use Ctrl+Space to keep the paragraph
  style. **Line spacing** sets selected paragraphs to 1, 1.15, 1.5 or 2 lines.
  **Use style spacing** removes the direct spacing override.
  In the bottom bar, choose **Fit width** to fit the page to the editing
  area or use **Browser page** to jump within a multipage document. The
  browser starts new pages between paragraphs and table rows. It keeps
  headings with the next block and respects explicit page breaks.
  Word repeats marked header rows when they fit with the body text.
  A tall text row can continue on another page. Word keeps vertically
  merged rows together when they fit. For taller groups, the browser
  looks for a row boundary that leaves the merged text intact. Rows
  marked to stay together and content without a safe break extend the
  page. The preview updates supported `PAGE` and `NUMPAGES` fields in headers
  and footers. Page breaks can differ from desktop Word.

  Edit a linked heading directly on the page. When you save, matching
  contents labels follow the heading and keep any section prefix. Choose
  **Insert table of contents** to build a linked list at the start of the
  document. After adding or changing heading levels, choose **Update table
  of contents** to rebuild the list in document order and update page
  numbers using the browser layout. Supported headings include outline
  levels 1 through 9. **Table of contents options** lets you choose up to
  256 entries, reorder them, customize labels or update only page numbers.
  Click an entry to jump to its heading. In a supported figure caption,
  edit the text around the sequence number directly on the page.
  Open **Paragraph settings** under **Line spacing** for indents, spacing
  before and after paragraphs and exact, minimum or multiple line heights.
  In **Editing**, press Ctrl+Enter or Command+Enter for a page break. Use
  **Page setup** to change paper size, orientation, margins, columns, header
  and footer distances, first-page settings and footer numbering. Choose
  one, two or three equal columns and set the gap in points. On pages with
  multiple columns the browser keeps tables together. Double-click
  a supported header or footer to edit its text in place. A dashed line
  separates it from the body while you edit. Press Enter to save or
  Escape to cancel. The editor keeps
  supported page number fields. Use desktop Word for documents with
  multiple sections, unequal columns or complex headers.

  Place the cursor in body text and choose **Insert footnote or endnote**.
  Ctrl+Alt+F inserts a footnote and Ctrl+Alt+D inserts an endnote. Type
  one line of up to 1,024 characters and press Enter to save or Escape to
  cancel. Click an editable marker or its note to change or delete it.
  The browser shows notes under the paragraph and respects the starting
  number for continuous decimal and lowercase Roman numbering. It shows
  an asterisk when it cannot determine the marker. The DOCX keeps its
  native footnotes, endnotes and numbering settings. Simple markers
  follow edits to the surrounding text. Use separate paragraphs for
  notes, web links and comments. Complex imported notes can be read-only.

  Select text and use the link shortcut to add or edit a web link.
  **Format painter** copies character formatting from the cursor or the
  start of the selection. Select other text to apply it. The toolbar also
  offers **Subscript** and **Superscript**.

  Use the list buttons for bullets or numbering. In **Find and replace**,
  choose **Match case** or **Regular expression** to narrow a search.
  For example, find `Part (\d+)` and replace it with `Section $1` to keep
  each number. Regex search works within individual paragraphs and needs
  a browser that allows workers from Blob URLs.
  Choose **Suggesting** to type, paste or delete text across consecutive
  editable paragraphs. You can also split a paragraph or join two paragraphs.
  Press Ctrl+Enter or Command+Enter to submit the tracked change. Press Escape
  to cancel the draft. In **Review**, use **Previous change** and **Next change**
  to move between tracked changes. Use **Review filter** to switch between
  changes, open comments and all comments. You can accept or reject a change,
  edit a proposed insertion or discuss a comment. Word records changes to
  text and paragraph breaks separately. Review each change in turn.
  Adding a comment keeps the current document mode. Close the panel to
  keep an unfinished comment in the tab and open **Review** to resume it.
  You can reply, resolve, reopen or delete a thread. Choose **Viewing**
  to read without editing.

  In **Editing**, put the cursor in an editable paragraph and choose
  **Insert table** or **Insert picture**. You can also paste one PNG or
  JPEG from the clipboard or drag a file onto the text. A table or picture
  splits the paragraph at the insertion point. With a selection, the
  toolbar inserts the object after the selected block. Choose the table
  size on the grid or enter the row and column counts. Select a paragraph
  in a table to edit its text inline. On supported paragraphs, select text to
  apply bold, italic, underline or strikethrough. Enter or **Apply** saves
  the edit. Shift+Enter adds a line. Escape cancels. Tab and Shift+Tab apply changes before moving to
  the next or previous editable cell. The up and down arrows move through
  editable paragraphs, including nested tables. At the end of a document
  that ends in a table, press Down from its last line, then Enter to start
  writing below it. A failed save keeps the draft open.
  Open **Table layout** from an unchanged cell or apply or cancel your
  text edit first. **Table layout** adds or removes rows and columns, changes their sizes,
  merges or splits cells, and sets cell fills and borders. You can also
  repeat header rows, keep a row together, align the table, and change
  cell padding or vertical alignment.
  In **Editing**, right-click an editable table cell or picture, or focus it
  and press Shift+F10, for actions such as **Edit cell text**, **Table layout**
  or **Replace picture**. Text editing keeps the browser's native context menu.
  Choose **Set table cell padding** to set all four margins in points for
  the selected table. Row and cell overrides still apply. New tables use
  3 points above and below the text and 7.2 points on each side.
  Split a merged cell before adding or removing a row or column through it.
  Splitting keeps the text in the first cell. Select a supported inline picture
  to open **Picture properties**. Enter dimensions or drag the corner of the
  picture on the page to resize it. You can edit its name, alignment and
  alternative text, replace it with a PNG or JPEG, or remove it.
  The original image may stay embedded if another picture uses
  it. Applying table or picture changes saves pending text first.
  Choose **Insert nested table** in **Table layout**
  to add a table inside the selected cell. Select a paragraph in the nested
  table to edit that table. The editor supports up to six table levels,
  including the outer table. Remove nested tables before deleting their
  parent cells. Use desktop Word for other fields and complex revisions.
* **Excel.** Enter numbers in A1 and A2. In A3 type `=SUM(`, drag from
  A1 through A2, type `)` and press Enter. Clicking a cell or dragging a
  range inserts its reference at the cursor. To reference a different
  visible sheet, switch tabs while entering the formula. Press F4 to
  cycle through absolute and relative references.
  The editor previews supported formulas and charts before saving. It labels
  charts that still use saved values. While typing a formula, use the arrow
  keys to pick a function hint and Tab or Enter to insert it. Escape dismisses
  the list. Choose **fx** or press Shift+F3 for function help and examples.
  `=MONTH(2)` returns 1 because the second date serial falls in January.
  To enter a date unambiguously, type `2026-02-24`. A leading apostrophe
  stores the entry as text. If a formula is incomplete, **Edit formula**
  returns to the cell. Unrelated results remain visible. Saving resumes
  when you correct the formula.

  Formulas can reference other visible sheets, absolute named
  ranges and table columns. For example, use
  `=SUM('Field log'!J10:J18)` to total nine cells on another sheet.
  Use `=SUM(Sales[[#Data],[Amount]])` to exclude the header and totals.
  If column B holds quantities and column C holds unit prices,
  `=SUMPRODUCT(B2:B20,C2:C20)` gives the total cost. Use
  `=TEXTJOIN(", ",TRUE,A2:A20)` to list the item names and skip blank cells.
  For calculations, use `INT`, `MOD`, `POWER`, `SQRT`, `LOG` and `LOG10`.
  For example, `=CHOOSE(A1,10,15,25)` returns 15 when A1 contains 2.
  For an exact lookup, use `=XLOOKUP(A2,Sales[Product],Sales[Amount],"Missing")`
  or `=INDEX(Sales[Amount],MATCH(A2,Sales[Product],0))`.
  To find the last matching sale, use
  `=XLOOKUP(A2,Sales[Product],Sales[Amount],"Missing",0,-1)`.
  XLOOKUP also supports wildcards and the next smaller or larger number.
  For approximate MATCH, use numbers sorted in ascending order for mode
  `1` or descending order for mode `-1`.

  The formula bar labels fixed imported results and results saved in the
  workbook. It also reports unavailable results. Fixed imported results are
  read-only and cannot recalculate. For imported workbooks that enable
  iterative calculation in automatic A1 mode, the browser can recalculate
  certain stable arithmetic cycles of up to eight cells on one sheet. The
  cycle formulas are read-only. Use desktop Excel for other iterative
  calculations.

  Open **Rows and columns** to insert, delete or resize rows and columns.
  Click a row or column heading for insert, delete and size actions. On an
  editable worksheet, right-click a cell or heading, or focus it and press
  Shift+F10, for worksheet actions. Choose **Copy** and **Paste copied cells**
  to copy values, formulas and supported formatting within the workbook.
  Ctrl+V or Command+V does the same when the browser keeps the copy metadata.
  Use **Paste values** for results only or **Paste formatting** for styles
  only. **Transpose** swaps the copied rows and columns, carries formatting
  and shifts formula references from each source cell. **Paste text** keeps
  destination formatting. Text inputs keep the browser's native context
  menu. Use the link shortcut to edit an HTTP
  or HTTPS link on a populated cell or link to a cell on a visible sheet.
  Press Shift+F2 to add a plain-text note to a cell. Click the red triangle
  in a cell's upper-right corner to open its note. Notes save in the workbook.
  Supported imported notes are read-only.

  Select a range with headers and choose **Filter view**, or press Alt+Down
  on a filter arrow. **Only my view** filters one column in this tab.
  **Save in workbook** saves value choices on supported worksheet ranges
  in the XLSX file. Choose text, numbers, booleans or blanks. Use **Only
  my view** for formulas and dates. Filter another column to narrow the result.
  Use **Worksheet view** to clear saved filters or remove the arrows.

  Choose **File** > **Print worksheet** or press Ctrl+P or Command+P.
  Preview the active worksheet or the selection, including cells outside
  the screen. Choose orientation and scaling before printing. For more
  than 20,000 cells or 200 pages, select a smaller range.

  Use the heading menu to enter an exact size, fit contents, hide rows or
  columns or show them again. Drag or double-click a divider while typing
  to resize without leaving the cell. AutoFit includes your draft. The
  size saves with the edit and you can undo it separately. If a number
  displays as `###`, double-click the right edge of its column heading.
  Open **Worksheet view** to toggle
  gridlines or freeze the rows above and columns left of the current cell.
  The stripe under **Fill color** shows the color the button will apply.
  Choose a color once and click the button to reuse it on other cells.
  A solid fill, including white, hides default gridlines around a cell.
  Choose **No fill** from the fill color menu to remove the fill and keep
  the cell's other formatting. Explicit borders stay visible.
  Use **+** beside the sheet tabs to add a sheet, double-click a tab to
  rename it or open the
  worksheet menu to move, duplicate or delete a supported sheet.
  Sheets with notes cannot be duplicated in the browser.
  Select your data and choose **Insert** > **Table** or press Ctrl+T
  if your browser passes the shortcut to the editor. For a single cell, the
  editor suggests a range. Check it or type one such as `C2:F20`, choose
  whether the first row contains headers and optionally name the table.
  The dialog previews changes to duplicate headers, such as a second
  `b` becoming `b2`. Press Enter to accept or cancel to edit the headers.
  Use **Table tools** to rename or resize a table, change its style,
  toggle banded rows or totals, or convert it back to a range. Edit supported
  headers directly in the grid. Renaming a table or header updates supported
  structured references. A calculated column can use input values from
  the same row, as in `=[@Price]*[@Quantity]`. **Replace calculated column
  with values** keeps the results when the editor can verify them.

  Select a range and use **Named ranges** beside the address box to name
  it for the whole workbook or just this worksheet. Type the name in the
  address box to jump to the range, or use it in a formula such as
  `=SUM(SalesAmounts)`. You can rename a supported range and update its
  formula references. Change the address or remove a name when it is unused.

  Select a range on a simple worksheet, open **Validation options** and choose **Dropdown** to enter
  one option per line. The list supports up to 255 characters including
  separators and up to 10,000 cells. Choose a cell in a list and open
  **Dropdown** again to edit or remove that list. The browser also supports
  inputs with lists from named ranges. Use **Data validation** to edit
  list choices, whole-number or decimal bounds and blank handling. A rule
  on one range leaves unrelated editable cells available. Use a
  dropdown for a list or enter a number within the bounds. Use Tab and
  Shift+Tab or **Next input** and **Previous input** to move between editable
  inputs. If the original value fails validation, Undo can
  restore it only before you save the replacement.

  Structural edits save pending cell changes first. Row
  and column edits support frozen panes, structured table references and
  shared formulas. New table rows inherit calculated column formulas. The
  editor expands shared formulas into individual cell formulas. It can move
  a legacy array formula as a unit. It rejects edits through the array and
  refuses to delete a table column that a formula still references.

  To insert a chart, select a header row, a column of category labels and
  up to six numeric columns. Open **Chart tools** and choose **Insert chart**.
  Column, horizontal bar and line charts support up to 128 data rows.
  Pie charts use one numeric column. Select a supported chart and press
  F2 or choose **Edit chart** to change the title, legend, colors and
  source ranges. A chart can have an empty or repeated title. Right-click the chart or focus it and press
  Shift+F10 for **Position chart** and **Delete chart**. Drag its move or
  resize handle to save on release. For exact placement, choose
  **Position chart**, enter the values and choose **Apply**.
  If the editor reports a newer workbook revision while the dialog is open,
  close it and select the chart again after the update.
  The grid previews conditional colors and font styles for exact text
  matches and numeric comparisons. It also shows color scales and data
  bars. Use **Add conditional formatting rule** to add numeric comparisons,
  color scales or data bars. **Manage conditional formatting rules** lets
  you edit or remove individual supported rules. Use **Clear conditional
  formatting rules** to remove rules from a selected range.

  The grid supports rectangular selections within
  `A1:DX10000` on visible sheets. Click a worksheet link or press Enter on it
  to go to another cell. Enter a range such as `A1:C10` in the address box to
  select it. Choose **Sort ascending** or **Sort descending** to
  sort by the active column. The dialog defaults to the expanded range
  when it offers one. Check that the range includes every related column
  and mark **First row is a header** if needed. Sorting moves values and
  leaves formatting in place. The browser blocks ranges with formulas,
  formula results, merged cells, hidden rows or columns, or read-only cells.
  Drag the fill handle to repeat values and formulas, or use **Fill down**
  or **Fill right**. The editor adjusts relative references when
  you fill cells or copy and paste formulas within the workbook. Use `$` to
  fix a column or row. Type a leading apostrophe before a number such as
  `'0012` to store it as text. Use `=VLOOKUP(A2,D2:E20,2,FALSE)`
  for an exact match.
  Format editable cells with font, size, bold, italic, underline,
  strikethrough, text color, fill, alignment and wrapping.
  **Number format** offers General, Number, Percent, Currency and Date in
  `yyyy-mm-dd`. Choose a currency, toggle the thousands separator or adjust
  decimal places. Open **Cell format options** to edit a supported custom
  number code, adjust the indent or change individual borders.
  The grid shows raw values for unsupported number formats. The file
  keeps those formats and styles you leave alone, such as patterned fills.
* **Slides.** Use thumbnails to navigate a `.pptx`. Open the arrow beside
  **New slide** to choose **Title slide**, **Title and content**,
  **Section header**, **Two content**, **Comparison**, **Title only**,
  **Blank** or **Content with caption**. The browser uses a matching layout
  from the presentation when it can match the fields. Otherwise it adds
  the fields as editable text boxes.

  Choose **Duplicate slide** on the toolbar or right-click a thumbnail for
  slide actions. With the thumbnail focused, press Shift+F10 to open its
  menu or Ctrl+D or Command+D to duplicate it. Keep at least one slide.

  **Change slide layout** applies a different layout to a supported slide.
  Filled text boxes stay on the slide even if the new layout has fewer
  fields. Choose **Theme colors** to change the six accent colors across a
  supported presentation. Colors set directly on individual objects stay
  the same. Use **Speaker notes** to add private notes.

  Choose **Text box** to start typing in a new box, or open **Shapes**
  to insert a shape, line or arrow. For precise placement, choose **Draw**
  beside the item, then click to place it or drag to set its size.
  Drag a line in any direction. A single arrow points where you release.
  Press Escape to cancel. Use **Picture** or **Table**
  to add an image or a table. You can also paste a PNG or JPEG or drop it
  where you want it on the slide. Select a supported picture to crop it,
  replace it or edit its alternative text. Use the link shortcut on a
  supported object to attach a web link that opens during the slideshow.
  To size a table, select the bottom-right cell on
  the grid or enter the row and column counts, then choose **Insert**.
  Drag the edge of a movable object, including a table, or use its move
  handle or arrow keys. Click inside a text box to type. Enter adds a line
  within the paragraph. Use Ctrl+D or Command+D to duplicate a supported
  object, or copy it and paste on another slide. Drag the rotation handle
  with Shift for 15-degree steps. On rounded rectangles, drag the diamond
  to change the corner radius.
  Hold Alt while dragging to bypass snapping. Toggle an object in the selection
  with Shift-click, Ctrl-click, Command-click or Shift+Space on a focused
  object. Move selected objects together or use **Align objects**. Select
  at least three objects to distribute them horizontally or vertically
  with equal gaps. The two outer objects stay in place. Resize a
  supported shape or picture with its handles. Right-click its border or
  focus it and press Shift+F10 to set **Size and position** in points.
  Use **Arrange objects** to change its stacking order or delete it.
  Select a shape for **Shape fill** and **Shape outline**, or choose
  **Slide background**. Pick a swatch or enter a hex color. The background
  picker includes solid colors already used in the presentation under
  **Recent colors**. In **Shape fill**,
  choose **Gradient** to set the angle, add color stops and adjust their
  positions and opacity. Right-click a supported object to flip it horizontally
  or vertically. Adjust the
  width and dash pattern of an outline or straight line. Drag either end of
  a line around the other to change its direction. Lines also have arrowhead
  settings.
  Drag across table cells, Shift-click or use Shift+Arrow to select a range.
  Choose **Cell fill** on **Home** or **Table** to color the selection.
  Press Ctrl+C or Command+C to copy selected cells. Press Ctrl+A or
  Command+A in a selected cell to select all cells. Choose **Table** >
  **Copy table** to copy the entire table. If a fill is still saving,
  copied cells include the new color. To paste a supported table as an
  editable object on another slide in the same presentation, wait for
  **Saved** before copying the whole table.
  Right-click a table cell for editing and layout commands. Open **Table tools**
  to insert or delete rows and columns, adjust their sizes, merge or split
  cells, and change cell fills and borders. Select a supported cell to
  format its text with the toolbar.
  You can edit tables inside unlocked groups. AutoFit requires an unmerged
  table outside a group with no rotation or flip.

  Double-click an editable section name above a thumbnail to rename it.
  A duplicate stays in the original
  slide's section. Moving a slide across a section boundary puts it in the
  destination section. Duplicating a slide with
  supported editable charts copies each chart and its embedded workbook, so
  edits to the copy leave the original chart data intact. The browser blocks
  duplication for slides with unsupported charts, other embedded objects or
  comments. Use PowerPoint to delete a grouped table.

  Set font, size from 1 to 400 pt, bold, italic, underline, strikethrough,
  text color and alignment for the active paragraph. Use bullets or numbering
  for supported list paragraphs. Add text to an empty shape, adjust character
  and paragraph spacing, or set a text box's insets, wrapping and vertical alignment.
  You can edit text inside supported groups without ungrouping the shapes.
  The preview shows nested groups, linear gradients, arrows, bent and
  curved connectors, flowchart symbols and custom shapes made of lines,
  arcs and Bézier curves. The editor uses supported shape guides to
  calculate the outline and position text inside the shape.

  Choose **Insert chart** for a column, bar, line or pie chart. Type the
  data or paste a table from a spreadsheet, with series names across the
  top and categories down the left. You can use up to 50 categories and
  six series, or one series for a pie. The presentation stores the chart
  and its embedded Excel workbook. Press Delete on a selected chart to
  remove it when no other content needs its parts.
  Drag a supported chart to move it or use its handles to resize it.
  PowerPoint can lock position and size separately. Open **Chart data**
  to see the saved series and values.
  Edit supported category labels, series names and numeric values to update
  both the chart and its embedded workbook. Series settings include colors
  and, for line charts, markers and dash patterns. Values from external
  sources or formula cells are read-only.
  **Present** starts the slide show from the current slide. **Presenter view**
  opens a separate audience window. Move that window to the audience display
  and choose **Full screen**. The editor shows your notes, a timer and the
  next slide. Use the arrow keys in either window to advance or go back.
  Press Escape to return to the editor. Notes stay out of printed slides.

  A mixed paragraph previews the first nonempty text run's
  formatting and keeps run differences for properties you leave alone.
  If a paragraph has several text colors,
  changing its alignment preserves the colors. Applying one color replaces
  them. After saving, Undo cannot restore the original colors or a font size
  above 400 pt that you replaced. Use desktop PowerPoint to edit individual
  runs or see the full layout.

The editors accept files up to 16 MiB. Word and Slides accept PNG and JPEG
uploads up to 1.4 MiB each. Word accepts up to 2 MiB per save.
Excel accepts up to 1,000 cell changes within 256 KiB. Slides accepts up to
1,000 paragraph changes within 2 MiB. Complex files have further limits.
The editor package embeds the minified scripts, styles, Word engine and license
notice. Applications using the NuGet package need no Node.js installation.
When editing the sources, run `npm test` in `tools/word-editor` after the
first build to check editing and saving.
The [Chromium authoring tests](docs/automated-testing.md#chromium-editor-authoring-tests)
start a disposable WebDemo site, edit all three formats and validate
the downloads. You can also use the site for
[manual browser formatting checks](docs/automated-testing.md#manual-browser-formatting-checks).

For native Version History, configure one stable catalog GUID through
`Parameters__DocumentLibraryId`. To opt in to revision retention in WebDemo, set
`Storage__RetainLatestRevisions`. See [revision history](docs/revision-history.md)
for the rollout steps, limits and tested client behavior.

For another computer, set `Parameters__PublicOrigin` to an HTTPS origin that
Office can reach and trust. The [demo guide](docs/demo-library.md) covers imports
and remote clients.

Stop Aspire before rebuilding locked outputs. If a capture is active, stop it
with `tools/capture/stop.py` first, then run `aspire stop --non-interactive`.

## Use in ASP.NET Core

After configuring authentication and a `StorageProvider`, register the
services and endpoints in `Program.cs`:

```csharp
using CellBridge.AspNetCore;

builder.Services.AddCellBridge(provider);
var app = builder.Build();
app.UseAuthentication();
app.UseAuthorization();
app.MapCellBridge();
await app.RunAsync();
```

Follow the [hosting guide](docs/storage-providers.md#consume-the-packages) for
provider setup and the [authentication guide](docs/authentication.md#reusable-hosts)
for identity mapping. The [package consumer](examples/NuGetConsumer/README.md)
provides a complete example with bearer authentication and in-memory storage.
For standard browser login pages, use `AddCellBridgeIdentityLogin<TUser>`
with existing ASP.NET Core Identity accounts, including authenticator and recovery-code
sign-in. For a custom account system, `AddCellBridgeCookieLogin` registers a cookie and the
standard pages with a credential checker. Use `AddCellBridgeLogin` for an existing cookie.
Custom HTML is optional. These helpers handle sign-in and CSRF. Enable the Office
forms challenge/completion flow separately with
`AddCellBridgeOfficeFormsAuthentication` for the selected cookie. OAuth-to-forms
fallback requires another explicit opt-in and defaults to disabled. See
[login integration](docs/package-integration.md#use-the-built-in-login-pages).

Native Office Entra authentication is included in `CellBridge.AspNetCore`.
Enable it through the `AddCellBridge` hosting callback with `Authentication`,
`UseIdentity<TUser>` and `UseEntra`, after registering the host's Identity accounts
and native-compatible application cookie.
`MapCellBridge()` maps its endpoints. Custom account systems implement
`ICellBridgeExternalIdentityMapper` instead of using the Identity adapter.
The host owns account creation, external-login linking and browser providers.
Package consumers can opt into `DiscoverAccountTypes` to read Azure's supported
account types through Microsoft Graph. WebDemo enables this when Entra is enabled;
it refreshes the policy without a restart. Existing cookies retain their session
rules. These server policies do not enable direct personal-account sign-in in
native Office.
See [native Entra setup](docs/authentication.md#native-office-entra-authentication)
and [Azure-driven account policy](docs/authentication.md#follow-azures-supported-account-types).

For applications with their own document permissions, start with
[async host authorization](docs/async-document-authorization.md).
The [HostAuthorizedLists example](examples/HostAuthorizedLists/README.md) shows
Lists-only host authorization. DocumentLibrary shows how one ASP.NET Core host
maps both endpoint families and derives their actors from the same identity.
The [integration guide](docs/package-integration.md) covers parsed SOAP requests,
resource IDs and save receipts. To publish saves to an external file store or
share locks with WOPI, follow [external host reliability](docs/external-host-reliability.md).

## Build and test

Building the editors or WebDemo from source requires Node.js 24 with npm.
The .NET build installs the locked editor dependencies on first use and
generates the browser assets. Git ignores the generated files.

```sh
dotnet build CellBridge.slnx
dotnet test CellBridge.slnx -m:1
```

CI runs protocol, PostgreSQL, WebDemo and parser checks on Linux, and capture
checks on Linux and Windows.
See [automated testing](docs/automated-testing.md) for disposable PostgreSQL
and replay fixtures and desktop tests. [HTTP interoperability tests](tests/CellBridge.Interop.Tests/README.md)
own disposable hosts by default. Remote and desktop checks remain opt-in.

## Documentation

- [Provider export, migration and recovery](docs/provider-portability.md)
- [Document library and desktop editing](docs/demo-library.md)
- [Authentication and permissions](docs/authentication.md)
- [Storage and hosting](docs/storage-providers.md)
- [Document paths and migration](docs/document-paths.md)
- [Protocol support and compatibility](docs/interoperability.md)
- [Architecture](docs/architecture.md)
- [Protocol scope and references](docs/protocol-version-decision.md)
- [Automated testing](docs/automated-testing.md)
- [SharePoint capture tooling](docs/capture-kit.md)

## License

[MIT](LICENSE). Vendored Microsoft protocol test code retains its
[notice](tests/CellBridge.Interop.Tests/MicrosoftProtocol/FssHttpB/NOTICE.md)
and [license](tests/CellBridge.Interop.Tests/MicrosoftProtocol/FssHttpB/LICENSE-MIT.txt).
Adapted synthetic-client scenarios retain a separate
[notice and source mapping](tests/CellBridge.Interop.Tests/NOTICE-Interop-TestSuites.md).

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
