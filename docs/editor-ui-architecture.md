# Browser editor UI

The three editor pages in `src/CellBridge.Editors.AspNetCore/Assets` own
their document controls. The shared entry points in `entries/editor.js` and
`entries/editor.css` load before the editor controllers run. Edit the sources
and rebuild the .NET project to regenerate and embed the ignored bundles.
For JavaScript tests and watch mode, see the [editor build instructions](automated-testing.md#chromium-editor-authoring-tests).
Word keeps its separate ProseMirror module. Workbook and Slides share chart rendering.

## Commands and layout

Each page declares one set of controls. The shared ribbon registers each
command by stable ID with its label, icon, shortcut, live `isActive` and
`isDisabled` queries, `execute` and optional control or popover hook. A native
control is the adapter to the editor's existing handler and selection state.
Use its ID or the existing mark, alignment or structural command key. Mark
standalone controls outside the ribbon, such as a formula bar action, with
`data-editor-command`. A second placement uses
`<button type="button" data-command-ref="…">` to invoke the same command
and reflect its availability. A native color input that anchors a picker
in a second location also uses `data-command-ref` to keep one search result.
Bind all its placements to the same selection state and change handler.
Never copy a document operation,
duplicate a control ID or move live controls on tab, width or layout changes.

The palette consumes this registry across tabs and keeps the
`editorcommands` contributions for destinations, suggestions, contextual
operations and reasons. Recheck availability at execution. Reveal the
owning tab before opening an anchored control. Preserve the active edit,
keyboard scheme, Alt+F10, Escape and focus restoration.

Route shortcuts and the pinned history buttons through `editor-history.js`.
Each editor applies local changes immediately. During a server restore the
queue holds directions in order. The editor must install the new revision
and reverse proof before the queue can apply the next step. A failed
restore clears the queue and refreshes both buttons.

* Put `data-editor-app="word|workbook|slides"` and
  `data-editor-user="{{editorUser}}"` on the body. The permanent
  `.masthead` holds Back, `.editor-heading` with badge, title, save state
  and `.editor-history` with Undo and Redo, the search trigger, presence,
  app actions and Save. Keep the existing IDs for save, download and history.
* Inside `.editor-toolbar[data-editor]`, put a direct `.editor-file-menu`
  with `hidden` and the real download, print and export actions. The shell
  supplies File, version history, document info and keyboard shortcuts.
  File opens a menu and leaves the active tab selected. Word exports the
  current body as HTML and opens the browser print dialog for PDF.
* A direct `.editor-toolstrip` contains one `.editor-tab-panel[data-tab]`
  per tab in reading order. Use the displayed name as the value, e.g.
  `data-tab="Page Layout"`. Start with Home visible and all others hidden.
  The shared shell generates the tab list, View appearance controls and
  bottom-right layout menu. Set `data-context="table"` (or `picture`,
  `chart`, `shape`) on contextual panels. Controllers call
  `window.CellBridgeRibbon?.context('table', available)` on selection changes.
  When an active context disappears, return to Home.
* Use `.editor-group[role="group"][aria-label]` for a captioned group.
  Place compact controls in `.editor-stack` containing two or three
  `.editor-row` elements. Use `data-icon` for the semantic SVG name,
  `data-size="large"` for a stacked icon and label or `data-size="medium"`
  for a side label. Supply short visible text with `data-label` when it
  differs from the accessible name. Icon-only controls need a name and hint.
  Preserve dedicated inputs, split buttons, color swatches and galleries.
  Search uses the ribbon caption even when a nested gallery has its own
  accessible name.
* Word's gallery uses `WordLayout.Styles` for saved styles and previews of
  built-ins that the document can safely add. Only show the basic gallery
  when `UseBasicStyles` is true. An empty list can mean that other document
  parts already reference those names. Applying or editing a preview writes
  that definition and its required base. Merely opening the gallery writes
  nothing to the file.
* Two CSS layout templates selected by `data-ribbon-layout` render the
  same registry. `classic` shows stacked rows, group dividers and captions.
  `single-line` lays out one row with separators and scroll affordances.
  Below 1024 CSS pixels use Single-Line without changing the saved desktop
  preference. Default to Classic on desktop. Keep pinned actions visible
  and scroll overflowing tabs and tools independently of the page.

## Command map

| Editor | Home and Insert | Other tabs | Context |
| --- | --- | --- | --- |
| Word | Clipboard, Font, Paragraph, Styles, Editing. Insert page breaks, tables, pictures, links, comments and page content. | Layout has page setup and inline indent and spacing. References has contents and notes. Review has modes, comments and changes. View has outline, focus, appearance and Switch Background. | Table and Picture expose selection operations. |
| Sheets | Clipboard, Font, Alignment, Number, Styles, Cells, Editing. Insert tables, charts, links and notes. | Page Layout has worksheet printing. Formulas has functions, AutoSum and names. Data has sort, filters and validation. Review has notes and history. View has freeze, gridlines, headings, formula bar and appearance. | Table and Chart expose operations on the active object. |
| Slides | Slide management and layouts, text formatting, drawing and arrangement. Insert text, shapes, images, tables, charts and links. | Design has theme colors and slide fill. Slide Show has presenting and presenter view. Review has find, notes and history. View has workspace and appearance controls. | Shape, Table and Chart expose object operations. |

Keep the editor's bottom status bar in view with page and word counts,
sheet navigation and selection statistics, or slide navigation and notes.
`bindZoom` uses each editor's existing `#zoom` presets for the slider,
steps, percentage and Fit. Use a dedicated 260 to 280 pixel pane for
ongoing work such as navigation, review, version history, chart editing
and rule inspection. On phones, let a pane cover the available workspace
while keeping the ribbon and footer accessible. One-time edits and confirmations
use a focused dialog or anchored popover. Preserve drafts and return focus
to the editor on close.

## Word pagination

The Word editor measures content in natural flow with page gaps hidden. A
local text edit can reuse unchanged block and table-row bounds when the
edited paragraph accounts for the height change. For two or three columns,
the editor measures the paragraph at column width and lets the browser
rebalance the content between page breaks. Structural edits, page size and
zoom changes, and newly loaded fonts or pictures trigger fresh measurements.

## Appearance

The shell stores layout and theme per signed-in user in local browser
storage. Resolve System through `prefers-color-scheme` and update
`data-editor-theme` on the body when the system changes. View and search
offer System, Light and Dark. `editor-themes.css` defines the semantic
palette and app accents. Components use the following roles.

* Surfaces use `--cb-bg-app`, `--cb-bg-ribbon`, `--cb-bg-surface`,
  `--cb-bg-elevated`, `--cb-bg-canvas`, `--cb-bg-hover` and `--cb-bg-pressed`.
* Content uses `--cb-text-primary`, `--cb-text-muted`, `--cb-text-inverse`,
  `--cb-border-subtle`, `--cb-border-strong`, `--cb-accent`, `--cb-accent-soft`,
  `--cb-icon-primary`, `--cb-icon-accent`, `--cb-danger`, `--cb-warning`,
  `--cb-success`, `--cb-shadow` and `--cb-backdrop`.
* Document and print colors use `--cb-paper` and `--cb-ink` or the
  document's own colors. Word's dark page is a screen-only presentation.
  Switch Background changes the preview. Neither operation changes document
  data, exported colors or print output.

Define new color values only in the theme sheet. Light and dark share
tokens through `light-dark()`. To add a palette, define its token overrides
on `:root:has(> body[data-editor-theme="…"])` and add it to the appearance
choices in `editor-toolbar.js`. Keep saved document
formatting, chart series and user-selected colors separate from UI tokens.
