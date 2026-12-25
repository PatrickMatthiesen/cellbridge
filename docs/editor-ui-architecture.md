# Browser Editor UI Architecture

This document defines the binding UI architecture for the CellBridge browser
editors (Word, Sheets, and Slides). Every chrome surface, menu, toolbar control,
popover, inspector, and dialog across the three editors follows a shared
**3-zone layout** modeled on Google Workspace and Office for the Web:

1. **Header (`44 px`)** — document identity, save state, collaboration presence,
   command search, primary view/presentation action, and Save.
2. **Slim Menu Bar (`26 px`)** — canonical home for 100% of editor commands.
3. **Single-Row Direct Toolbar (`38 px`)** — spatially fixed, 1-click access to
   the highest-frequency authoring actions.

Behind those three horizontal bands sit three bounded secondary surfaces:

- **Strict single-choice Popovers** for visual pickers.
- **One Shared Docked Right Side Panel (`300–320 px`)** for all multi-property,
  iterative, and contextual inspectors.
- **Blocking Modals (`<dialog>`)** reserved strictly for gates that must pause
  canvas editing.

---

## Research Foundations and CellBridge Policy

The layout separates published HCI evidence from CellBridge's own pixel budgets
and interaction contracts:

### Published Evidence
- **Microsoft Office command-usage telemetry (Jensen Harris, *An Office User
  Interface Blog*):** Telemetry reported from Office showed that 90% of **users**
  used fewer than 10% of the product's features. See
  [Jensen Harris on Office UI](https://jensenharris.com/home/office).
- **Spatial memory (Scarr, Cockburn, Gutwin, and Bunt, CHI 2012, *Improving
  Command Selection with CommandMaps*):** Keeping commands in stable spatial
  locations lets users build spatial memory and reach familiar controls faster
  than layouts whose controls shift or collapse unpredictably. See
  [Scarr et al., CHI 2012](https://hci.cs.umanitoba.ca/publications/details/improving-command-selection-with-commandmaps).
- **Jakob's Law, Icon Usability, and Modality (Nielsen Norman Group):**
  - *Jakob's Law:* Users spend most of their time on other sites and apps, so
    they prefer interfaces that work the same way as the ones they already know.
    See [NN/g Jakob's Law](https://www.nngroup.com/videos/jakobs-law-internet-ux/).
  - *Icon Usability:* Unlabeled icons only succeed for universal conventions
    (Bold, Italic, Undo, Align, Lists); specialized or multi-step tools need
    explicit text labels. See
    [NN/g Icon Usability](https://www.nngroup.com/articles/icon-usability/).
  - *Modality:* Modal dialogs interrupt visual context and should be avoided for
    iterative formatting or inspection tasks where users need to view live
    canvas feedback. See
    [NN/g Modal & Nonmodal Dialogs](https://www.nngroup.com/articles/modal-nonmodal-dialog/).
- **Apple Human Interface Guidelines (Popovers, Panels / Inspectors, and
  Modality):** Popovers present transient contextual choices tied to an anchor;
  inspector panels display details and properties of the current selection
  beside the canvas; modals interrupt workflow for focused decisions. See
  [Apple HIG: Popovers](https://developer.apple.com/design/human-interface-guidelines/popovers),
  [Panels](https://developer.apple.com/design/human-interface-guidelines/panels),
  and [Modality](https://developer.apple.com/design/human-interface-guidelines/modality).

### CellBridge Policy Decisions
Building on those principles, CellBridge enforces the following concrete
product policies across Word, Sheets, and Slides:
- Familiar productivity-suite menu structure (`File / Edit / View / Insert /
  Format / …`) modeled on Google Workspace and Office for the Web so users do
  not have to hunt for commands.
- Fixed desktop band heights: `44 px` header, `26 px` menu bar, `38 px`
  single-row direct toolbar (~15–20 controls), `28–30 px` desktop controls, and
  `40–44 px` touch targets under coarse pointers or narrow mobile viewports.
- A strict single-choice popover rule: floating popovers carry visual pickers
  only and never contain multi-field forms, text/numeric inputs with `Apply`
  buttons, or stacked modals.
- One exclusive `300–320 px` docked right side panel (`#editor-side-panel`) that
  pushes/resizes the canvas on desktop (`>= 1000 px`) and closes by default.

---

## Five Binding UI Rules

### Rule 1: Slim Menu Bar (`26 px`, directly under the `44 px` header)

The Menu Bar is the canonical home for **100% of editor commands** organized in
Jakob's-Law locations.

**Interaction contract:**
- Top-level triggers use `role="menubar"` and `role="menuitem"`.
- Clicking a top-level menu opens its dropdown; once any menu is open, hovering
  an adjacent top-level menu **glides** directly to that menu without an extra
  click.
- Left/Right arrow keys move between adjacent menus (switching open menus when
  active); Up/Down navigate items; Enter/Space invokes; Escape closes and
  restores focus.
- Menu triggers call `event.preventDefault()` on `mousedown` so browsing menus
  never steals or clears selection in the document, worksheet, or slide.
- Every menu item with a keyboard shortcut displays it right-aligned (normalized
  to `Ctrl+…` on Windows/Linux and `⌘…` on macOS).
- Unavailable items remain visible with `aria-disabled="true"` so users can see
  where commands live and why they are currently inactive.
- Every Menu Bar command is automatically registered with the Command Palette
  (`editor-commands.js`) so menu labels, shortcuts, and palette search stay in
  sync from a single source of truth.

#### Canonical Menu Bar Maps

**Word**

| Menu | Canonical Commands |
| --- | --- |
| **File** | Save (`Ctrl+S`), Download a copy (`.docx`), Version history, Page setup…, Print (`Ctrl+P`) |
| **Edit** | Undo (`Ctrl+Z`), Redo (`Ctrl+Shift+Z`), Find & replace (`Ctrl+F` / `Ctrl+H`) |
| **View** | Mode (Editing / Suggesting / Viewing), Document outline, Focus mode, Zoom (Fit width, 75%–200%) |
| **Insert** | Picture, Table (5×8 visual picker), Custom table size…, Link (`Ctrl+K`), Page break (`Ctrl+Enter`), Footnote (`Ctrl+Alt+F`), Endnote (`Ctrl+Alt+D`), Table of contents, Comment (`Ctrl+Alt+M`) |
| **Format** | Text (Bold, Italic, Underline, Strikethrough, Subscript, Superscript, Font family…, Font size…, Text color…, Custom text color…, Highlight color…, Clear formatting), Paragraph styles (Normal, Heading 1–3, Quote, Edit style…), Align & indent (Left, Center, Right, Justify, Increase/Decrease indent), Line & paragraph spacing (1, 1.15, 1.5, 2, Paragraph settings…), Lists (Bulleted, Numbered), Columns (One, Two, Three), Format painter, Table properties… |
| **Tools** | Review changes & comments, Word count |

**Sheets**

| Menu | Canonical Commands |
| --- | --- |
| **File** | Save (`Ctrl+S`), Download a copy (`.xlsx`), Version history, Print (`Ctrl+P`) |
| **Edit** | Undo (`Ctrl+Z`), Redo (`Ctrl+Shift+Z`), Copy (`Ctrl+C`), Paste / Paste special (Paste cells, Paste values, Paste formatting, Transpose, Paste text), Fill down (`Ctrl+D`), Fill right (`Ctrl+R`), Find & replace (`Ctrl+F` / `Ctrl+H`), Delete row, Delete column, Clear contents (`Delete`), Worksheet (Rename, Duplicate, Move left/right, Delete) |
| **View** | Freeze panes (Freeze at selection, Freeze first row, Freeze first column, Unfreeze panes), Show/Hide gridlines, Zoom (70%–200%) |
| **Insert** | Row, Column, Table, Chart, Note (`Shift+F2`), Link (`Ctrl+K`), New sheet |
| **Format** | Number formats (General, Number, Percent, Currency, Choose currency…, Date, Thousands separator, Custom format…), Text (Bold, Italic, Underline, Strikethrough, Font family…, Font size…, Text color…, Custom text color…, Fill color…, Custom fill color…, Reset font), Alignment / Wrap / Indent (Horizontal, Vertical, Wrap text, Indent…), Borders (All 9 presets & Border edges & styles…), Merge / Unmerge cells, Conditional formatting… |
| **Data** | Sort A→Z, Sort Z→A, Filter view, Saved filter arrows (Add / Clear / Remove), Data validation & Dropdowns…, Named ranges…, Row height / AutoFit row height / Column width / AutoFit column width, Hide / Unhide rows & columns, AutoSum |
| **Help** | Keyboard shortcuts & Worksheet help, Formula help (`Shift+F3`) |

**Slides**

| Menu | Canonical Commands |
| --- | --- |
| **File** | Save (`Ctrl+S`), Download a copy (`.pptx`), Version history, Theme colors… |
| **Edit** | Undo (`Ctrl+Z`), Redo (`Ctrl+Shift+Z`), Duplicate (`Ctrl+D`), Delete, Find (`Ctrl+F`) |
| **View** | Present, Presenter view, Speaker notes, Zoom (Fit, 75%–300%) |
| **Insert** | Text box, Image, Shape, Line / Arrow, Table (5×8 visual picker), Custom table size…, Chart, Link (`Ctrl+K`) |
| **Format** | Text (Bold, Italic, Underline, Strikethrough, Font family…, Font size…, Text color…, Custom text color…), Align (Left, Center, Right, Justify), Lists (Bullets, Numbering), Shape fill & outline…, Line style…, Text box margins & layout…, Table properties…, Picture (Replace, Crop, Alt text) |
| **Slide** | New slide (`Ctrl+M`), Duplicate slide, Delete slide, Change layout…, Background…, Move earlier, Move later |
| **Arrange** | Order (Bring to front, Bring forward, Send backward, Send to back), Align (Left, Center, Right, Top, Middle, Bottom), Distribute (Horizontally, Vertically), Flip, Rotate 90° clockwise, Size & position… |

---

### Rule 2: Single-Row Direct Toolbar (`38 px`, spatially fixed)

The Direct Toolbar exposes only high-frequency 1-click actions and single-choice
visual pickers (~15–20 items).

**Layout and focus contract:**
- Occupies exactly **one row (`38 px`)** on desktop (`>= 1280 px`) and never
  wraps onto two rows.
- Every control stays in a **spatially fixed slot** regardless of selection;
  unavailable actions become disabled instead of hiding or shifting neighbors.
- On narrow viewports (`< 1280 px`), overflowing items collapse cleanly behind a
  single **`…` overflow menu** (and smooth horizontal access where needed) with
  zero page-level horizontal scroll.
- All toolbar button `mousedown` events call `event.preventDefault()` so clicking
  never steals focus or collapses selection in the Word ProseMirror surface,
  Sheets grid/formula bar, or Slides canvas/text box.

#### Direct Toolbar Inventory

- **Word:** `Undo` / `Redo` · `Style ▾` · `Font ▾` · `Size ▾` · `B` `I` `U` `S` ·
  `Text color` · `Highlight` · `Format painter` · `Clear formatting` ·
  `Align ▾` · `Line spacing ▾` · `Bullets` `Numbered` · `Indent −/+` · `Link` ·
  `Image` · `Table ▾` · `Comment`.
- **Sheets:** `Undo` / `Redo` · `Currency ($)` · `Percent (%)` ·
  `Decimals −/+` · `Number ▾` · `Font ▾` · `Size ▾` · `B` `I` `U` ·
  `Text color` · `Fill color` · `Borders ▾` (visual 3×3 grid) · `Merge` ·
  `Align H ▾` · `Align V ▾` · `Wrap` · `AutoSum` · `Sort ▾` · `Filter` ·
  `Chart` · `Link` · `Note`.
- **Slides:** `+ New slide ▾` · `Undo` / `Redo` · `Text box` · `Image` ·
  `Shape ▾` · `Table ▾` · `Chart` · `Font ▾` · `Size` · `B` `I` `U` `S` ·
  `Text color` · `Align ▾` · `Bullets` `Numbered` · `Fill` · `Outline` ·
  `Line style ▾` · `Arrange ▾` · `Align objects ▾`.

---

### Rule 3: Strict Popover Contract (Apple HIG)

Popovers are strictly **single-choice visual pickers** that complete in one
click or keystroke and light-dismiss immediately on selection, `Escape`, or
outside pointer/focus interaction.

**Allowed popovers:**
- Color swatch grids (with optional single-click reset like *No color* / *No fill*
  and an optional entry link to the Side Panel for gradients/custom borders)
- Font family and font size pickers
- Visual 3×3 border preset grid (Sheets)
- Visual table-size grid picker (Word & Slides)
- Slide layout gallery & shape gallery
- Single-choice alignment, line spacing, style, arrange, and sort menus

**Explicitly banned from popovers:**
- Multi-field forms
- Text or numeric inputs paired with `Apply` buttons
- Inline warning banners or multi-step wizard flows
- Stacking `<dialog>` modals launched from inside popovers

Legacy kitchen-sink form popovers (`#format-tools`, `#table-tools`,
`#text-tools`, `#row-column-tools`, `#validation-tools`, `#rule-tools`,
`#chart-tools`, `#view-tools`, `#paste-tools`) are retired. Their single-choice
actions live in the Menu Bar or visual pickers; their multi-field editors live
in the Shared Docked Right Side Panel.

---

### Rule 4: One Shared Docked Right Side Panel (`300–320 px`)

All multi-property, iterative, and contextual authoring tools share **one**
docked right side panel (`#editor-side-panel`):

- **Closed by default** so the canvas gets maximum breathing room on open.
- **Pushes/resizes the workspace canvas** on desktop (`>= 1000 px`) instead of
  floating over the document, cells, or slide; switches to a full-height overlay
  drawer on narrower viewports.
- **Single exclusive slot:** Opening any inspector (for example, Version History
  while Review is open, or Chart Editor while Conditional Formatting is open)
  cleanly switches the panel header and active view rather than stacking
  sidebars.
- **Live selection updates:** While open, clicking a different table, picture,
  shape, chart, or cell range refreshes live inspectors whenever there are no
  unsaved local field edits. Server-committed batch structural forms (such as
  Sheets table, validation, or chart mutations) keep a selection guard while
  open so edits cannot race with an in-flight structural change.
- **No blocking modals or redundant `Apply` loops** where direct live edits are
  safe; server-committed batch mutations keep clear inline validation and
  keyboard submit (`Enter`) / cancel (`Escape`).

**Hosted side-panel views by editor:**
- **Shared:** Version History.
- **Word:** Review & Comments, Page Setup, Table Properties, Custom Table Size,
  Custom Text Color, Picture Properties, Style Properties, Paragraph Settings,
  Table of Contents Manager.
- **Sheets:** Conditional Formatting, Chart Editor & Position, Data Validation &
  Dropdowns, Named Ranges, Table Properties, Cell Notes, Custom Format &
  Borders, Custom Text/Fill Colors, Formula Help, Worksheet Help.
- **Slides:** Format Inspector (Fill / Gradient, Outline / Line style, Size /
  Position / Rotation, Text Box layout & margins, Table properties, Picture alt
  text, Custom Text Color), Custom Table Size, Chart Data & Insert Chart, Theme
  Colors.

---

### Rule 5: Modals (`<dialog>`) Strictly for Blocking Gates

Native modal `<dialog>` elements are reserved exclusively for operations that
must pause canvas editing:

- **Conflict recovery & local edit review** (`#editor-recovery`)
- **Print preview** (Sheets print preview)
- **Destructive confirmations** and scope safety warnings (such as Sheets Sort
  selection-expansion guard)
- **Explicit URL / hyperlink entry** (`#link-dialog`, `#slide-link-dialog`,
  Sheets hyperlink modal) when not edited inline
- **Command Palette** (`#editor-command-panel`, kept synchronized with the Menu
  Bar)

---

## Visual Language & Surface Tokens

All chrome across Word, Sheets, and Slides matches the restrained precision of
`editor-commands.css`:

| Element | Specification |
| --- | --- |
| **Header (`.masthead`)** | `44 px` height, white surface, hairline or seamless transition to menu bar |
| **Menu Bar (`.editor-menubar`)** | `26 px` height, `13 px` medium labels, hover-glide tinted pills, hairline bottom divider (`1px solid #e4e8ee`) |
| **Direct Toolbar (`.editor-toolbar`)** | `38 px` height, `#f8f9fb` surface, `1px solid #e2e7ee` hairline bottom divider |
| **Desktop controls** | `28–30 px` height (`--editor-control-size`), `5 px` border radius, zero borders at rest |
| **Touch / phone controls** | `40–44 px` strictly inside `@media (pointer: coarse)` or narrow phone breakpoints (`<= 780 px`) |
| **Icons** | `16 px` view size, `1.5 px` stroke weight, rounded caps/joins |
| **Docked dividers** | `1 px` hairline dividers (`#e4e8ee` / `#e2e7ee`); no floating rounded cards for sidebars, formula bar, filmstrip, or sheet tabs |
| **Active / toggled states** | Quiet tinted background (`--editor-active`) with accent foreground and **zero outline borders** |
| **Focus rings** | Keyboard-only `:focus-visible` (`2px solid var(--editor-accent)` with `-2px` offset) |
| **Save button** | Neutral quiet appearance when clean (`#save:disabled`); solid editor accent fill only when dirty (`#save:enabled`) |
