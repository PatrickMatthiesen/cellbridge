# Automated testing

## Generated files and worktree cleanup

Report routine results in the conversation. A successful check or cleanup does
not need a separate report file. The agent that creates temporary task files must
remove them when the task finishes.

Preserve only files still needed for ongoing work, such as uncommitted patches,
captures for an open issue, or raw benchmark results awaiting comparison. Keep
them under the primary checkout's ignored `artifacts/<task>/` before removing a
task worktree. Remove them when that work finishes or replaces them. Do not
archive all ignored files or copy package caches and full build trees by default.
`artifacts/` has no automatic cleanup and must not be force-added to Git.

| Files | Location and cleanup |
| --- | --- |
| Request bodies and proposed save files | A private temporary directory. Each operation deletes its files when it closes them. A disk-backed `/tmp` is suitable on Linux. |
| Disposable tools and scratch output | `artifacts/tmp/<task>/`, or a private task directory under disk-backed `/tmp`. Remove the directory when the task finishes. |
| Requested reports, uncommitted patches, captures and raw results still needed | `artifacts/<task>/` in the primary checkout. The agent completing the work removes files no longer needed. |
| Build output | Normal `bin` and `obj` directories in the checkout. Rebuild them when needed and remove them with the worktree. |
| Saved documents and databases | The configured storage directory or volume. Never put these in a temporary directory. |

Aspire's .NET resources use `artifacts/tmp` as their system temporary directory.
`Parameters__TemporaryDirectory` selects another location, including a path
relative to the checkout root. Packages used outside Aspire follow the host's
normal `TMPDIR`, `TMP` and `TEMP` settings. Stop the resource before clearing its
temporary folder. A temporary folder must not hold the database or saved content.
For example, set `Parameters__TemporaryDirectory=/tmp/cellbridge-<user>` to use a
private directory on a disk-backed `/tmp`. Check the filesystem first; `/tmp` can
also use RAM. The operating system's cleanup rules vary. The repo's
`artifacts/tmp` directory has no automatic age-based cleanup, and tools must
remove their task files in either location.

Reuse a suitable existing checkout for continued work. Read-only reviews usually
need no separate worktree. An isolated delegated task creates a new worktree;
retries can therefore leave more than one. Reuse one task checkout for its related
experiments rather than creating a checkout for each experiment.

T3 worktrees can remain after their threads finish or are deleted. Before removing
one, check that no thread or process still uses it, preserve uncommitted work and
any ignored files still needed, and confirm that its commits are saved or merged. A clean
`git status` does not show ignored reports, captures or databases. Use
`git worktree remove <path>` after those checks. `git worktree prune` removes stale
Git metadata; it does not remove old checkout directories. Do not use forced
removal as a substitute for checking their contents.

## Routine Linux checks

Install .NET 11, Node.js 24 with npm, Docker and an Aspire CLI compatible with
the pinned Aspire packages.
Build and run the main solution from the repository root:

```sh
dotnet build CellBridge.slnx
dotnet test CellBridge.slnx -m:1 --logger trx --results-directory artifacts/testing
```

Protocol, replay, provider and API tests run without a Windows desktop.
PostgreSQL suites reuse `src/CellBridge.AppHost` through Hosting.Testing.
Fixtures remove the persistent database mount and capture resource before
starting their own instance. Provider tests omit WebDemo; HTTP tests retain it
and add their account and peer. Recovery tests configure the same database
resource for controlled interruption. These changes live in the fixtures; the
development AppHost has no test topology switches.

Direct protocol behavior tests use `CellBridgeDocumentService.ExecuteAsync` with
both InMemory and PostgreSQL. They check decoded responses and resulting files,
partition graphs and receipts. Codec and response-assembly tests keep independent
binary and reference assertions.

For [Office collaboration](package-integration.md#office-collaboration),
run the following checks after building. The performance cases print allocated
bytes and the content handles read and written for each operation. They count
media reads separately from ZIP metadata and changed XML parts.

```sh
dotnet test tests/CellBridge.FssHttpB.Tests --filter FullyQualifiedName~Ocs
dotnet test tests/CellBridge.FssHttp.Tests --filter FullyQualifiedName~Ocs -c Release --logger "console;verbosity=detailed"
dotnet test tests/CellBridge.Client.Tests --filter FullyQualifiedName~CompressedPackageEdit
dotnet test tests/CellBridge.Storage.Tests --filter "FullyQualifiedName~OfficeCollaboration|FullyQualifiedName~CollaborationRepository|FullyQualifiedName~AcceptedSaveKnowledge"
dotnet test tests/CellBridge.SqlServer.Tests --filter FullyQualifiedName~SqlServerCollaborationRepositoryTests
dotnet test tests/CellBridge.Storage.Tests --filter "FullyQualifiedName~ControlReadBatchTests|FullyQualifiedName~ContentBatchReadTests|FullyQualifiedName~PublicationContentReadTests"
dotnet test tests/CellBridge.SqlServer.Tests --filter "FullyQualifiedName~ControlReadBatchTests|FullyQualifiedName~ContentBatchReadTests|FullyQualifiedName~PublicationContentReadTests|FullyQualifiedName~SqlServerContentTests"
```

The [two-host OCS diagnostic](#two-host-ocs-load) measures polling and update
costs. The PostgreSQL tests also pause `GET_REVISION` and `GET_BLOBS` after
SQL selects the grant and cursor, revoke access, then load a new edit on
the same host. Each paused request must return an empty `403` response.
Both database suites check the single-command idle poll and change grants
between the initial read and a retry. The SQL Server suite holds an
uncommitted room update and checks that an idle poll reads the committed
version and leaves the caller's connection isolation level unchanged.
The content tests check that 65 objects take two commands, including
empty objects and objects that span several chunks. SQL Server also
exercises the fallback for compatibility level 120.
The HTTP suite covers concurrent manifest loads, cancellation and a
checkpoint that replaces the package while a peer is reading it.

These checks use simulated clients. For a live Excel test, use two authenticated
writers on a new `.xlsx` file with AutoSave on. Check for OCS
`JOIN_SESSION`, `GET_REVISION` and `UPDATE` requests. Change a formula
on one sheet and its inputs on another. Confirm the peer sees the result
before the file revision advances. Save, download the workbook and verify
the same cells after reopening in a new Excel process.

Use a windowed PowerPoint session with AutoSave and a native `.pptx`
containing slide creation IDs. Join a second writer. A
`CellBridgeDocumentSession` in `EagerWriter` mode can act as the peer.
Check that the session negotiates
`ppt.wire-ooxml.2.0` or `ppt.wire-ooxml.1.0`. Add a slide, edit a title,
then check the downloaded presentation and reopen it in a new process.
If Office tries to rejoin a closed session, check that it returns to the
host and that a subsequent save advances the stored file version.

For Word, use two writers on a single-section `.docx` with plain text and direct formatting.
With the default options, check for MS-FSSHTTP, RTC and no Word OCS requests.
Verify that a saved edit survives a download and a fresh Word process.
Repeat with `EnableWordCollaboration = true` on all replicas.
Check that the session negotiates `ocsb2`, changes reach the peer, and a
download after checkpoint retains both writers' edits. With a text edit still
pending, insert a table. Check that Word learns the saved text revision before
switching to MS-FSSHTTP. Verify the table and text in the download and a fresh
Word process. For files that receive no OCS discovery properties, verify
MS-FSSHTTP saves separately. Keep discovery responses, request headers
and file payloads private.
See [native desktop evidence](interoperability.md#office-collaboration).

For selective reads and delta saves, `ChunkMapStreamTests` verifies physical
and leaf digests, including failed retries. `IncrementalZipValidationTests`
covers moved, changed, overlapping and oversized ZIP records. The HTTP tests
check the exact handles opened for current and historical byte ranges.
`BrowserImageResponseTests` tracks reads through editor opens, picture
requests and saves. Both database suites run
`DeltaSaveAndRangeReadReusePersistedMediaAcrossStoreInstances` against their
disposable engines. `SegmentedResponseTests` and `MtomStreamingTests`
compare the streamed and contiguous binary formats.

Fixtures apply the existing initialization and dispose their own application.
They do not use the development database or volume. Testing AppHosts skip the
operator's ignored settings and user secrets. Local-account fixtures explicitly
disable Entra and use fixture-owned origins and dynamic endpoint ports on every
peer. Storage tests always own their database. Lists accepts an explicitly supplied
`CELLBRIDGE_LISTS_TEST_CONNECTION_STRING` for an externally managed test database.

Run a focused suite with `dotnet test tests/CellBridge.Storage.Tests`,
`dotnet test tests/CellBridge.Lists.PostgreSql.Tests`,
`dotnet test tests/CellBridge.Interop.Tests` or
`dotnet test tests/CellBridge.WebDemo.Tests`. WebDemo checks cover authenticated
pages, API authorization and antiforgery. The interop fixture hosts WebDemo peers
against PostgreSQL and replays reviewed Office requests. Real desktop Office and
remote SharePoint checks remain separate opt-in workflows.

Fixture generators live in the non-shipping `tests/CellBridge.TestFixtures`
project. Tests that need only document bytes do not reference an application.
`tests/CellBridge.TestInfrastructure` owns reusable Aspire environments.
Record TRX results and qualification reports under ignored `artifacts/`.
See [recovery environments](supported-environments.md) and
[bounded protocol validation](bounded-protocol-validation.md).

### Multi-host RTC checks

Run the transport and scheduler regressions without containers:

```sh
dotnet test tests/CellBridge.FssHttp.Tests --filter FullyQualifiedName~OfficeRealTime
```

Run shared authorization, Redis coordination, and real Kestrel-instance checks
with Docker and the pinned Aspire dependencies available:

```sh
dotnet test tests/CellBridge.Storage.Tests --filter "FullyQualifiedName~OfficeRealTime&FullyQualifiedName!~Bounded_load" --logger trx --results-directory artifacts/multi-host-rtc
```

The integration fixture owns isolated PostgreSQL and Redis resources through
Aspire. It uses simulated SOAP and SignalR traffic, actual protocol-issued
tickets, and current database authorization. The Kestrel hosts are independent
application instances within one test process. They are not native Office clients.
Direct adapter tests separately check limits, expiry, event retention, and cleanup
without claiming to test document authorization.

Run the bounded comparison separately from other test traffic:

```sh
dotnet test tests/CellBridge.Storage.Tests --filter FullyQualifiedName~Bounded_load_compares_local_and_distributed_hot_and_multiple_rooms --logger trx --results-directory artifacts/multi-host-rtc/performance
dotnet test tests/CellBridge.Storage.Tests --filter FullyQualifiedName~Bounded_load_rotates_rates_and_exercises_more_rooms_than_dispatch_workers --logger trx --results-directory artifacts/multi-host-rtc/performance
```

The bounded load test writes a separate JSON artifact for each run, including
failed measurements. Compare its local, one-host distributed, and multi-host
scenarios using the recorded traffic and environment. These measurements do not
establish deployment capacity or absolute latency guarantees. See
[multi-host RTC](multi-host-rtc.md) for deployment and delivery semantics.

The second test rotates one-host and three-host order across two passes at 10
and 40 sends per second, then overlaps six rooms on one sender host and two
receiving hosts. This exercises more local rooms than dispatch workers. It uses
small fixed workloads and a client loop that awaits each invocation. It does
not establish an open-loop saturation rate.

`PubSubHintsReceived` counts valid subscription messages received by all test
hosts, including hosts without a local member in the changed room.
`PubSubLogicalUtf8Bytes` counts their channel and message UTF-8 bytes. It excludes
Redis protocol framing and network overhead. A value of -1 marks an unmeasured
per-room counter in overlapping workloads; their aggregate window includes setup,
warmup, and disposal.

`DatabaseActivities` counts Npgsql tracing activities, not individual SQL
statements inside a command. `RedisScripts` counts adapter script evaluations.
`RedisArgumentBytes` sums UTF-8 script text, keys, and arguments submitted by the
adapter; it does not measure network traffic. CPU and working set describe the
whole test process, which contains all Kestrel instances. The combined concurrent
room backend counters include setup, warmup, measurement, and connection cleanup;
the individual hot-room counters cover their measurement windows.

Capture and desktop evidence tooling retains its Python dependencies:

```sh
python3 -m venv tools/capture/.venv
tools/capture/.venv/bin/python -m pip install --require-hashes -r tools/capture/requirements-dev.txt
tools/capture/.venv/bin/python -m pytest tools/capture tools/testing -q
```

The build workflow runs the Office real-time, recovery and remaining storage
tests in three parallel Linux jobs. Two more jobs run interoperability and
benchmark tests, and the rest of the solution. The `storage` status check
requires all five jobs to pass. The SQL Server job runs its complete test
project. Windows runs the protocol tests and package verification, and a
separate Linux job verifies packages with SQL Server. Package verification
uses an isolated local feed and consumer cache.

The build workflow uses path filters for .NET source, tests, examples, package
tooling and build configuration. Capture and Python tooling checks use a
separate workflow, so capture-only changes do not start database jobs. Both
workflows accept manual dispatch. New PR updates cancel superseded runs;
main-branch runs complete without cancellation.

The publish workflow runs storage tests, SQL Server tests and the remaining
solution projects in parallel, all in Release configuration. It also packs and
verifies the packages independently. Publication waits for every test partition
and the package checks to pass. The remaining-project solution filter derives
from `CellBridge.slnx`, so new projects stay covered without namespace-based
test exclusions. Each partition uploads its TRX results.

Use `publish=false` to validate a branch without uploading packages. Uploads
remain restricted to committed `main` source and use the exact validated artifacts.

## SQL Server engine checks

Run the SQL Server tests with .NET 11, Docker on Linux x86-64 and an Aspire CLI
compatible with the pinned hosting packages:

```sh
dotnet test tests/CellBridge.SqlServer.Tests --logger trx --results-directory artifacts/sqlserver
```

The fixture starts a disposable SQL Server 2022 Developer database. Allow at
least 2 GiB for SQL Server plus memory for Aspire, .NET and Docker. The
integration accepts Microsoft's license for the nonproduction Developer
edition. Review the [container license and platform requirements](https://learn.microsoft.com/en-us/sql/linux/sql-server-linux-docker-container-deployment?view=sql-server-ver17)
before running it elsewhere.

The suite checks the document and Lists migrations, runtime permissions, document
storage and recovery, and Lists authorization and operations. It does not test
live Office editing or establish SQL Server performance or full provider parity.
Fixture startup and health failures are setup failures, not test results.

## CLI and operator commands

The Linux CLI job checks help, argument errors, exit codes, sign-in redirects
and repeated editor queries. It uses temporary files and a local HTTP server
with in-memory documents. To run the same checks after a Debug solution build,
build the test host and run the command tests.

```sh
dotnet build tests/CellBridge.Cli.Tests/OfficeReviewHost
python3 tests/CellBridge.Cli.Tests/tool_commands.py
```

## Package checks

```sh
python3 tools/verify_packages.py
python3 tools/verify_packages.py --sqlserver
python3 tools/check_release.py --version <version> --commit <sha>
```

The verifier packs 14 shipping libraries with their symbols and the
`CellBridge.Cli` .NET tool at the same version. It validates package readmes,
licenses, repository metadata and the tool's Windows broker files, then writes
`artifacts/packages/manifest.json`. It installs the tool and runs
`cellbridge --help` from the isolated feed. The same feed supplies the
[package-only consumer checks](../tests/CellBridge.Packages.Tests/README.md).

The default command builds document and Lists package consumers and reports
database checks as skipped. `--sqlserver` runs them against separate disposable
databases using the SQL Server fixture above. Each consumer runs its package's
migrator with setup credentials, then tests with restricted runtime credentials.

The package-only test projects stay outside `CellBridge.slnx` because restore
requires the packed feed. Outputs go under ignored `artifacts/packages`. A skipped
check is not a pass. Package checks do not test live Office editing or SQL Server
performance.

A release requires reviewed committed source and
`sourceDirty: false`. The [publish workflow](../.github/workflows/publish-nuget.yml)
validates from `main`; use a new version for changed source.

## Development AppHost

```sh
aspire start --isolated --apphost src/CellBridge.AppHost/CellBridge.AppHost.csproj --non-interactive
aspire wait webdemo --apphost src/CellBridge.AppHost/CellBridge.AppHost.csproj --non-interactive
aspire describe --apphost src/CellBridge.AppHost/CellBridge.AppHost.csproj --non-interactive
aspire stop --apphost src/CellBridge.AppHost/CellBridge.AppHost.csproj --non-interactive
```

The development AppHost starts PostgreSQL, schema/authentication
initialization, WebDemo and an explicitly started SharePoint capture resource.
It starts no tests or benchmarks. Aspire allocates ports and passes connection
and endpoint references. `Parameters__PublicOrigin` supplies an external HTTPS
origin when desktop Office connects through another hostname. Its local default
is WebDemo's allocated HTTPS endpoint.

PostgreSQL uses the `cellbridge-storage-data` volume. Set
`Parameters__StorageVolume` to use another existing volume or to give concurrent
checkouts separate databases. Test fixtures remove this volume mount and use
temporary storage.

Other external inputs are `Parameters__ApplicationName`,
`Parameters__WireCaptureDirectory`, `Parameters__CaptureUpstream`,
`Parameters__CaptureOutput` and `Parameters__CaptureUpstreamCa`.
Keep non-secret local settings in the ignored `src/CellBridge.AppHost/apphost.settings.json`.
AppHost user secrets override the file. Environment variables override both.
Never stop another worktree's AppHost. Finish an active capture with
`tools/capture/stop.py` before stopping its AppHost.

### Chromium editor authoring tests

The opt-in runner opens the real WebDemo library in headless Chromium and tests
Word, Excel and Slides. It starts an isolated Aspire session with disposable
PostgreSQL and generates a local test account. It is outside `CellBridge.slnx`.

Install .NET 11, Node.js 24 with npm, Docker, the Aspire CLI compatible with the
pinned packages, and PowerShell to run the Playwright installer. Start Docker
and make sure a local ASP.NET Core HTTPS development certificate exists
(`dotnet dev-certs https`).
Build WebDemo to pick up changes to the embedded editor assets. Building the
runner alone does not rebuild WebDemo. Run these commands in the repository root.

```sh
dotnet build src/CellBridge.WebDemo
dotnet build tests/CellBridge.Editor.BrowserTests
pwsh tests/CellBridge.Editor.BrowserTests/bin/Debug/net11.0/playwright.ps1 install chromium
dotnet run --project tests/CellBridge.Editor.BrowserTests
```

On Linux, use `install --with-deps chromium` if Chromium's system libraries are
missing. Append `-- word`, `-- excel` or `-- slides` to run a single editor.
Each editor has a blank document test and a test with an existing file. The
runner checks skip links, keyboard focus, pinned actions, ribbon layout
and theme preferences, narrow screens and selection-specific commands.
Authoring checks include navigating
a nested Word table while editing, sorting related Excel columns and selecting
a chart, and moving PowerPoint objects and slides with Undo. The Slides runner
also checks the thumbnail menu by mouse and keyboard, duplicates a slide and
saves a **Comparison** slide picked from the eight-layout gallery. The existing
workbook includes formulas and frozen panes. The existing presentation includes
a grouped table and sections. The runner writes desktop and 390-pixel
screenshots and downloads under `artifacts/browser-editors/authoring/`. It
checks the downloads with Open XML validation and assertions for the edits.

The .NET build installs the locked npm dependencies in `tools/word-editor`
and generates the editor assets before embedding them. The entry points under
`src/CellBridge.Editors.AspNetCore/Assets/entries` assemble shared controls and
each editor. See the [editor UI architecture](editor-ui-architecture.md)
for the command registry, tab map and theme tokens.
MSBuild generates scripts, styles, the Word engine and its license notice in
the editor project's `obj/<configuration>/net11.0/editor-assets` directory.
CI checks the Release output against a fresh esbuild compilation. To embed
inline source maps locally, build WebDemo with `-p:CellBridgeEditorSourceMaps=true`.

For JavaScript work alone, run `npm ci` in `tools/word-editor` first.
`npm run build` and `npm run watch` write separate copies under `Assets/bundles`,
`Assets/word-engine.js` and `Assets/word-engine.LICENSE.txt`. Use `npm run check`
to verify those copies, `npm run build:dev` for inline source maps or
`npm run watch -- --sourcemap` for maps while watching. Rebuild the .NET
host to pick up source edits. Git ignores both sets of outputs.

Run `npm test` in the same directory for JavaScript checks,
including ribbon interactions, browser presence, save and recovery. The runner
limits execution to two test files at once and each V8 old generation to
768 MiB. On smaller machines, use `npm test -- --test-concurrency=1`.
Keep large JSDOM suites split by feature so each worker can exit and release its
windows. Use the node identity helpers in `test-assets.mjs` to avoid printing a
DOM tree on assertion failure.

For manual checks with the same disposable setup, run
`dotnet run --project tests/CellBridge.Editor.BrowserTests -- --serve`.
Open the printed HTTPS URL and sign in with the generated account. The library
includes the three existing files under names that start with
`browser-authoring-advanced-`. Trust the development certificate for
your browser if needed. Press Ctrl+C to stop the
site and remove its database. This mode does not require the Chromium install.

Append `--import-directory <path>` after `--serve` to copy top-level `.docx`,
`.xlsx` and `.pptx` files into the disposable site alongside the generated
fixtures. The runner skips symbolic links and duplicate names and leaves the
source files unchanged.

### Manual browser formatting checks

Start the development AppHost as above and sign in to WebDemo at `/library`.
Use **New document** to create a blank Word document, Excel workbook and
PowerPoint presentation with fresh names. Open each with **Edit in browser**.

1. At desktop width, Tab to the skip link and activate it. Press Alt+F10 to
   reach the ribbon. Press Escape to return to the editor. Open **File**
   and press Escape to return to its button. Change tabs and check that
   Undo, Redo, search and Save stay visible. Select an object to show its
   tools. Press Alt+Q to find a command, use the arrow keys to navigate
   results and press Escape to return to the original selection. Choose
   **Dark** in **View** and **Single-Line Ribbon** from the layout menu.
   Reload to check both settings. In Word, try **Switch Background** and
   check that the document stays saved. Return to **Classic Ribbon** and
   **System**.
2. In Word, repeat `This paragraph wraps across several lines.` six times in
   the first paragraph. Type `Spacing control` in the second paragraph.
   Select one word with Shift and the arrow keys. Use Alt+F10 and Tab to reach
   **Text highlight color**. Open it with
   Enter and choose a swatch with the arrow keys and Enter. Check that focus
   returns to the editor and only the selected word changes. Reopen the picker
   and dismiss it with Escape. Try **No color** and restore the highlight.
   Set the first paragraph's **Line spacing** to 2 and check that the second
   paragraph keeps its spacing. Open **Insert table** and check that the
   status still reads **Saved**. Choose a size on the grid, check the row
   and column counts, and choose **Insert**. Type in the first cell.
   Press Tab to save and move. Hover the first cell and check that only
   the active cell has an outline. Press Shift+Tab to return. After saving the cell
   text, double-click a column divider to fit its contents. Undo the
   resize, focus the cell and press Shift+F10 to check **Table layout**.
   Press Escape, then right-click selected text in an ordinary paragraph to
   check for the browser's native menu. Put the cursor between two words and
   insert a picture. Check that the text appears on either side of the picture.
   Undo and check that the original paragraph is back. Try pasting a PNG
   and dropping a JPEG on text. Choose two columns in **Page setup** and
   check the gap and text order on screen and in print preview. Insert a
   footnote with Ctrl+Alt+F, save with Enter and add an endnote with
   Ctrl+Alt+D. Edit the text before each marker. Reload and verify both
   numbers still mark the correct words. Check the exported DOCX too.
3. In Excel, enter `0.25` in A1, `45292` in A2 and `=A1*2` in A3. Select
   A1:A2 and apply bold, a contrasting font color and a solid fill. Apply
   **Percent** to A1 and **Date** to A2. Check for `25.00%`, `2024-01-01` and
   `0.5` in the grid and the original inputs and formula in the formula bar.
   In D1:E3 enter headers `Name` and `Score` followed by `Bea` with `8` and
   `Ada` with `3`. Select D1:D3 and choose **Sort ascending**.
   Keep the expanded range and mark **First row is a header**. Check that
   both names keep their scores. Drag a column divider and check that the
   width saves on release. Double-click the divider to fit the values.
   Undo and redo the resize. Insert a row and undo it. Copy A1:A2 to B1:B2
   and check the number formats and fill. In F1, type `=SUM(`, drag from E2
   to E3, then widen column E. Check that the range highlight widens and
   the caret stays in F1. Type `)` and press Enter. Check that F1 shows 11. Filter D1:E3 by
   name, check that F1 still shows 11 and clear the filter. Repeat with
   **Save in workbook**, reopen the file, check the hidden row and clear
   the saved filter. Copy D1:E3 and choose **Transpose** at D5. Check that
   the names run across the first row and Undo removes the entire paste.
   Preview D1:E3 with Ctrl+P and check that **Selection** excludes F1.
   Select D1:E3 and insert a chart titled `Scores`. Right-click the chart and
   check for **Position chart** and **Delete chart**. Press Escape, drag the
   chart's move handle and release it. Reopen the workbook to verify
   the order, width and chart position. On a new sheet, enter 8 and 3 in
   A1:A2. Use **Named ranges** to name that range `Scores`, then check
   that `=SUM(Scores)` in B1 gives 11. Rename the range to `Points` and check
   that B1 still shows 11 and its formula now uses `Points`. Leave `=SUM(A1`
   unfinished in B2 and verify that B1 stays at 11. Double-click the column
   divider, correct the formula with **Edit formula** and save.
   Select C1:C2, open **Data** and use **Dropdown** to
   add `Ready` and `Done` on separate lines. Choose `Ready` in C2, reload and
   check that the value and both choices remain.
4. In Slides, type `Formatting check` in the title box and `Body text` in the
   body box. With the cursor in the title, use Ctrl+I or Cmd+I. Set the font
   size to 48 with Enter, choose a text color and select **Align right**.
   Choose **Text box**, check that the placeholder disappears on focus and
   type a two-line caption with Enter. Drag its edge and check that Undo
   restores its position. Open **Shapes**, choose **Draw** beside the rounded
   rectangle and drag on the slide. Check its position and size, drag the diamond to
   adjust its corners and pick a **Shape fill** swatch. Switch to **Gradient**,
   add a stop and change its opacity. Apply and undo the change. Insert a second
   shape and move it so you can select each. Use Shift-click
   to select both. Use **Align objects**, drag the selection while holding Alt
   and check that both objects move without snapping. Check placement and
   title formatting in **Present**. Press Escape to return. Select a third
   object, choose **Align objects** and distribute horizontally. Undo and
   check all three positions. Use **Insert chart** to paste a small table
   from Sheets. Choose **Ocean** under **Theme colors**. Reopen and check
   the chart colors and values. Add speaker notes and open **Presenter view**.
   Verify the notes stay off the audience display. Advance from either
   window and close the audience window to return to editing. Open the arrow
   beside **New slide**, choose **Comparison** and check its five editable
   fields. Type a title and check that Undo is available. Right-click its
   thumbnail and choose **Duplicate slide**. Check that the copy appears
   immediately after it. Check that Undo removes the copy and Redo restores it.
   Focus a thumbnail and check that Ctrl+D duplicates that slide.
5. At 390 and 320 CSS pixels, use the arrows at each end of the ribbon to
   reach both ends of the strip. Tab through the controls and check that
   focus stays visible. In Word, check the highlight and spacing pickers and
   edit a narrow table cell. Check that Excel keeps its cell selection and
   Slides keeps its active paragraph while you scroll the ribbon. Open the
   slide layout gallery and check that it fits on screen.
6. Choose **Save** and wait for confirmation. Use **Back** and reopen each
   file to check the edits. For desktop rendering, open the saved files with
   the library's Office open buttons on Windows.
7. In a disposable copy, switch the browser's network settings to **Offline**.
   Change a paragraph, cell or slide title. Open **Review local edits** and
   compare the draft with the original saved text. Check that the copied text
   and downloaded file both contain the draft. Close the dialog and check
   that the draft is still editable. Restore the network connection.

If two accounts have access to a file, open it in separate signed-in browser
profiles on the same host. Check that **Also here** lists the other account.
Select text in a Word paragraph, edit a table cell, drag over several worksheet cells or select a
slide object. Check that the other profile shows a marker in the matching
color. Choose the first account in **Also here** to reveal its position.
Repeat with WebSockets unavailable and allow one check-in for movement.
Save an edit in one profile and check that the idle editor refreshes. Hide the
other tab and check that its entry disappears. Show it again and check that it
returns.

For a preservation check, use desktop Office to make a Word file with exact
line spacing, an Excel file with a custom number format such as `0.0000` and
a PowerPoint file with a picture and a text paragraph with mixed font sizes.
[Import the files](demo-library.md#import-existing-files). In the browser, edit
the Word text, bold the Excel cell and change only the slide paragraph's
alignment. Save and reopen in desktop Office. Check that the exact spacing,
custom number format, picture and mixed font sizes remain.

## Performance measurements

Performance projects live under `benchmark/`. Correctness assertions live under
`tests/`, while each benchmark still rejects failed operations and invalid results.
See [list measurements](list-performance.md),
[active Office user capacity](office-performance.md) and
[isolated allocation measurements](allocation-measurements.md).

Run one diagnostic suite per process to compare peak resident memory across
revisions. The process peak includes setup and warmup and excludes database
servers. Managed allocation measurements include other work in the process.

```sh
dotnet run -c Release --project benchmark/CellBridge.Benchmarks -- --perf-suite macro
dotnet run -c Release --project benchmark/CellBridge.Benchmarks -- --change-feed pg
```

`--perf-suite` accepts `macro`, `onenote`, `lists-pg`, `lists-sql`, `web` or
`all`. The file workloads count bytes opened and submitted through the content
store, including repeated reads and deduplicated writes. `--change-feed`
accepts `pg`, `sql` or `all` and checks ordered delivery with one and 12
pollers. These diagnostics measure service and provider calls. Only the HTTP
cases include request handling.

### Two-host OCS load

Run each provider separately with Docker available. Aspire starts a disposable
database and Redis. The SQL Server run uses the Developer edition described
under [SQL Server engine checks](#sql-server-engine-checks). Leave memory for
the database, the two hosts and the client workload. An engine allocation
failure can interrupt a run even after the database passes its health check.

```sh
dotnet run -c Release --project benchmark/CellBridge.Benchmarks -- --ocs-load pg 20
dotnet run -c Release --project benchmark/CellBridge.Benchmarks -- --ocs-load sql 20
```

To compare a revision that predates the diagnostic, extract that revision
with `git archive` under `artifacts/tmp/`. Copy the same `OcsLoadDiagnostic*.cs`
files and the `--ocs-load` dispatch from `Program.cs` into its benchmark
project. Use the same processor count and number of rounds for both builds.
Alternate the build order between pairs of runs. With more builds, rotate
their order so each runs once in each position. Check that each run ends
with the verified revision and both streams for every participant.
Report interrupted runs separately. Remove the extracted tree when the
comparison is complete.

The last argument sets the number of rounds for each concurrent phase. It
defaults to 8 and accepts 1 through 24. Two Kestrel instances use separate
connection pools, shared protection keys and a common public origin. Each
host admits 26 concurrent requests for this test. Simulated clients use SOAP
to join coauthoring and discover the OCS endpoint, then send framed HTTP
requests to the other host. Each of the 52 participants fills its 64 receipt
slots and replays its oldest request on the peer before measurement.

The diagnostic times unchanged revision polls, single worksheet blob reads
and accepted updates separately. It also runs 50 concurrent revision polls,
50 concurrent blob reads and a mixed phase. Each mixed round starts 50
revision polls and two writers from the same revision. One edit must win.
The other writer retries against the accepted revision. Every client must
then recover the same two revision streams. These edits remain pending in
the room. The [RTC tests](#multi-host-rtc-checks) exercise SignalR delivery
through Redis separately.

Latency includes the loopback client and reply checks. Managed allocations
cover the entire process, including both hosts, clients and measurement code.
SQL counts include provider commands issued during each OCS request. A batch
counts once. Transaction API calls, background work and measurement queries
are excluded. Separate SQL probes measure the committed page data for 16
accepted updates. Each probe follows one writer and 50 concurrent polls
before the next write can replace any pages.
See [OCS costs](office-operation-costs.md#office-collaboration-polls-and-updates)
for the byte accounting and comparison.

### BenchmarkDotNet

Use the standard BenchmarkDotNet entry point to list or run all maintained cases:

```sh
dotnet run -c Release --project benchmark/CellBridge.Benchmarks -- --list flat
dotnet run -c Release --project benchmark/CellBridge.Benchmarks
```

BenchmarkDotNet searches below the solution directory for each benchmark project.
If it reports multiple matches, check for extra project copies in ignored folders
such as `artifacts/tmp/`. Keep temporary copies of the benchmark sources outside
the solution directory while running these commands.

The unified parent process starts one disposable PostgreSQL environment through
Aspire, passes connections to BenchmarkDotNet's child processes, and disposes it
after the run. Measured child processes do not host Aspire health checks or
telemetry. Each case resets its test data before use. Preparation and result
checks run outside the measured method. A Dry job checks
setup and cleanup but does not provide reliable performance numbers.
The performance workflow runs the BenchmarkDotNet suite weekly and on manual
request. Its benchmark artifacts expire after 14 days.

NBomber runs all provider and HTTP load scenarios through the same entry point:

```sh
dotnet run -c Release --project benchmark/CellBridge.Benchmarks -- --load-test --config benchmark/CellBridge.Benchmarks/load-smoke.json
```

This bounded configuration covers Lists provider/HTTP and document memory,
PostgreSQL, filesystem and HTTP workflows. It checks execution, not capacity.
NBomber owns load scheduling, warm-up, statistics and thresholds. Aspire owns
PostgreSQL, disposable databases, setup, test account and WebDemo. Scenario initialization prepares test data. HTTP scenarios
use normal cookie authentication and CSRF protection. No separate machine,
manual database or running development app is needed.

The performance workflow runs both BenchmarkDotNet and this load check weekly
and on manual request. Reports expire after 14 days. See
[list measurements](list-performance.md#load-tests) for configuration, license
requirements and result limits.

Document load scenarios retain full, changed-full, delta, delta-chain and reviewed
capture requests, identical retries, change queries, graph retention and download
checks. HTTP request construction uses owned-provider reads in a separate step.
It is not a complete Office client emulator. Final probes run outside load timing;
preparation, retry and inspection steps remain visible in workflow timing.
Detailed correctness assertions remain in the test projects.

Use supported storage limits and do not interpret quota rejection as a successful
save. Larger retained graphs and multiple clients need separate qualification.
The [storage guide](storage-providers.md#limits-and-qualification) describes limits.

## Connect the Windows laptop through Tailscale

Install Word and Tailscale on Windows. Sign in to Tailscale on both client and
development machine using the same tailnet; enable tailnet HTTPS if prompted.
[Tailscale Serve](https://tailscale.com/docs/reference/tailscale-cli/serve)
provides HTTPS restricted to that tailnet.

Inspect existing listeners before choosing a port:

```sh
tailscale status
tailscale serve status
```

Use the machine's full `*.ts.net` name and a free HTTPS port. Start Aspire with
that origin and server capture enabled:

```sh
export Parameters__PublicOrigin='https://dev-machine.example.ts.net:8444'
export Parameters__WireCaptureDirectory="$PWD/artifacts/office-wire"
aspire start --isolated --apphost src/CellBridge.AppHost/CellBridge.AppHost.csproj --non-interactive
python3 tools/testing/tailscale.py --https-port 8444
tailscale serve status
```

The development AppHost uses a volume that retains data between runs. Integration
fixtures own separate disposable databases.

The helper waits for WebDemo, discovers the current HTTP port and verifies the
configured public origin. It refuses unrelated listeners and tries noninteractive
sudo if the daemon denies access. Rerun it after restarting isolated Aspire,
whose ports change. The library, sign-in, documents and SOAP share
`https://dev-machine.example.ts.net:8444`.

### Keep server capture enabled

Shell exports last for the shell session. To retain the capture setting across
restarts, add an absolute directory to ignored `src/CellBridge.AppHost/apphost.settings.json`:

```json
{
  "Parameters": {
    "WireCaptureDirectory": "/absolute/path/to/CellBridge/artifacts/office-wire"
  }
}
```

Restart Aspire and verify a SOAP request creates request/response/summary files.
Test fixtures skip this file and user secrets, disable server capture and
remove the SharePoint capture process before starting. Remove
the setting when finished.

Keep routes at their original roots. The host accepts forwarded HTTPS/Host
headers from trusted loopback proxies. Tailscale headers do not sign users into
CellBridge. [Provision local accounts and grants](authentication.md#first-setup).
For revocation tests, use a document owned by the operator and grant Write to a
different writer; owners retain Write.

From Windows, check HTTPS using its normal trust store:

```powershell
Invoke-RestMethod https://dev-machine.example.ts.net:8444/health
```

## Run real desktop Word

Use a logged-in Windows desktop. Open Word once to finish account/first-run
setup, then close every Word process. Copy `tools/testing/word-smoke.ps1` to the
laptop or use a checkout.

Privately set `CELLBRIDGE_INTEROP_COOKIE` and `CELLBRIDGE_INTEROP_CSRF` from a
signed-in creator account for the script's HTTP creation/verification calls.
Include the paired antiforgery cookie and a token issued after sign-in.
These credentials are separate from [Office's sign-in exchange](authentication.md#desktop-validation),
which must work against the same origin. Keep credential values out of reports
and command arguments.

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy RemoteSigned `
  -File .\tools\testing\word-smoke.ps1 `
  -BaseUrl https://dev-machine.example.ts.net:8444 `
  -OutputDirectory .\artifacts\office-laptop-01
```

The script checks local Word COM startup/cleanup before creating a remote file.
It creates a blank DOCX, opens its URL and makes two edits/saves by default.
Use `-Edits` for one to ten edits. After every save, it independently downloads
the DOCX and checks every marker in `word/document.xml` plus a changed ETag.
It retains snapshots and SHA-256 hashes, then starts a new Word process to reopen
and verify the edits. Reports include build, phase, preflight result and timings.

The wrapper owns one Word PID, refuses existing Word processes and enforces a
five-minute timeout. It preserves trust settings and restores the background-save
preference. Relative output paths follow PowerShell's current directory.
`RemoteSigned` applies to its worker only; persistent policy is unchanged.
Use `Unblock-File` for a downloaded script if needed and keep the desktop
visible for dialogs. See Microsoft's [Office automation guidance](https://learn.microsoft.com/en-us/office/client-developer/integration/considerations-unattended-automation-office-microsoft-365-for-unattended-rpa).

### Verify the server save

Copy `word-result.json` back and combine it with server captures:

```sh
python3 tools/testing/verify_office.py \
  --capture artifacts/office-wire \
  --word-result artifacts/office-laptop-01/word-result.json \
  --output artifacts/office-laptop-01/verified.json
```

A zero exit code requires successful laptop flags and a matching binary
file-content `PutChanges`. HTTP/SOAP success alone is insufficient.
The verifier matches at least one save; it does not independently correlate each
edit or compare server-download hashes. Keep per-edit snapshots and captures
when checking multiple saves.

Server `.summary.json` files are emitted only with capture enabled. Unique
document names distinguish runs. `Documents.Open` can choose a different
transport from a manual `ms-word:ofe|u|` launch. If one works and the other fails,
compare both captures before changing protocol responses.

### Cleanup

Finish the laptop session, remove only its Serve listener and stop Aspire:

```sh
tailscale serve --https=8444 off
aspire stop --apphost src/CellBridge.AppHost/CellBridge.AppHost.csproj --non-interactive
```

The named PostgreSQL volume retains documents and accounts.

## Turn a desktop run into replay fixtures

Keep the Office build, edit steps, initial/saved files and matching SOAP/MTOM
request/response captures together in ignored output. Decode each binary Cell
payload and sanitize document text, usernames and embedded metadata before
committing a reviewed fixture. Preserve references consistently.

Replay with a fresh document's actual resource ID, leases and storage index.
Use each accepted response's storage index for the next save, as
`CapturedSaveTests` does. Keep the starting graph and preceding saves because
changed file parts can reference earlier revisions.

Assert protocol outcomes, materialize the final file independently and compare
it with the captured server snapshot and edit markers. Add retry/restart cases
after the ordinary sequence works. The [capture guide](capture-kit.md) covers
extraction and validation.

## Further coverage

The native fixtures and replay tests execute without Office. PowerShell stand-ins check
wrapper logic; real COM tests need an interactive desktop. A scheduled Windows
test should use "Run only when user is logged on".

Use a desktop run when changing Office discovery, framing, locks, knowledge or
upload behavior. Fixed replays cannot observe a client's response to changed
server behavior. Two-host HTTP tests exercise storage/locks;
[client coverage](interoperability.md#client-coverage) tracks desktop coauthoring
and other unverified scenarios.
