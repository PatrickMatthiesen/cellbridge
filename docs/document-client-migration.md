# One document API for CellBridge clients

The user CLI, MCP and browser editors should share document operations and use
one document store. The host remains responsible for authorization. The
administration tool stays separate. This plan covers a phased beta migration.

## Local preview

The CLI uses `IWordReviewSession` for listing, accepting and rejecting Word
changes. Native connects to `/api/word/{id}/revisions`. Office uses the
document URL. The two providers have separate version tokens. The browser
and MCP call the same Word package code, with their own authorization and
session handling. The CLI supports both backends for
[`excel execute` and `powerpoint execute`](demo-library.md#execute-typed-excel-and-powerpoint-commands).
Interactive Excel and PowerPoint sessions use Office.

The preview changes the save path for `/api/word/{id}`, its revisions
route, `/api/workbooks/{id}` and `/api/slides/{id}`. These endpoints use
the in-process coauthor adapter. The server rejects stale writes. The browser
can reconcile independent edits after a confirmed conflict. Visible browser
editors receive saved-version changes over a WebSocket and refresh when idle.
While connected, each tab renews its lease over HTTP every ten seconds without
fetching the document. Without a WebSocket, the editor checks for changes over
HTTP about every five seconds and backs off after failures. It reports a
pending update while a local draft or save is in progress. Desktop Office
cursor updates and automatic refresh remain separate work.

Browser presence lists other authorized browser users by their display names.
The browser can also share the current cursor or selection and jump to a peer
on the same saved version. Forward same-origin WebSocket upgrades for the
editor API's `/presence/live` route to see movements between version checks.
The regular HTTP checks still work without WebSockets.
Each host process tracks presence separately for each editor route and document
generation. Keep an editor's requests on the same process. Collaborators must
reach the same process to see each other. Hidden tabs try to leave, and
entries expire after 20 seconds without a check-in or sooner at sign-in expiry.
Visible tabs recheck the saved version on reconnect. A changed scope, such as
after a host restart, requires reopening the document. Copy unsaved edits first.

The local tool package runs on the portable .NET target. It loads a separate
Windows component for personal OneDrive sign-in with `--wam`. See the
[CLI guide](demo-library.md#build-and-install-the-document-cli).

## Contracts

* Put format operations in a reusable library. Start with Word review. Expose
  typed reads and changes with stable resource identity, opaque base version,
  operation identity, capabilities and explicit outcomes. Keep browser limits
  and UI state out of the general contract. A Word body block index includes
  tables. A client paragraph index excludes them. Never translate by index
  alone. Use a scoped revision ID and validate the target against its base.
* Use the same command model through a native JSON provider and an Office
  provider. The native provider uses authenticated CellBridge endpoints and
  resource GUIDs. Office uses the existing document URL and session transport.
  Bind credentials to a configured origin and provider. Never fall back across
  providers or follow redirects with credentials. Derive hosted authors from
  the actor. Preserve browser CSRF and reject unauthorized writes on the server.
* Advertise support per document and operation. Unsupported actions fail before
  mutation. Do not equate transport support with document editability. Preserve
  Office sync, pending proposals and uncertain save outcomes. Never blindly
  replay a write. Reopen after an unknown outcome. Require persisted receipts
  before offering cross-request retries.

## Migration order

1. Start a packable user tool named cellbridge based on the emulator. Keep
   protocol scenarios and watch independent under simulate and diagnostics.
   Preserve existing Office operations, portable builds and Windows personal
   OneDrive WAM restrictions. Test packaged installation and CLI dispatch.
   The previous OneDrive check does not qualify SharePoint Online.
2. Share Word review reads and commands across the editor, CLI and MCP. Start
   with listing, accepting and rejecting tracked changes. Use the existing
   editor authentication policy on a separate typed review route under the
   configured prefix. Keep the document logic
   usable without WebDemo. Provide JSON output and scriptable failures.
3. Replace ordinary browser host locks with coauthor commits. First use the
   existing in-process participant under the request actor, with bounded
   lifetime and cleanup. Bind the session to the authorized resource and
   generation. Verify the base against the actual session snapshot before
   applying an operation. Commit against that snapshot and check the outcome.
   Fail closed on any mismatch. Never retry by acquiring a whole-file lock.
   Retain host locks for explicit file replacement and restore where required.
4. Introduce targeted operations for each format. Merge disjoint changes only
   when stable targets and base data prove safety. Otherwise return conflict
   with local drafts intact. Keep strict version checks for full projections.
   Reuse Excel cell merging and preserve formula bindings. Preserve PowerPoint
   fields and distinguish paragraph edits from shape replacement. Migrate
   remaining SDK and MCP methods incrementally. Add revision notifications
   after commit, with sync on reconnect. Keep the native contract independent
   of the in-process Office adapter.

## Gates

Run the same read, edit and reopen cases through both providers. Check reader
denial, actor attribution, stale versions, path reuse, expiry, lost responses,
concurrent same-target and disjoint edits, unsupported content preservation and
lease cleanup. Reopen downloaded packages independently. Keep the emulator
scenarios as protocol tests. Verify desktop Office alongside a distinct browser
user before claiming live interoperability. Use disposable fixtures and avoid
live cloud writes. Ship the beta packages together after package-only tests.
No database migration or second store is planned.

## First delivery and invariants

Keep the first shared implementation in CellBridge.Client. Expose a typed
Word review list and decisions to accept or reject. Browser, MCP and CLI
must address one review item by document, exact provider revision, body
block and revision ID. Resolve it again on that base before modification.
Keep SDK tokens opaque and provider scoped. MCP wraps revisions in handle
tokens. One-shot Office commands must check an externally supplied base
against the newly opened session before writing. Require a server-enforced
expected storage index at commit. Refuse review writes on unqualified Office
targets, including personal OneDrive. Use a persistent script session for
frequent Office edits while another writer is active.

The browser GET selects one authorized DocumentPackage. Its version identifies
the resource, lifecycle generation, revision and immutable root. At save,
reselect the authorized package, intersect the actor's access limit with
the resource and generation, and bind every in-process request to that ID.
Use the host's public origin and PathBase. Reuse MCP's expiry, bounded lease
and release rules without sharing a handle or retaining a browser credential.
Match the session file storage index and bytes against the selected root.
Prepare a single updated package. Commit with ExpectedStorageIndex, carry
the authorized generation and expected application revision through every
prepare attempt into DocumentPublicationRules.CheckFence at publication.
Use AcceptedSave.Package for the response version. Verify content against that receipt. Never attach a
later head version to earlier content. Test races during discovery, preparation
and commit, including same-path replacement and post-commit advancement.

The repository's atomic publication orders a save against revocation, lease
changes, restore and other writers. Check current authority and lock state
inside that transaction. If a revocation or incompatible lock wins first,
deny publication. If another save or restore wins, reject the stale base.
If the proposed write wins first, preserve its receipt. Exercise all three
orderings against an Office peer and a legacy file replacement.

Keep multi-sheet writes atomic. Never loop over per-sheet commits. After a
409 response, the browser compares its original view, the draft and a fresh
authorized view. Require matching `mergeScope` values before comparing the
edited paragraphs or cells. The scope identifies the document generation
and structure. It grants no permissions. Submit a combined edit at most once
with the fresh version and antiforgery token. Keep review decisions bound to
their original revision. Stop on overlapping edits or a second conflict.

A confirmed conflict has no effect. A retained pending proposal can retry only
the original bytes and identity in the same session. If the response was lost
and a retry fails with HTTP 401 or 403, restore access for the original user
and retry the pending proposal. Loss of an acknowledgement
without such a proposal leaves the result `OutcomeUnknown`. An acknowledged
Office upload can return `AcknowledgedButUnverified` if verification fails
or `ContentMismatch` if a full readback finds different content. In all
three cases, stop automatic saves, keep drafts, reopen and reconcile.
A request ID alone never proves a commit. Do not retry
unsafe HTTP requests. Cross-request replay remains unavailable until persistent
receipts bind actor, resource, generation, operation and payload digest.

For native access use a configured HTTPS host and explicit route prefix.
Start with explicit WebDemo user login and the same antiforgery cookie and
header as the editor. Never send a login to a URL read from a document.
Bearer support requires a host-configured user scheme with verified issuer,
audience and scope. Do not assume the MCP audience works.
Keep WAM exclusive to the existing personal OneDrive origin. No automatic
provider detection or credential fallback.

Pack the CLI separately from library layout checks. Validate tools entries,
command name, packaged dependencies and installed execution in clean tool
directories. Test portable and Windows artifacts independently. Never publish
a portable-only build as WAM capable. Preserve the existing source-based
Windows command until the installed broker path is proven. Release is gated
on both operating systems. No publication is part of this migration.

Derive a reusable participant ID per host instance, actor subject, resource
and generation using a process-private random key. Serialize the participant's
entire join, commit and release with a bounded set of gates. Never let a
caller choose that ID. A different host instance gets its own ID so delayed
cleanup cannot evict another host's session. Fail closed on capacity errors.
Do not retain a credential or skip reauthorization between saves. Test over
128 sequential saves while another actor stays joined. Keep the existing
participant limit. Test parallel tabs, cancellation, host restart and expiry.
Release does not reclaim a departed ID while the schema session lives.
For the first beta, budget one ID per writer per host incarnation and fail
closed at capacity until that session ends. Before rolling multi-host rollout,
require a stable host slot with an exclusive incarnation lease and reject
stale cleanup by lease generation. Verify turnover under a persistent peer.

## Cutover and acceptance

Steps 2 and 3 ship together. Enable the native review write command only
after the coauthor tests pass. No fallback to a host lock. Keep all other
existing browser documents on their current path until their cutover gates
pass. Return 423 for exclusive or incompatible locks. Test revocation during
commit and ensure host cleanup succeeds even when the actor loses access.
Use the exact accepted package for the new version and content, never the
latest head. Bound request size, graph memory, duration and cleanup. Measure
autosave throughput and retention against both SQL providers before rollout.
Desktop refresh requires separate RTC evidence.

The CLI selects --backend office or --backend native. Existing protocol
commands default to office. New review commands take an explicit backend.
Use --json for machine results on stdout, diagnostics on stderr. Exit 0 on
success, 2 for usage, 1 for other failures and 130 on cancellation. Report
conflict, unavailable base, unsupported and uncertain outcomes distinctly in
JSON. Keep existing interactive and script behavior. Update solution, docs
and script callers together. Verify the installed tool separately in CI
before adding it to the common beta publication workflow.

Use an explicit native server base and editor route prefix with a GUID,
never a caller-supplied redirect. Native v1 uses only cookie plus CSRF.
Reject mixed credentials and cross-origin redirects on both providers.
A future separate bearer policy must reject cookie mixing. Derive hosted
comment authors from the authenticated actor, including MCP. Use the same
field, range, signature and protection guards for every provider of a migrated
command. Block further format migrations until protected and signed fixtures
pass on both providers. Keep earlier Office operations separately documented
until their guard coverage is established.
