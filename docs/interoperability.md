# Protocol support and compatibility

CellBridge implements the desktop Office editing protocols described by
[MS-OCPROTO, MS-FSSHTTP and MS-FSSHTTPB](protocol-version-decision.md#authorities).
This page lists the implemented operations, remaining gaps and tested clients.

## Protocol parity

### Implemented behavior

Office discovers and downloads documents over HTTP. Editing requests go to
`/_vti_bin/cellstorage.svc` as SOAP with inline binary data or MTOM attachments.
The server resolves the document, checks access and executes the requested
operations.

| Feature | Implementation |
| --- | --- |
| Read/write permissions | Binary `QueryAccess` reports the caller's access. |
| Read changes | `QueryChanges` supports repeated and mixed file, metadata and editor queries with independent knowledge/errors and one shared data package. Explicit binary targets override the SOAP default. Mapped file-cell scopes follow current dependencies; manifest/cell-change inclusion, filtered knowledge and whole-cell rounding are supported. |
| Save changes | `PutChanges` resolves changed and retained file parts, validates the selected ZIP and checks for stale or conflicting updates. Complete application metadata graphs publish atomically with key-level coherency. Requested applied-index entries are returned and preserved in stored receipts. |
| Editing presence and locks | `Coauth`, `EditorsTable`, `SchemaLock`, `ExclusiveLock`, `LockStatus` and `AmIAlone` manage sessions and locks. |
| Coauthor transition discovery | MS-SHDACCWS `IsOnlyClient` reports whether a transition is pending, using the persisted tracker and current read authorization. |
| Document information | `WhoAmI`, `ServerTime`, `GetDocMetaInfo` and `GetFileProps` return identity and current file information. `GetVersions` and `Versioning/GetVersionList` report servable history. |

File content, application metadata and editor presence have separate synchronization
partitions. File saves update the content partition. Editor queries return current
participants with immutable identities for each distinct editor stream;
binary application-metadata queries return persisted opaque graphs and scoped knowledge.
See [complete uploads and metadata](application-metadata.md) for publication and retry rules.
SOAP dependencies determine which subsequent operations execute.

### Known limitations

- Bounded QueryChanges responses use `MaxDataElements` as a byte threshold for
  starting partial delivery. A page includes the complete element that crosses
  the threshold, even when the first element is larger. The independent server
  response limit still applies. Partial responses return `PartialResult` with
  knowledge for delivered or already known elements, plus filtered-out knowledge
  only when requested. Clients continue by sending that knowledge in another query.
  The final page returns the storage index. Each query selects
  the current graph; the sequence does not pin one revision. Follow-ups use stored
  immutable identities and recheck authorization, without a process-local cursor.
  Whole-cell rounding and knowledge that cannot identify partial progress
  return explicit errors when a complete response cannot fit the page. Fragmented
  element downloads remain unsupported. Native Word complete-element download
  continuation has been verified. Native Excel and PowerPoint download
  continuation remain unverified.
  The [request specification](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttpb/5b8d1d29-0adf-4b29-b3d1-1a1fe8590642)
  permits fragments without requiring them. Complete-element continuation does
  not depend on fragment range acknowledgements.
- Uploads marked partial, staged uploads spanning multiple requests, alternate coherency
  modes and buffered or coalescing metadata writes are unsupported. Ordinary saves can
  still reuse unchanged file parts. Complete saves accept `MultiRequestPutHint`
  as a coalescing hint. Unsupported partial operations do not cancel independent
  operations in the same binary request.
- Historical queries accept numeric versions and the compact version-token form
  observed from Microsoft 365 16.0.20527. Other token formats, unmapped cell scopes,
  waterline-only query controls and some filters are unsupported. Optional unsupported filters fall back to
  more data. CellBridge returns an error when `FailIfUnsupported` permits failure.
- Mixed and repeated queries deduplicate immutable elements. A later failure
  preserves earlier payloads and save acknowledgements. Metadata starts as a
  storage-index-only response until a complete graph is uploaded. The document
  service reads and publishes opaque graphs with both InMemory and PostgreSQL.
- `QueryKnowledge`, `QueryRawStorage`, `PutRawStorage`,
  and `QueryDiagnosticStoreInfo` are unsupported. These legacy enum values are
  outside the current normative four-operation inventory.
- SOAP Rename, Properties enumeration/retrieval, history listing/download and
  graph-aware restore are implemented. [Revision history](revision-history.md)
  documents retention, retry guarantees and remaining reference/desktop gates.
- Lock conversions and transition acknowledgement are implemented with persisted
  coauthor membership. Native desktop transition behavior still needs qualification.
- The generic graph resolver has capture/restore codecs. File saves can
  resolve inherited objects and declared BLOBs by identity, keeping object
  partitions and cells separate. Complete application metadata graphs are persisted
  atomically. The [OneNote adapter](onenote-online.md) supports notebook
  discovery, scoped reads and staged page synchronization. Native coverage is
  limited to the cases below.
- Automatic graph pruning is disabled. The host retains graph and save identities
  and rejects growth at its [storage limits](storage-providers.md#limits-and-qualification).

`AllocateExtendedGuidRange` is implemented for counts 1 through 100000 with a fresh
UUID namespace per allocation. Concurrent hosts need no shared integer counter.
Zero/oversized requests return an explicit unsupported error. Allocation requires
write access and does not change content or retained graph state.

Binary ClientAndPlatform identity is supported alongside GUID identity. Optional
binary target selectors independently route each operation to a known partition,
overriding the SOAP default. Unknown selectors return explicit errors. See the
[requirements ledger](protocol-requirements.md) for normative applicability,
implementation evidence and remaining audit gates.

SharePoint lists and search are outside the project's scope.

Scoped multi-cell queries include the selected index/manifest, required ancestor
records and current referenced cells, with bounded traversal that permits cell
cycles. They exclude unrelated cells and detached history. Scoped knowledge
uses waterline zero because it does not establish complete partition possession.
The cell-dependency interpretation follows the [Cell ID filter model](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttpb/65b2e89a-9c3f-4263-b8d2-99e59691b11e)
and has synthetic coverage; specialization of the separate filter wire objects
still uses the documented fallback. The obsolete in-memory root control is not
a new serialized query argument.

Self-contained legacy file graphs retain their existing reconstruction path.
Strict scoped resolution can reject incomplete unused ancestry in those graphs;
only that query receives an unsupported error. Storage corruption and I/O
failures remain distinct. Each query's byte constraint applies before package
union; the union also has a server byte budget. Unscoped/single-cell
queries verify the selected index and manifest before reading unknown payloads,
so fully known queries read these two scope records but no file/object/BLOB data.
Explicit multi-cell scopes currently load the retained graph for validation even
when client knowledge is complete. Reducing those reads is performance work #33.

## Client coverage

| Client or scenario | Coverage |
| --- | --- |
| Word open, save and reopen | Remote saves and reopen tested, including repeated manual tests while signed in. |
| Word permissions | Manual sign-in, writer saves, reader read-only open and Write revocation while editing tested. |
| Excel save and reopen | Authenticated desktop saves and reopen tested on the current PostgreSQL host. Captured saves also run in automated replay. |
| PowerPoint save and reopen | Manually tested, including complex Copilot-generated slides. |
| OneNote | Desktop OneNote created sections and pages, synced an offline edit, a picture and an attached file, then reopened saved content after web restarts. Separate WebDemo runs verified Office forms sign-in and native Microsoft Entra sign-in. Two Windows computers on one account exchanged saved pages and a fresh client session read them after restart. See [tested scope](onenote-online.md#tested-scope). |
| Macro-enabled containers | Word, Excel and PowerPoint saved and reopened DOCM, XLSM and PPTM with and without VBA. With [supported unsigned projects](macro-enabled-office.md), independent downloads confirmed two consecutive edits per file and byte-identical VBA parts. |
| Desktop and browser editor API | DOCX, XLSX, PPTX and XLSM retained edits from both writers on fresh desktop open. The test exercised the editor HTTP API and a loopback host with separate test identities. |
| Microsoft Entra authentication | Browser sign-in, native Excel open, edit and save, and native OneNote open, save and reopen. Native Word, PowerPoint and multi-client Entra editing lack complete desktop coverage. |
| Native Version History | Word, Excel and PowerPoint 16.0.20527 listed persisted revisions, opened older content and restored it as a new revision. Fresh processes repeated listing and historical open after server restart. |
| Blank Office file creation | Automated package checks. |
| Two service instances | Automated identity, shared lease and protocol routing checks against one database. |
| Two Word desktop clients | Distinct accounts exchanged paragraph changes in both directions, including receipt while idle. Concurrent offline paragraph additions survived reconnect; one client needed manual Save to recover. |
| Two PowerPoint desktop clients | Distinct accounts preserved slide 1 and added slide 2; the first client received the new slide while idle. |
| Two Excel desktop clients | Distinct accounts edited concurrently with AutoSave and exchanged cell values and remote selections. Participant names remained unresolved. |
| Large files and production concurrency | Not qualified. Synthetic benchmarks measure provider behavior. |

### Mixed-client saves

On a PostgreSQL-backed HTTPS host, the native app saved first. While the
file was still open a second writer edited a separate paragraph, cell or
shape using the browser editor API. After a server restart, fresh native
processes and independent downloads showed both edits. Word displayed an
incoming edit while open. Excel replaced its open workbook object and the
new object showed the incoming value. PowerPoint showed the change after a
manual save. The exercise did not verify idle refresh in PowerPoint, two
overlapping writes to the same location, browser UI behavior or sign-in.
See [browser presence](mixed-presence.md) for participant visibility.

### Tested scope

Native tests cover Microsoft 365 Word, Excel and PowerPoint 16.0.20527 on
Windows x64 and ARM64 with distinct CellBridge accounts and a PostgreSQL-backed
HTTPS host. The tests verified two-desktop AutoSave coauthoring in all three apps.
Independent server downloads retained both editors' changes. Word cursor indicators
and Excel remote selections appeared. Participant names remained unresolved in
the distinct-account tests.

Version History tests used one Windows desktop and one account. Each app listed
persisted revisions, opened older content and restored it as a new revision.
Downloads verified the restored bytes and retained revisions after a server
restart. Fresh Office processes repeated listing and historical open.

Word outage tests preserved separate paragraph additions from both editors;
one client needed manual Save to recover. An iPhone edit reached both open
Windows clients and a server download.

Native Word requested replacement RTC tickets before expiry in a short-lifetime
test. Native Excel continued saving after more than one normal ticket lifetime.
The Excel result establishes continued file saving, not RTC renewal. Recovery
after missed renewal remains untested.

These tests do not establish compatibility with other Office builds, reliable
cold startup across all three apps, same-content conflict resolution or
production concurrency. See the remaining work below.

## Real-time collaboration

The RTC service keeps the desktop ASP.NET Core SignalR endpoint and implements
the captured Office iPhone SignalR 1.4 WebSocket subset on the same session
store. Both transports share ticket checks, participant permissions, presence,
notifications, revocation and Redis fanout. Both transports accept the
captured Excel channel-3 client classifications: desktop `0` and iPhone `2`.
Notifications require write access and retain their field and sender checks.
The local and Redis stores also accept version-2 Excel notification envelopes
with `ClientType` 0 or 2. Inner `PresenceType` 2 and 5 through 10 use outer
channel 3; inner type 3 uses outer channel 8 without requiring `SL2`.
The inner type and outer channel are separate values. Supported envelope fields
are checked before relay:

| Inner type | Required metadata |
| --- | --- |
| 2 | Nonzero GUID `GeneratedXluid`, Int32 `CollabMode`, boolean `OcsCapable` |
| 5 | Nonzero GUID `FullSaveId` |
| 6, 7 | Nonzero GUID `ClientId`, UInt64 `SavRev` below the all-ones sentinel |
| 8 | Nonzero GUID `ClientId` |
| 9 | Nonzero GUID `Nsv` |
| 10 | Opaque metadata; the checked sender establishes the family, but its metadata key remains unresolved |
| 3, on outer channel 8 | UInt32 `SeqNum`, nonempty string `SessionId` |

Additional metadata, including revision and blob objects, remains opaque and
travels in the original payload string. All payloads remain JSON objects with
no duplicate properties, at most 64 KiB UTF-8 and depth at most 16. Supplied
`A`, `clientId` and `Cid` identity fields in these envelopes must match the
ticket. Excel's capitalized `ClientId` is native notification metadata, not a
replacement for the ticket's authenticated sender. Relay still requires Write
and an owned editing lease for that same RTC client. Rooms remain isolated by
document and lifecycle generation. Existing `A`-bound channel-3 messages and
channel-8 `SL2` messages retain their existing contracts.

Channel 4 still accepts only exact `{Id,TD}` latency reports and acknowledges
them locally. The checked Snowfall RTC library names outer 4 as persisted
content, but the checked Excel JSON writer fails for inner type 4. This evidence
does not establish a second supported channel-4 JSON schema. The captured
channel-14 notification contract also remains unchanged.

These envelope families follow checked Snowfall Excel writer/sender instructions
and RTC channel dispatch, rather than a new live capture. They extend the
captured lifecycle schemas; automated delivery tests use synthetic metadata.
Loaded-module binding and native UI acceptance remain untested. Subsequent
server captures show channel-3 lifecycle/save notifications reaching peers,
but no separate unfinished-cell-text notification. Wet-content naming includes
lifecycle and revision messages and does not establish unfinished cell-text previews.
That feature needs a same-build Microsoft-hosted control and native tests of
typing before commit, Escape cancellation and Ctrl+Enter commit without moving
the selection.

The classic adapter supports the observed negotiate, connect, start, reconnect
and abort requests. It returns an
explicit error for unsupported invocations and does not implement long polling
or server-sent events. `CellBridgeOptions.EnableOfficeRealTime` defaults to
true. Set it to false to disable discovery and endpoints. WebDemo accepts
`Protocol:EnableOfficeRealTime=false`; AppHost accepts
`Parameters:EnableOfficeRealTime=false`.

RTC requires stored grants or an immutable versioned authorization policy so
that each delivery can check participants against one permission snapshot.
An ordinary asynchronous authorization provider and a legacy access evaluator
cannot supply those snapshots. Multi-host RTC requires Redis configuration for
the shared session store.

Automated tests cover classic WebSocket negotiation and messages, replacement
connections, host shutdown, and delivery through both session-store implementations.
A bounded native iPhone Excel run opened a workbook, saved edits to persisted
revisions and exchanged presence with desktop Core SignalR clients. That run
also showed loading and upload warnings, unresolved mobile participant names,
and desktop authentication failures that blocked RTC credential renewal.
Error-free synchronization and recovery after session expiry remain unqualified.
The OneDrive reference capture establishes the wire format; it does not qualify
the CellBridge implementation.

Classic negotiation permits two outstanding entries per participant and sixteen
per account on each host. Unused entries and disconnected reconnect tokens expire
after 30 seconds; active connections remain bound to their document-ticket expiry.

Discovery exposes storage and authoring headers and authenticated file metadata
through `PROPFIND` with `Depth: 0`. Resource IDs, replication tags, file sizes,
ETags and timestamps come from persisted metadata. Document and SOAP routes
use the same discovery profile and advertise only their implemented methods.
Presence is keyed to the authenticated client; payloads need not contain an
`A` sender field.

RTC does not publish file revisions or implement OCS or WOPI. The separate
MS-SHDACCWS `IsOnlyClient` operation reports pending coauthor transitions;
it is not the RTC transport. See [protocol profiles](office-protocol-profiles.md)
for the service boundaries and reference protocols.

## Experimental Excel collaboration

The [single-host OCS option](package-integration.md#experimental-excel-collaboration)
enables Excel `revStream` discovery. RTC still handles presence and client
notifications. A channel 4 report with a valid `Id` and `OnBehalfOfOcs=true`
requires write access. It does not publish a file or advance the room revision.

On Windows, two Excel 16.0.20729.20116 processes joined the same test workbook
through two loopback HTTPS endpoints with different CellBridge writers.
Excel omitted the port on a local RTC WebSocket handshake. The test host
matched the listener to the origin from session discovery. Configure
`PublicOrigin` with the public port for a single-origin deployment.
Both clients opened RTC WebSockets and displayed four edits before the host file
advanced from version 1 to 2. A second trial started from the saved workbook
and exchanged text, a number, a boolean and a clear. Reopening in a fresh
process showed the saved values. Two other trials with the same workbook on
different local ports ended in Office process crashes between join and the
first revision request. The cause remains unresolved. The successful trials
do not establish reliable startup across desktops or Office builds.

In a two-process PostgreSQL run, both Excel writers submitted changes
against the same room sequence. One writer received the intervening edit
and retried at the new sequence. Both clients displayed both changes before
the next file save. A fresh Excel process reopened the combined result.
After a host and database restart, the browser editor showed the same four
cell values and the downloaded workbook matched the pre-restart bytes.

In a separate single-host PostgreSQL test, Excel and an in-process editor
shared a workbook. Excel supplied the first checkpoint. The server applied
a later plain cell edit from the revision stream without a second workbook
upload. After both PostgreSQL and the host restarted, a fresh Excel process,
the editor API and the downloaded file showed the same values. The workbook
bytes before and after the restart matched.

With a 95-second test ticket, Excel requested a new access token about three
seconds before expiry. It kept the same session token and continued polling
without another join. A cell entered after the original expiry reached the
downloaded workbook. Recovery after a missed refresh remains unverified.

Word offered WPMv11, WPMv10 and `ocsb2` during an isolated negotiation test.
Word rejected a dictionary made only from the package members. PowerPoint
did not request an OCS session in the local trial. CellBridge omits OCS
discovery for both formats. Their saved changes and fresh-process reopens
were checked through the existing MS-FSSHTTP path.

## Remaining collaboration work

This inventory separates missing implementation from observed defects and missing
test coverage. It is not an exhaustive Office conformance audit.

| Area | Current gap |
| --- | --- |
| Participant names | Native Windows Excel cursor labels and the Word coauthor gallery resolved names in a same-account, two-desktop test after fixing EditorsTable storage-index mappings. Distinct-account labels and mobile clients remain unqualified. |
| OCS | Excel support is experimental and limited to a single host. Pending room changes can be lost before a checkpoint. Other Excel operations, Word WPM merging and PowerPoint revision formats remain unsupported. |
| Publication notifications | Missing integration: the RTC hub relays client notifications, but persisted file publication does not generate a server notification. |
| Multiple RTC hosts | Redis coordinates rooms and presence across hosts. Native Office behavior across multiple hosts remains unqualified; see [multi-host RTC](multi-host-rtc.md). |
| Ticket renewal and reconnect | RTC tickets last 20 minutes. Native Word proactively renewed tickets in a short-lifetime test. Recovery after missed renewal, disconnect and presence loss needs coverage. |
| Startup | Bounded admission queues absorb opening bursts. Reliable cold startup across all three apps needs broader coverage. |
| Typing and latency | Desktop tests verified saved edits and selection changes. Attempts to reproduce character-by-character delivery before a save have been unsuccessful. The [paired capture procedure](capture-kit.md#compare-typing-before-commit) compares the same Office build on both hosts. End-to-end latency remains unmeasured. |
| Conflicting/offline edits | Test gap: separate Word paragraph additions survived one outage/reconnect trial. Same-text, same-cell and same-object conflicts, undo and longer outages need coverage. |
| Native sharing | CellBridge implements read-only `GetSharingInformation` and a Word Share dialog for copying the document URL and viewing existing access. Hosts can supply recipient names for existing grants. Native Office grant changes, email invitations and anonymous links are unimplemented. See [protocol profiles](office-protocol-profiles.md#native-sharing). |
| WOPI integration | A host adapter must use indexed APIs, supply a production conditional revision destination and qualify OOS framing. CSPP Plus coauthor locks, chunk operations and sequence operations are not implemented by the RTC hub. |

Reference traffic includes server-originated channel-4 `updateNotification` envelopes
with `ChangeToken`, `SyncToken`, `SubscriptionId` and source-app fields. The retained
Excel Core example is capture `worktree-20261030T222911Z-live-b04ed797`, flow
`cde15950-5a61-4b55-bb07-4557a988476f`, frame `00000056.json` in the private evidence
dataset. This establishes a payload shape, but does not establish token generation,
subscription identity or a controlled correlation with a persisted package revision.
The publication integration remains blocked on that evidence. Relayed client
notifications and subscription acknowledgements do not establish this contract.

## Automated checks

The [integration fixtures](automated-testing.md) reuse `CellBridge.AppHost` with
disposable PostgreSQL and two WebDemo instances. They cover protocol replay, provider consistency, quota
races, retry/failure behavior, metadata retention and quiescent cleanup.
Query tests reconstruct saved files from prior client knowledge and returned
parts. CI also uses the independent [Office Inspectors parser](office-inspectors.md).

Direct-service and HTTP replay tests use reviewed save captures with InMemory
and PostgreSQL.
HTTP tests check multipart preambles/headers, content length and capture/output
byte equality. Save tests compare decoded responses, reconstructed files, versions
and metadata.
They cover ingestion failure, cancellation and expanded ZIP limits before saving
changes.

See [automated testing](automated-testing.md) for commands and desktop test
procedures. Hardware power loss, asynchronous database failover and Office
recovery after graph eviction are outside the tested scenarios.

## Fixtures and generated evidence

Reviewed regression fixtures live in `testdata/`; their READMEs describe
provenance and sanitization. Raw captures, saved Office files and run reports
belong in ignored local output or CI artifacts. Sanitize document content and
embedded metadata as well as URLs and credentials before publishing a fixture.
See the [capture guide](capture-kit.md).
