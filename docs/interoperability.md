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
  The final page returns the storage index. An unchanged partition can return
  [an empty package](protocol-version-decision.md#inner-binary-protocol).
  Each query selects the current graph. Follow-ups use stored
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

## Experimental Office collaboration

The [single-host OCS option](package-integration.md#experimental-office-collaboration)
enables Excel and PowerPoint discovery for eligible writers. RTC still
handles presence and client notifications. A channel 4 report with a valid
`Id` and `OnBehalfOfOcs=true` requires write access. It does not publish
a file or advance the room revision.

The following desktop tests used Windows Office 16.0.20729.20116 on one
machine. The test host exposed two loopback HTTPS endpoints for different
CellBridge writers. Office omitted the port on a local RTC WebSocket
handshake. The test host matched the listener to the origin from session
discovery. Configure `PublicOrigin` with the public port for a single-origin
deployment. These checks do not establish reliability on other desktops,
Office builds or authentication systems.

### Excel

Two Excel processes joined a two-sheet workbook and opened RTC sockets.
One writer entered a cross-sheet formula and changed its formatting. The
other changed an input, added a table and merged cells. Both displayed the
formula result changing from 48 to 59 while the stored file stayed at
version 1. Excel saved version 2. A fresh process read the result, table,
merged cells and style, then saved another edit. Other native saves covered
row and column insertion and deletion, pasting a range, adding, renaming
and removing a sheet, a table filter and an unlocked cell on a protected
sheet. In a combined test, the two writers sent 26 updates. Excel
adjusted the cross-sheet formula after a row deletion. The other writer
and a fresh process both showed the result of 29. The downloaded
workbooks passed Open XML validation. CellBridge does not evaluate the
formulas or apply the Excel operation log.

In a separate test with 95-second tickets, Excel refreshed about 55 seconds
before expiry, adopted the replacement session token and refreshed again
without rejoining. A change after the original expiry reached the downloaded
workbook. An expired session still requires a new join.

An earlier PostgreSQL trial exercised a stale base. Both processes sent
a change at the same sequence. One received the intervening edit and
retried. After Excel saved and the host and database restarted, the browser
editor showed the same four cell values and the downloaded bytes matched.
Two earlier dual-launch trials ended in Office process crashes between join
and the first revision request. The crashes did not recur in the later
multi-sheet checks. The cause remains unresolved.

### PowerPoint

With a window open and AutoSave enabled, PowerPoint requested the RTC
properties and the four OCS discovery properties. It offered
`ppt.wire-ooxml.2.0` followed by `ppt.wire-ooxml.1.0` and set
`CanAcceptCollabFormatChange=true`. The client metadata included
`OfficeClientId`, `OfficeSessionId` and `OfficeDocSessionId`. A hidden
presentation with AutoSave off did not join. The isolated negotiation
test exercised a title change with version 1.0. The regular endpoint
selected version 2.0.

Two PowerPoint windows in one process joined as different writers with
separate RTC connections. They edited different slides and both sent
37-entry updates based on sequence 1. One update advanced the room to
sequence 2. The other window merged the changes and sent a two-entry
update based on sequence 2. Both windows displayed both edits. A fresh
process reopened version 3 with both titles. The download passed Open
XML validation.

A windowed PowerPoint client saved title changes, added and deleted slides
and reopened the presentation. When a cached session had ended, Office
returned to the host on the first attempt and saved another edit through
MS-FSSHTTP. In a separate run, a `PowerPointPresentationSession` saw
the native first-slide edit and changed the second title through
MS-FSSHTTP. PowerPoint rejoined after the host version changed, displayed
the peer's edit and added a third slide through OCS. The download contained
all three titles and passed Open XML validation.

A presentation missing a slide creation ID received no OCS discovery
properties. PowerPoint and the second client exchanged edits through
MS-FSSHTTP with RTC. Both changes survived a fresh PowerPoint open.

### Word

With OCS enabled for the other formats, Word and a `WordDocumentSession`
exchanged edits through MS-FSSHTTP and RTC. Word saw the peer's paragraph
and made a second edit. A fresh process and a download showed all three.

An isolated diagnostic host offered OCS to a disposable Word document.
Word advertised `WPMv11` and `WPMv10` with feature lists and version
`2.80.0`, then `ocsb2`. A ZIP-only dictionary failed. Word entered
`ocsb2` with raw `stg/WordDocument` and `stg/1Table` streams generated
by Word for this fixture, 11 compressed `pkg/` members and a UTF-16LE
`SessionFormat` entry containing `{"OcsFormat":"ocsb2"}`. The first
edit sent a format-1 update with 26 entries and 18 blob frames.

Two native Word processes edited different paragraphs at sequence 1.
The diagnostic service accepted the first update and returned
`ChangeAccepted=false` with the intervening changes to the second.
Word logged a successful three-way `COCSMergeTransaction` and retried
with nine entries at sequence 2. Both processes displayed both edits
at sequence 3. This demonstrates client-side merging for that `ocsb2`
case. It does not establish WPM merge support.

The host file stayed at version 1 even when Word reported a save. The
test service returned 409 to the pending synchronization requests on
close. Word's update removed several ZIP parts, including styles and
settings, and supplied binary streams. CellBridge has no general conversion
between that state and a complete `.docx`. Production discovery therefore
excludes Word. The diagnostic host and its generated fixtures are not
part of CellBridge.

## Remaining collaboration work

This inventory separates missing implementation from observed defects and missing
test coverage. It is not an exhaustive Office conformance audit.

| Area | Current gap |
| --- | --- |
| Participant names | Native Windows Excel cursor labels and the Word coauthor gallery resolved names in a same-account, two-desktop test after fixing EditorsTable storage-index mappings. Distinct-account labels and mobile clients remain unqualified. |
| OCS | Excel and PowerPoint require a single host and write access. Unsaved room state can be lost. Production Word conversion and publication, read-only rooms and multi-host coordination remain unsupported. |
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
