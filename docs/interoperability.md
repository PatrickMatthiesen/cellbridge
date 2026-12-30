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
Client relays require write access and retain their field and sender checks.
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

The hub handles client channel 4 latency reports with exactly `Id` and `TD`
locally. See [Office collaboration](#office-collaboration) for the OCS save
report. Clients cannot submit the server's file publication message.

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

The separate MS-SHDACCWS `IsOnlyClient` operation reports pending coauthor
transitions. See [protocol profiles](office-protocol-profiles.md) for the
service boundaries and reference protocols.

### File publication notifications

CellBridge queues a refresh hint after the repository commits a new file
version. This includes file `PutChanges`, browser saves, whole-file replacements,
history restores and OCS checkpoints. Pending OCS edits, rejected operations,
metadata revisions, unchanged uploads and receipt replays do not queue one.
If the commit reply is lost, the server verifies that the accepted file root
matches the proposed root before queuing the hint. The writer needs no RTC
connection. The .NET client and browser editor no longer send a separate
channel 14 message after a save.

The server calls `updateNotification` on channel 4 with a JSON string containing
a fresh `Id` and two local version markers, `ChangeToken` and `SyncToken`.
The message contains no document bytes, path, user identity or credentials.
Only connected readers who still own an Office client for the resource and
lifecycle generation qualify. Delivery is best effort. A client can receive
its own save hint, miss one or see it before the writer gets the save response.
Clients still query the authoritative file. See [queue limits and Redis
delivery](multi-host-rtc.md#file-publications).

The private Excel Core reference records additional `SubscriptionId` and
source-app fields in capture `worktree-20261030T222911Z-live-b04ed797`, flow
`cde15950-5a61-4b55-bb07-4557a988476f`, frame `00000056.json`. It does not
establish how Microsoft generates the tokens. On the Windows build below,
Office initially requested editor-table and file-name updates on channel 14.
Excel classified a test message with a subscription ID as a host notification
and reported `SubscribedToHostNotifications=false` and `Download=false`.
It queried again about a minute later. CellBridge omits the subscription ID.
It does not issue Microsoft subscription tokens or negotiate a channel 13
subscription.

On Raindance, Windows Office 16.0.20729.20116 opened synthetic files over
loopback HTTPS. A separate .NET session with RTC disabled or the browser
editor's HTTP save endpoint changed the file. Checks covered one host with
in-memory RTC and two hosts sharing PostgreSQL and Redis. The second host
also restored a previous revision while each app was open.

| Desktop client | Observed result |
| --- | --- |
| Excel | Displayed the changed cell and the restored version. Before the host supplied [OCS cell edits](#excel-cell-edits-from-other-writers), both writers in a separate run fetched a second replacement and showed **Refresh Recommended**. Reopening displayed that change and both prior native edits. |
| Word | Displayed paragraph additions and the restored version. Three same-length browser replacements initially downloaded but left the old text visible. After the editor updated [`w14:textId`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/b7eeddec-7c50-47fb-88b6-1feec3ed832c) on text changes, Word displayed three browser and two .NET same-length replacements. |
| PowerPoint | Displayed the changed slide title and the restored version. |

Across these connected checks the next file request reached the server
6.5 to 24.1 ms after the RTC send completed. That interval excludes queueing,
the download and the native merge. With the server hint suppressed, none
of the three connected apps requested the file in the 13 seconds after a
session save.

A separate two-host test used the browser controls and waited for autosave.
Each native app displayed the edit without a manual refresh on a fresh file.
The next file request followed the RTC send by 30.8 ms for an Excel cell,
9.9 ms for a same-length Word replacement and 10.9 ms for a PowerPoint title.
In an earlier file-only test, a second browser autosave triggered
**Refresh Recommended**. Reopening showed the second value.

On 2026-12-30 a two-host test interrupted each desktop app's RTC connection
after a .NET save. All three reconnected and displayed the next edit. The
owner then removed the editor's grant on the other host. Each connection
closed and the next FindSession request returned HTTP 404. A third save
committed. No channel 4 message reached the revoked window and the earlier
text stayed visible. Excel switched to read-only and turned off AutoSave.
Removing access does not erase the copy already open on a desktop.

Word can display an edit much later than it downloads it. In a separate
run Word requested three .NET paragraph additions within 24 ms of each
notification. The first appeared 1.7 seconds after the save returned, the
second after 29.5 seconds and the third after 26.2 seconds. Three browser
replacements took 1.7, 29.5 and 29.6 seconds to appear. In the interruption
test Word displayed the edit made after reconnecting in 25.3 seconds.
None of those changes required reopening.

In separate whole-file upload checks, the apps opened with read-only
grants and did not connect to RTC. They did not refresh during
the observation window. On 2026-12-30 each app also opened with a stored
Read grant twice, once alone and once with a writer present. All six opens
fetched the file. None requested RTC or OCS properties, called FindSession
or opened an RTC socket. Excel registered a reader in the editor table.
Word and PowerPoint did not register a client. The windows still showed
their original values three seconds after a separate .NET save. A two-host
automated test covers a registered reader and revocation. A server hint
cannot reach a window that never connects.

In a separate Read grant test, PowerPoint reported `ReadOnly=false` and
`AutoSaveOn=true`. A local edit appeared on the slide. Five seconds after
`Save` returned, PowerPoint still reported `Saved=false`. The server had
no editor or schema lease for that user and the file remained at version 1.
The desktop flags alone do not establish write access or a successful save.

## Office collaboration

The [Office Collaboration Service](package-integration.md#office-collaboration)
is enabled by default for eligible Excel and PowerPoint files. Word uses
MS-FSSHTTP and RTC by default. Word OCS requires `EnableWordCollaboration = true`
as well as `EnableOfficeCollaboration = true`. RTC carries presence, client
notifications and file refresh hints. A channel 4 report with a valid `Id`
and `OnBehalfOfOcs=true` requires write access. It does not publish a file
or advance the room revision.

On Snowfall, Windows Office 16.0.20625.20254 used a local HTTPS host with
in-memory storage and two test identities. Two Word processes saved and
exchanged text through MS-FSSHTTP and RTC with the default options. The host
received no Word OCS discovery callbacks. With Word OCS enabled, both
processes negotiated `ocsb2` and exchanged a plain text edit. A separate
plain text file contained `w:proofErr` markers, so the host skipped OCS for
that file. Two Excel processes negotiated `revStream` and shared a cell edit.
Windowed PowerPoint negotiated `ppt.wire-ooxml.2.0` and a CellBridge client
read the updated title.
Fresh Office processes reopened the downloaded files and verified the edits.
In this run Office requested OCS discovery only after a second writer joined.

The following multi-host tests used Windows Office 16.0.20729.20116 on one machine.
Separate loopback HTTPS endpoints identified different CellBridge users.
The multi-host runs used two ASP.NET Core processes, one PostgreSQL database,
shared Data Protection keys and a Redis-compatible RTC backplane. Office
omitted the port on a local RTC WebSocket handshake. The test host matched
the listener to the origin from session discovery. Configure `PublicOrigin`
with the public port for a single-origin deployment.

Authenticated readers can join and fetch revisions. Automated tests joined
130 participants across two hosts, including readers. There is no fixed
per-document user limit. Request admission, storage and memory limits
still apply. In the native read-only run, Excel opened the published
workbook without requesting OCS properties. It did not receive pending edits.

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

Three Excel processes on two hosts changed two inputs and a text cell from
the same base. One update succeeded immediately. The other writers received
the intervening changes and retried. All three displayed the new text and
the formula result of 391 before the file version advanced. One writer
saved. The downloaded workbook passed Open XML validation and three fresh
Excel processes reopened it with the same values.

In a separate test the host stopped after accepting an Excel edit and before
receiving the corresponding package change. PostgreSQL retained the pending
edit. The other host served the edit, accepted a second change and published
both while the first host was down. After restart both writers displayed
the result of 1,517. They then changed the same cell concurrently. One
writer retried against the other's change. Both displayed 451 and a fresh
open confirmed that result. In another run a fresh Excel process recovered
pending edits after a restart and published them. Earlier checks also
compared saved values in the browser editor and a downloaded workbook.

#### Excel cell edits from other writers

On 2026-12-30 desktop Excel on Raindance displayed three consecutive edits
to B2 from the browser's formula bar. Excel saved C3 and the browser showed
that edit. Two more browser autosaves changed E5 and two .NET saves changed
B2. The two hosts shared PostgreSQL and Redis. All eight edits used the
same OCS session. AutoSave stayed on. Reopening as another user showed
the final values from all three writers.

In another two-host check, two Excel windows exchanged edits in C3 and D4.
Both displayed a browser edit, a .NET edit and another browser edit in B2
while retaining both native edits. A separate .NET client using HTTP saved
three changes, then two more after a desktop edit. Excel displayed all five.
In a longer run 70 .NET saves alternated between the two hosts. Excel showed
the latest value at each check and retained a native edit made after save 35.

A slow first `GET_REVISION` can race the first external save. In a two-host
test the save committed while the request was in progress. Excel received
HTTP 410, reloaded the file and lost the original merge base. Holding the
first request for 911 ms reproduced this sequence. Excel missed the second
browser edit. After the server [extended the wait for a joined editor](office-protocol-profiles.md#excel-cell-edits-from-other-writers),
Excel displayed both changes with delays of 785 and 983 ms on two hosts
and 917 ms on one host. With a 2,297 ms delay the save committed before the
read finished. Excel again reloaded the first change and missed the second.
The wait limits how long the server defers a save. It cannot guarantee that
Excel finishes opening the workbook in time.

With eight notifications suppressed, the next notification brought the
window up to date. In another trial the test host held Excel's next
`GET_REVISION` while a .NET session saved 68 changes without notifications.
Returning a full workbook after 64 changes made Excel reopen and miss the
next edit. Keeping the changed part names for the active Excel stream let
the same window catch up from revision 2 to 70 and display revision 71.
The test checked the values again after reopening as another user.

In another run the same window displayed a number, both Boolean values, a
cleared cell and text with surrounding spaces and XML characters. A four-cell
save changed A3 from 1 to 4. Excel recalculated B3 from 2 to 5. The host
checks [which edits it can send](office-protocol-profiles.md#excel-cell-edits-from-other-writers)
before committing the file and the matching OCS revision.

An open copy still needs a native merge base. A workbook first edited by
the .NET client lacked Excel's runtime pointer. Excel reloaded the first
browser change but kept the old value after a second, even with 70 seconds
between saves. Its diagnostics recorded `VerifyRevisionPtr` and
`ReloadAllowed=false`. When desktop Excel first edited and saved a similar
workbook, it displayed three successive browser saves on one and two hosts.
Reopening showed the native and browser values.

In the case without a pointer, a pending coauthor transition could also
make Excel poll repeatedly after the second writer left. In six seconds
Excel called `IsOnlyClient` 94 times after a browser save, 85 times after an
in-process .NET save and 121 times after a .NET HTTP save. After the
[transition checks](office-protocol-profiles.md#excel-cell-edits-from-other-writers),
the corresponding runs each recorded one call in six seconds. This stopped
the repeated requests. The second value still required reopening.

#### Overlapping Excel opens

Two earlier pairs crashed between `JOIN_SESSION` and the first `GET_REVISION`.
All four Windows reports named `mso20win32client.dll`, exception `0x01483052`
at offset `0x24a690`. The original reports had no dumps.

On 2026-12-29, 50 pairs of fresh Excel processes on Raindance opened
synthetic workbooks under one Windows profile. Each pair used two loopback
HTTPS origins and separate test users except for the identical URL control.
One host used in-memory RTC. Two hosts shared PostgreSQL and Redis. The
test synchronized `Workbooks.Open` calls, recorded the request and response
order on both hosts and monitored 47 pairs for native exceptions. One pair
at each nonzero delay ran without a debugger. The three delays below are
the requested gaps. Simultaneous calls started within 2.1 ms of each other.

| Setup | Pairs | Result |
| --- | ---: | --- |
| Two hosts, same new file, simultaneous, hints enabled | 9 | Six pairs exchanged both cell edits and saved. Two pairs lost one process each. One test driver hit a file-sharing error after both opens. |
| Two hosts, simultaneous reopen of an existing file | 2 | Both joined in each pair. The pair that edited also saved both edits. |
| Two hosts, 50 / 250 / 1,000 ms gaps | 2 / 3 / 2 | Six pairs exchanged and saved both edits. One driver failed after the 250 ms pair displayed both edits. Repeating that gap succeeded. |
| Two hosts, simultaneous, hints suppressed | 1 | Both edits converged and saved. |
| One host, simultaneous, normal discovery | 6 | One process crashed with hints enabled. Five pairs opened with hints suppressed. Two of those pairs also edited and saved. |
| One host, OCS disabled / RTC disabled / both disabled | 2 / 2 / 4 | All opened. With both off, all eight windows opened read-only. |
| Separate resources with identical initial workbook bytes | 5 | All opened, four pairs across hosts and one on a single host. |
| Identical URL and user on one host | 1 | One open failed with COM error `0x800A03EC`. Neither process raised the native exception. |
| One host, second initial file POST held for 180 ms | 3 | All opened. One pair logged the duplicate identity error and recovered. |
| Diagnostic host omitted `ResourceID` on the initial reply / on all small file and SOAP replies | 4 / 4 | All opened. None of the eight pairs logged the duplicate identity error. |

Three filtered dumps matched the original exception, module and offset.
Each retained the exception, control registers and module names and bounds.
The traces recorded operation names, times, sizes and header flags.
They excluded request bodies, URLs, credentials and document contents.
Times in the last two columns are milliseconds from process A's
`Workbooks.Open` call. A and B identify the two Excel processes.

| UTC fault time | Failing process and last HTTP activity | Other process |
| --- | --- | --- |
| 15:47:04.468377 | A. Two OPTIONS, file response at 222.5, `Properties` requested at 329.6, fault at 331.7 before the response at 350.9. | RTC connected at 329.5 and sent channel 14. Join at 437.7, first revision request at 699.6. |
| 15:55:17.456584 | B. Three OPTIONS, file response at 490.4, `IsOnlyClient` requested at 545.4, fault at 549.7 before the response at 567.3. | Join at 727.3, RTC connected at 747.3, first revision request at 1,465.1. |
| 15:58:23.123698 | A. Two OPTIONS, file response at 265.4, `IsOnlyClient` returned at 415.1, fault at 426.7 before the `Properties` response at 434.1. | RTC connected at 496.8, join at 638.0, first revision request at 1,475.5. |

The OPTIONS responses advertised `X-MSFSSHTTP: 1.5`, `MS-Storage: 1`,
`MS-Author-Via: DAV` and `X-MSNSERVER: CellBridge`. Each initial coauthor,
schema lock, cell and editor-table request returned HTTP 200 with
`Cache-Control: private, no-store`. No failing process received a `Properties`
response or connected to RTC or OCS before its fault. No pair had committed
a revision or sent a publication hint. Only the surviving clients received
`revStream` joins.

All three failing threads logged `DocumentIdentityAlreadyExists` in the
Office document revision graph and CSI error `12.0.42 [8uqd2]`. Two explicitly
reported that another process had the namespace open. Successful runs also
logged this conflict. The evidence points to contention in the shared Office
cache when multiple URLs identify one file. It does not explain why Excel
occasionally fails to recover, or prove that the earlier four crashes took
the same path. Neither an OCS response nor an RTC message was necessary to
reproduce the fault.

Use the [same public origin](multi-host-rtc.md) on every host and separate
Windows profiles for independent users. Excel requested `UseResourceID=true`.
The server keeps the stable ID, normal response order and existing admission
limits. Suppressing identity or delaying a response would weaken document
resolution or slow every open without establishing a reliable fix.

On 2026-12-30 another 36 pairs ran under the same Windows profile with
filtered exception monitoring. The controls used the same initial workbook
bytes. The two test users normally opened different loopback host names.
Both same-user controls used `localhost`. Simultaneous calls started within
2.6 ms. All ten pairs that reached the edit check displayed both edits.

| Setup | Pairs | Result |
| --- | ---: | --- |
| Same resource, simultaneous, one host | 10 | Nine opened. One open returned COM error `0x800A03EC`. |
| Same resource, simultaneous, two hosts | 10 | Eight opened. One returned the same COM error. One process crashed. |
| Same resource, 200 ms requested gap | 4 | Three opened. One returned the COM error at an actual gap of 192 ms. |
| Same resource, 900 ms requested gap | 2 | Both opened and saved both edits. |
| One host with OCS disabled | 2 | Both opened. |
| Separate resources, simultaneous | 4 | All opened, two on one host and two across hosts. |
| Identical URL and user, simultaneous | 2 | One process in each pair returned the COM error. |
| Same host name and user, different ports | 2 | Both opened. |

The new dump matched `mso20win32client.dll`, `0x01483052` and offset
`0x24a690`. This time the fault fell between a successful join and the
first revision request by the failing process. Times below are milliseconds
from A's `Workbooks.Open` at 07:12:13.363182 UTC.

| Event | A | B |
| --- | ---: | ---: |
| Two OPTIONS responses | 146.4, 146.8 | 152.7, 153.7 |
| First file response | 229.7 | 255.3 |
| RTC connection admitted | 404.5 | 435.8 |
| Initial RTC input channels | 14, 1, 1 | 14, 1, 1 |
| OCS `JOIN_SESSION` request | 660.3 | 693.6 |
| OCS join response | 693.3 | 704.4 |
| RTC `presenceUpdated` sent | 926.6 | 910.3 |
| `GetSharingInformation` response | 952.2, HTTP 501 | 948.5, HTTP 404 |
| Native exception | 1,094.1 | None |
| First `GET_REVISION` request and response | None | 1,093.7, 1,127.2 |

Both joins selected `revStream` with the requested endpoint, no required
headers, no host blobs and no ZIP mode. A saw one participant and B saw
two. Neither received a publication hint. At 07:12:14.447 UTC A's faulting
thread logged two `DocumentIdentityAlreadyExists` events, a namespace open
in another process and `12.0.42 [8uqd2]` during a local Office cache operation.
The exception followed about 10 ms later. B had sent its revision request
but had received no response. Successful opens used the same discovery,
join and sharing responses. The timing and cache errors link the failure
to overlapping opens. They do not prove which client operation causes it.

### PowerPoint

With a window open and AutoSave enabled, PowerPoint requested the RTC
properties and the four OCS discovery properties. It offered
`ppt.wire-ooxml.2.0` followed by `ppt.wire-ooxml.1.0` and set
`CanAcceptCollabFormatChange=true`. The client metadata included
`OfficeClientId`, `OfficeSessionId` and `OfficeDocSessionId`. A hidden
presentation with AutoSave off did not join. The isolated negotiation
test exercised a title change with version 1.0. The regular endpoint
selected version 2.0.

Two PowerPoint windows in one process joined as different writers on
separate hosts with their own RTC connections. They edited different slides and both sent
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

The following checks used Word OCS. On a default host the Word discovery
request skips the OCS catalog and binary conversion. With Word OCS enabled,
Word offered `WPMv11`, `WPMv10` and `ocsb2`. CellBridge negotiates `ocsb2`
for single-section documents with supported text and direct formatting.
It generates the binary `stg/WordDocument` and `stg/1Table` streams from
the selected DOCX. The initial revision contains seven binary streams
and three ZIP entries. The ZIP entries describe an empty Word document.
On a plain text insert, desktop Word sent a format-1 update with 17
values and no deletions. CellBridge accepted the edit as revision 2.
Both editors fetched that revision and observed its checkpoint.
CellBridge reads the binary streams and updates `word/document.xml` in
the original DOCX, preserving other package parts.

Three native Word processes on two hosts changed separate paragraphs
from the same revision. Word merged competing changes and retried. All
three processes displayed the three edits. The host published them in
one file revision. In two-writer tests the saved document retained
landscape orientation, paragraph alignment and direct formatting. A fresh
process and an Open XML check confirmed the saved result.

The host stopped twice between acceptance and publication. New processes
recovered a paragraph containing Danish, Japanese and emoji characters.
In the second case the two running processes resumed after restart and
published another change. The download retained the original paragraph
identifiers and assigned a new identifier to the inserted paragraph.

A document that already contained a table used MS-FSSHTTP. Inserting a
table during an OCS session also returned Word to MS-FSSHTTP. CellBridge
published earlier accepted text before the transition and reported the
saved revision to Word. A complete protocol 14 query for an unchanged
file returned its current storage index without retransmitting file data.
Both writers, the download and a fresh process showed the text and table.
Separate saves through the same transition retained a heading, a header,
a comment following a pending text edit, a bulleted list and a numbered
list. In the three-writer test, one writer added another sentence followed
by bullets. A fresh Word process reopened the file with all three writers'
text and the list. The downloaded documents passed Open XML validation.

In a separate MS-FSSHTTP and RTC check, Word and a `WordDocumentSession`
exchanged edits. A fresh Word process and a download showed all three edits.

On Snowfall, two Word 16.0.20625.20254 processes used distinct writers
against a local HTTPS host backed by SQL Server LocalDB. With Word OCS
enabled, one writer applied bold red formatting and the other edited a
different paragraph. Both saw the edits. In a separate session a writer
inserted a table after both writers had exchanged text. Word returned to
MS-FSSHTTP and both writers saw the table. An early save during discovery
also returned both writers to the host. Fresh Word processes reopened the
three downloads with the expected changes. Restarting the host produced
byte-identical downloads from the same databases.
In a repeat of the formatting test, both Word processes reported the
document saved while a download still lacked the second writer's edit.
Another download 15 seconds later included it with both editors still open.

## Remaining collaboration work

This inventory separates missing implementation from observed defects and missing
test coverage. It is not an exhaustive Office conformance audit.

| Area | Current gap |
| --- | --- |
| Participant names | Native Windows Excel cursor labels and the Word coauthor gallery resolved names in a same-account, two-desktop test after fixing EditorsTable storage-index mappings. Distinct-account labels and mobile clients remain unqualified. |
| OCS | Excel needs a native package update to publish pending operations. Word OCS is opt-in and covers a subset of DOCX. Native read-only participation depends on the client. |
| Publication notifications | [Server hints](#file-publication-notifications) triggered file queries on one Windows build. Other builds, disconnected readers and native merge prompts limit automatic refresh. |
| Multiple RTC hosts | Native clients used two hosts on one Windows machine. Cross-machine failover and other Office builds need coverage. See [multi-host RTC](multi-host-rtc.md). |
| Ticket renewal and reconnect | RTC tickets last 20 minutes. Native Word proactively renewed tickets in a short-lifetime test. [All three apps reconnected](#file-publication-notifications) after a brief interruption. Recovery after missed renewal, longer outages and presence loss needs coverage. |
| Startup | [Overlapping Excel opens](#overlapping-excel-opens) can fail in the local Office revision cache. Other builds and separate Windows profiles need coverage. |
| Typing and latency | Desktop tests verified saved edits and selection changes. Attempts to reproduce character-by-character delivery before a save have been unsuccessful. The [paired capture procedure](capture-kit.md#compare-typing-before-commit) compares the same Office build on both hosts. End-to-end latency remains unmeasured. |
| Conflicting/offline edits | Word recovered paragraph edits and Excel retried a same-cell conflict. Same-text and same-object conflicts, undo and longer outages need coverage. |
| Native sharing | CellBridge implements read-only `GetSharingInformation` and a Word Share dialog for copying the document URL and viewing existing access. Hosts can supply recipient names for existing grants. Native Office grant changes, email invitations and anonymous links are unimplemented. See [protocol profiles](office-protocol-profiles.md#native-sharing). |
| WOPI integration | A host adapter must use indexed APIs, supply a production conditional revision destination and qualify OOS framing. CSPP Plus coauthor locks, chunk operations and sequence operations are not implemented by the RTC hub. |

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
