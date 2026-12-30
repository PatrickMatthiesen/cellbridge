# Office protocol profiles

CellBridge uses one MS-FSSHTTP/MS-FSSHTTPB execution engine with
different transports and optional collaboration capabilities around it. Personal
OneDrive, SharePoint Server and WOPI Cobalt do not require separate file graph,
history or publication implementations.

This comparison covers the current source, the retained SharePoint reference
fixtures, the personal OneDrive capture and published Microsoft contracts. It
does not establish full protocol conformance or compatibility with a live
SharePoint Online tenant or Office Online Server.

## Protocol layers and versions

| Layer | Responsibility | Current evidence and implementation |
| --- | --- | --- |
| HTTP discovery | Selects the available authoring and synchronization facilities. | Captured personal OneDrive advertises `X-MSFSSHTTP: 1.5`. CellBridge uses that discovery value. The optional native RTC discovery also supplies storage metadata and an RTC endpoint. |
| SOAP envelope | Carries typed file, lock, identity and history operations. | MS-FSSHTTP runs at `/_vti_bin/cellstorage.svc` for native Office. The captured OneDrive exchanges use SOAP 1.1. CellBridge accepts SOAP 1.1 and 1.2 and preserves the namespace and media type in its response. |
| FSSHTTP request/response version | Versions the outer request collection. | `RequestVersion` and `ResponseVersion` are distinct from both SOAP's version and the HTTP discovery value. |
| FSSHTTPB | Synchronizes file graphs, application metadata and editor information. | CellBridge accepts request versions 12, 13 and 14 with minimum 11, using its implemented common subset. The HTTP processor writes the `SharePoint13_11` response profile. |
| RTC | Transfers transient typing, presence and notifications. | CellBridge uses SignalR over a WebSocket. RTC is enabled by default. After a file commit the server sends a refresh hint. Multiple hosts require Redis coordination. |
| OCS | Maintains an active collaboration session and checkpoints edits to the host. | Eligible Excel `revStream` and PowerPoint `ppt.wire-ooxml` sessions are enabled by default. Word `ocsb2` requires an explicit opt-in. The document repository stores pending edits. |
| WOPI | Connects an Office client/service to a host's file, identity and lock operations. | CellBridge supplies execution and shared-authority integration APIs, rather than WOPI HTTP endpoints. |

Examined personal OneDrive exchanges used SOAP 1.1, binary requests with
version 14/11 and binary responses with version 13/11. This is a reference
sample, not an exhaustive inventory of OneDrive protocol behavior.

The observed OneDrive response version therefore agrees with CellBridge's
13/11 response profile. Advertising or serializing 14/11 is not a prerequisite
established by these tests. A future 14/11 response profile needs its own field
coverage and interoperability tests. The published binary response syntax
permits 12, 13 and 14, with minimum version 11.
See [MS-FSSHTTPB response syntax](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttpb/00134396-bd4f-4d19-a238-62d872abac10)
and the [existing version decision](protocol-version-decision.md).

The capture targets personal OneDrive hosts, including `d.docs.live.net`.
It does not identify SharePoint Online's current wire profile. The committed
[13/11 fixtures](../testdata/sharepoint/fixtures/v13_11/README.md) came from a
SharePoint reference farm and also cannot establish the current cloud profile.

### Observed OCS envelope

The captured Word client offers WPMv10, WPMv11 and `ocsb2`. The reference
service selects WPMv11. These formats are separate from FSSHTTPB 13/11. The first
successful Join is followed by Execute requests carrying revision dictionaries,
client clocks and binary blob frames.

The HTTP media type must be exactly `ocs/framejson` without parameters.
Each message starts with a JSON frame with no metadata. It can contain blob
frames before the final terminator. The 16-byte big-endian frame header
contains a 32-bit type, 32-bit metadata length and 64-bit payload length.
Metadata precedes the payload. Type 1 ends the message with both lengths zero
and no trailing bytes. Type 2 carries a blob and type 3 carries UTF-8 JSON.
The type-2 metadata contains a JSON `BlobId` using padded standard Base64.
The dictionary's `BlobReference`
encodes the same 16-byte identifier. Numeric `BlobSize` values
match the associated payload lengths in the examined exchanges.

This framing is sufficient for a bounded codec and opaque blob identification.
The codec lives in the standalone `CellBridge.FssHttpB` serialization assembly,
separate from document execution and storage contracts.
It does not define WPM merging or host publication. In an accepted update, the
service changed one 12,800-byte input blob to a different 12,822-byte result;
its revision sequence and the client's clock also advanced independently.
Copying the input dictionary and acknowledging it cannot be claimed equivalent
to that operation. Initial full state used `RevisionContentFormat=2`; the
examined updates and poll deltas used format 1. There is no captured format-2
update establishing its semantics.

### Office collaboration

When OCS is enabled for the document format, `PropertyGet` at `/_vti_bin/cellstorage.svc` supplies
`OfficeCollaborationServiceEndpointUrl`, `WopiSrc`, `WopiAccessToken` and
`DocumentAccessTokenTtl` for eligible Excel, PowerPoint and Word documents. The
TTL is an absolute UTC Unix timestamp in milliseconds. The source is
the canonical document URL. CellBridge binds the protected ticket to
that URL, endpoint, resource, lifecycle, policy, identity, access level, access
limit and expiry. Each operation rechecks current permission. Keep the
discovery response and access and session headers out of logs.

Office posts to `/_cellbridge/ocs` with `MOCSI-Override`, `MOCSI-WopiSrc`,
`MOCSI-AccessToken` and `MOCSI-ClientID`.

1. `JOIN_SESSION` selects a format the client offered. `JOIN_EXISTING_SESSION`
   requires an active room with a matching format. The response supplies
   `MOCSI-SessionID`, `MOCSI-ClientSessionID` and `MOCSI-SessionToken`.
   Send all three on subsequent requests. `RequiredRequestHeaders` is an
   empty array here. Office expects alternating names and values when present.
   A read-only join uses `SupportedReadOnlyFormats` when supplied and nonempty.
2. `GET_REVISION` checks the optional `RequiredHostVersion` against the file
   partition's Cobalt knowledge serial. A nonempty list must give a matching
   `CobaltBSN`. WOPI Plus and ZipIt values can accompany it. Only the current
   `DesiredRevision` is available. `RevisionContent.Items` contains keys and
   optional values. A value is a one-element array with `BlobReference`,
   `BlobSize` and `Attributes`. A key alone means deletion. `NewRevisionId`
   contains `SequenceNumber`, `OCSSessionId` and `RevisionStreamType`.
   A full dictionary uses format 2. Changes since a retained `BaseRevisionId`
   use format 1. An idle poll returns an empty overlay at the same sequence.
   `GET_BLOBS` can fetch payloads before the first revision request. Readers
   can use both operations.
3. `PUT_BLOBS` stages checked blobs for one participant. `UPDATE` can also
   carry blob frames directly. Both require writable membership. `UPDATE`
   also requires the matching schema lease.
   The room checks the session, base, optional clock and request ID. A clock
   can start a new prefix or repeat a value. A lower value within a retained
   client and prefix is rejected. At a stale base, `ChangeAccepted=false`
   accompanies the current revision and host state. The client can request
   the intervening changes, merge them and retry. A matching replay
   acknowledges the earlier sequence without applying the change twice.
   An idle `UPDATE` at the current base returns `{}`.
4. A successful request with a newer ticket rotates `MOCSI-SessionToken`.
   Until the client uses the replacement proof, the server accepts the
   unexpired previous proof with that ticket only to replay the same
   committed `UPDATE`.
   In the last minute of ticket life the host returns
   `RenewAccessTokenSoon: True` and `MinimumAccessTokenExpiryInSeconds: 60`.
   `LEAVE_SESSION` removes the participant after any required Word save.
   See [save and rejoin behavior](package-integration.md#office-collaboration).

Clients poll for document revisions. `ShouldSyncSoon` is accepted as a
Boolean without scheduling a save. `ForceHostSaveBeforeReturn` requests a
checkpoint. `ForceSynchronizeIfConditions.OcsRevisionNotOnHost` requests one
if the named revision is newer than the last published room revision. A
writer with a matching schema lease can checkpoint Word from that poll. Excel
returns HTTP 409 if the checkpoint still needs a native package update.

`GET_REVISION` returns `RevisionContent` and `LastKnownHostState` as objects.
An accepted `UPDATE` wraps `LastKnownHostState` and the optional
`NewRevisionContent` in one-element arrays. `ContainsChangeOnlyFromThisUpdate`
is also an array. A replay after a later edit returns `[false]`. When
`GetNewRevisionContent` is false the host omits the content and its format.
`VersionToken` encodes the file partition's knowledge serial, which can differ
from the storage index serial. Within the host state, `OCSRevisionId` and the
one-element `LastHostFullSaveRevisionId` array identify the saved sequence.

#### ZIP payloads and publication

Blob IDs encode the 16-byte little-endian SpookyHash V2 result over a ZIP
member's compressed payload. IDs confer no access rights. The 16-byte
little-endian ZIP attributes contain version 1 and compression method as
16-bit integers, then CRC32, expanded length and compressed length as
32-bit integers. The host checks uploads before publishing them through
the same indexed file graph and version checks as other editors.

Eligible ZIP entries can carry optional blob IDs. A separate digest in
the package descriptor binds them to the validated ZIP index. Reusing
these IDs after a restart requires no Data Protection keys. Missing or
unverified IDs require hashing the relevant payloads when a room first
loads. `AlreadyKnownBlobs` and `NoBlobsInResponse` suppress transfers.
A bounded parser recognizes path and suffix alternatives in Excel's
`ExclusionFilter.KeyRegex`. An unfamiliar expression disables that
optimization. The server never executes client-supplied regular expressions.

#### Excel updates

Excel negotiates `revStream`. The `main/` keys refer to workbook ZIP
members. The `alt/` keys hold the live revision stream. CellBridge checks
the uploaded bytes and ZIP attributes without interpreting worksheet
operations. For each changed `revStreamN.xml`, a single decompression pass
checks the expanded length and CRC-32 and reads `rev` on direct `xrr`
children in the 2014 revision namespace. Unrecognized children and their
descendants do not contribute revision numbers. A stream still needs at
least one recognized revision and valid revision numbers on all recognized
entries. The highest revision in the streams or in the index's
`maxRev` stays pending until Excel publishes a workbook that covers it.

The `revIDLastSave` value in the workbook's `revisionPtr` identifies the
saved revision. If the same update includes a lower `savedRev` in
`alt/xl/revisionEx/revIndex.xml`, CellBridge uses the lower number even
when the update refers to the index already in the room. A partial save
advances only the saved prefix. To advance it again, Excel must publish
a changed `xl/workbook.xml` with a save pointer. A reference to the
previous workbook cannot advance the saved revision, even if the index
or other package parts change. CellBridge does not reconstruct worksheets
from revision streams.

#### Excel cell edits from other writers

With RTC and OCS enabled, a second writer joining an `.xlsx` file can
wake the first writer through `updateNotification(1, "")`. The server counts
only unexpired coauthor leases before the join. Excel can then
join OCS and request the current workbook. A browser save participates as
a coauthor only for the write. It leaves an existing Office transition
alone. Without a live merge the browser still uses the per-lease refresh
marker. An Office client can acknowledge that marker with a status query
for the current file revision.

For a file `PutChanges`, the server compares the two validated ZIP indexes.
It checks the package and workbook relationships, reads the changed
worksheet XML and checks any changes to the shared string table. An
unlisted worksheet cannot supply edits even if it copies a listed sheet's
UID. The limit is 128 literal cell changes in ten changed parts with at
most 4 MiB of XML including metadata across both versions. Supported values
are numbers, Booleans, plain inline text and clears. An edit can invalidate
cached formula results. Changing a formula, formatting, relationships or
shared string contents falls back to ordinary file publication.

The room needs a writer who fetched the full dictionary under the matching
editor and schema lease. The server checks the response size before recording
that read. A full read after a change to the document state checks the
writer's leases again, including leases acquired or replaced after joining
OCS. Repeated reads at the same state and ordinary revision polls do not
write another merge base.

For an initial edit or a pending transition, the server allows up to three
waits totaling 525 ms for the first read. If a matching Excel editor has
joined OCS but has no merge base yet, a workbook with a native revision
pointer gets up to three more waits of 300 ms each. These waits hold no
document or room lock. If the read is still missing, the server falls back
to ordinary file publication.

When those two writers are the only coauthors, the verified read lets
the file commit finish their pending transition. A join alone or another
user's client ID cannot do this. This also applies to a literal edit
without a native pointer in an empty revision stream. The server then
publishes the file without creating a stream.

To merge the edit, the open workbook needs Excel's native revision pointer and the
changed sheets need stable UIDs. The server appends an `alt/` revision stream
only when the directory and prior save pointer agree. Each change has a new
revision number and UID, the worksheet UID and the new literal value. The
index keeps Excel's last `savedRev`. The server stops appending at 128 streams.

The server prepares the stream from committed room data. It skips other
participants' staged uploads and past responses. The repository checks
the room cursor and commits the file and revision stream together. If a
membership change moves the cursor while the file remains unchanged, the
server can rebuild the stream within the file save's retry limit. Pending
native edits still block the save.

Existing clients receive the added stream and updated
index, relationships and content types. A full read takes `main/` from the
committed file. The server never inserts the stream into the downloaded
workbook. The writer omits the [Excel runtime pointer](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5082e3cf-b020-4599-b656-3b4207f0470d).
A client that opened the newer file without the original pointer cannot
share the earlier merge base. A subsequent unsupported edit closes the
old room.
See the [desktop results](interoperability.md#excel-cell-edits-from-other-writers).

#### PowerPoint updates

PowerPoint offers `ppt.wire-ooxml.2.0` and `ppt.wire-ooxml.1.0`. It
uses bare package paths and can append a 16-byte merge hash to the ZIP
attributes. For accepted updates, PowerPoint expects `AppResponse` to
contain a single blob ID. The corresponding frame carries UTF-8 JSON
`{"Result":1}` outside the presentation dictionary. The host omits the
optional result if the client suppresses the blob. A stale base returns
the current revision without this success result.

CellBridge maps slide, layout and master names to the part
ID and creation ID in hexadecimal. The theme follows the master. The
mapping also covers relationship names, internal targets and content
type overrides. A sparse uploaded manifest can omit types required by a
standalone presentation. When a slide is added or removed without a new
manifest, the session keeps the original wire manifest across restarts.
CellBridge combines the saved declarations and the upload, removes
deleted overrides and restores supported part types
such as `ppt/revisionInfo.xml`. Conflicting or unknown required types
fail the save. See Microsoft's [PowerPoint revision information](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/ca43e072-32cf-47db-99e2-f751fa624118).

#### Word updates

By default Word uses MS-FSSHTTP and RTC. The host skips the Word catalog
and binary conversion. With both `EnableOfficeCollaboration` and
`EnableWordCollaboration` enabled, Word can negotiate `ocsb2` for supported
single-section text and direct formatting. The binary streams carry the text.
From the first revision, the session's ZIP contains only
`[Content_Types].xml`, `_rels/.rels` and
an empty `word/document.xml`. The host rejects updates that delete a
`pkg/` entry, including deletions sent together with text edits.

The host validates the Word streams before acknowledging an edit. At
checkpoint it updates `word/document.xml` in the original DOCX and
preserves the other parts. It retains the session's dictionary and blob
bytes so another host can serve the same revision. Other Word documents
use MS-FSSHTTP.

Word can request font substitution with `sprmCNeedFontFixup`. The reader
accepts [FFM](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/cc7cf617-66be-4cd4-a850-1a0081929aca)
value zero without changing formatting. Values 1, 2 and 4 request substitution
and trigger the unsupported-edit path. The reader rejects other values.

Word can include a [language auto-detection table](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/9bf2a120-1c29-49fe-b54c-f9be4398d87c)
in `1Table`. The reader checks the range positions and detection states.
These entries describe Word's language checks and do not change the
language formatting of text runs.
See [desktop evidence](interoperability.md#office-collaboration).

The Word reader accepts the native `ocsb2` layout. Some fields differ
from standalone DOC files. For example, [MS-DOC LVLF](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/500d1b05-cd15-46af-bc8f-03bc290d1bdd)
describes two one-byte property lengths. Word sent four bytes per length
in the observed `ocsb2` list updates. The reader also checks the list
and style references in [DofrRglstsf](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/7c26c11a-060b-4dc0-a333-615fd861530c)
before identifying a standard list edit.

#### Returning to the host

Word can introduce content that the host cannot publish from the binary
text streams. When CellBridge recognizes such a change after earlier
edits, it publishes any pending text and returns `ChangeAccepted=false`
with the saved `LastKnownHostState`. This lets Word update its merge base.
An identical retry receives the same response. On a new attempt at that
revision, the host ends that participant's session with HTTP 410. With
no earlier edits, it can return HTTP 410 immediately. Word then saves the
change through MS-FSSHTTP. The host never publishes the rejected streams.

HTTP 410 tells Office the session is gone. In the observed protocol 14
recovery request, Office sent two file-partition `Cell` subrequests.
`QueryChanges` included the named properties `HostOcsWaterline_<session>`
and `OcsMatch_<session>` for the same GUID. The byte before the property
count varies across native Word requests. The reader skips that byte and
still requires both names in order with the same nonempty session GUID.
`GetCollabVectorClock`
used operation 26 and an empty stream object of type `0xA0`. CellBridge
serves the current file with no stored session properties and returns
an empty Binary Item in `0xA1`. Both reads require normal document read
access. This extension is limited to the eligible file profiles and
does not enable arbitrary property queries.

## Native synchronization and modern collaboration

The common synchronization engine remains responsible for document identity,
permissions, schema/exclusive locks, file and metadata graphs, editor tables,
saved revisions and atomic publication. A WebSocket cannot replace these rules.

RTC adds immediate communication between clients. Microsoft documents its use
for typing, presence, cursor positions and the coauthor gallery. The
[SignalR Hub Protocol](https://github.com/dotnet/aspnetcore/blob/main/src/SignalR/docs/specs/HubProtocol.md)
defines the outer message framing, not Office's payloads or document authorization.
OCS holds active document state and accumulates changes before writing
them to the host. Microsoft explicitly permits
coauthoring without OCS and describes transitions between OCS and direct host
collaboration. See [CSPP supporting services](https://learn.microsoft.com/en-us/microsoft-365/cloud-storage-partner-program/plus/services).

On Windows, three Excel processes, three Word processes and two PowerPoint
windows exchanged edits across two hosts in separate tests. See
[desktop evidence](interoperability.md#office-collaboration).

Protocol admission uses bounded FIFO waits to absorb native opening bursts
while retaining executing-request limits. RTC admission pressure returns a
transient busy result rather than an authorization denial that would remove
a valid participant. See [host request limits](package-integration.md).

Coauthor exit retries retain up to 128 recent exit receipts for the current
MS-FSSHTTP shared session. A new shared session resets the receipts.

RTC and OCS have separate switches. With the built-in repositories and stored
grants, RTC is enabled by default. So is OCS for Excel and PowerPoint. Use
`EnableOfficeRealTime = false` to disable RTC or `EnableOfficeCollaboration = false`
to disable OCS for all formats, including an opted-in Word host.

The direction of an RTC channel 4 message matters. A client can report
receive latency with `Id` and `TD`. With OCS enabled a writer can also send
`Id` and `OnBehalfOfOcs=true`. The hub handles both reports locally.

After the repository commits a new file version, the server can send
`updateNotification(4, payload)`. The second argument is a JSON string.
`Id` is a fresh event GUID in braces. `ChangeToken` and `SyncToken` are the
decimal strings for CellBridge's content version and revision number.
They can differ after a metadata revision. Neither value grants access.
Clients cannot send this envelope through `SendUpdateNotification`.
Office still fetches the changes through its document protocols.
The Excel coauthor arrival on channel 1 is separate. It carries an empty
string and can precede a save. Only a file commit generates the channel 4 hint.
See [desktop observations](interoperability.md#file-publication-notifications)
and [multi-host RTC](multi-host-rtc.md#file-publications).

## Native sharing

The native Share workflow uses SharePoint sharing contracts outside
MS-FSSHTTP. Captured personal OneDrive traffic included calls to the REST
methods `GetObjectSharingSettings` and `GetSharingInformation`, plus requests
to `/_vti_bin/DocumentSharing.svc` and `/_vti_bin/sharedaccess.asmx`. CellBridge
implements `IsOnlyClient` at the latter route and a read-only
`GetSharingInformation` REST projection. It does not implement the
document-sharing SOAP service or native sharing mutations.

Windows Word also posts to `/_layouts/15/sharedialog.aspx` for its Copy link and
Manage access commands. CellBridge maps a read-only HTML dialog at that route.
It authenticates the ordinary session cookie and does not treat the opaque
posted token as document identity or permission. When Office supplies no usable
document identifier, the dialog asks the user to choose a document from the
caller-authorized catalog. A selected resource shows its canonical file URL;
copying that URL grants no access. The owner can view existing recipients when
the host registers `ICellBridgeSharingRecipientResolver`.

Hosts can register `ICellBridgeNativeDocumentLinkProvider` to supply the file URL
shown in this dialog. The default uses the public origin and current stored path.
This hook supplies a URL; it does not change document authorization. Native
Office acceptance of the dialog is a separate check from endpoint tests.

These contracts cover different operations. MS-CSOMSPT defines
`GetObjectSharingSettings` as data for rendering sharing information and
`GetSharingInformation` as a read of a list item's sharing state. Its
`UpdateDocumentSharingInfo` operation changes recipient roles and requires
ManagePermission. The operation accepts strict or additive grant semantics,
and can request email notifications. MS-DOCSWS defines the SOAP
`DocumentSharing.svc` contract for document sharing and tokenized guest links.
Its `SetLinks` operation requires tokenized-link support and must fail with
SOAP error 17 when the server does not support it. These operations do not
establish that OneDrive and on-premises SharePoint use identical request
sequences or response shapes.

CellBridge stores grants by stable subject identifier and enforces them during
document access. It does not provide a host directory that resolves a typed
email or login to a trusted subject. Its owner-only `GetSharingAsync` and
`SetRecipientGrantAsync` service APIs read and update stored grants with lifecycle
and authority-generation checks. Native sharing endpoints must call these APIs
after resolving a recipient through the host's trusted directory.
External authorization-policy hosts own their permission decisions and
cannot be mutated through CellBridge grants. A native sharing implementation
still needs a host-provided recipient resolver and a protocol adapter around the
owner-only service API before it can add recipients. Link sharing also needs a
separate token store and access path. Until those exist, the host must not
advertise sharing or anonymous-link support.

References: [MS-CSOMSPT `GetObjectSharingSettings`](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-csomspt/a9d2273e-31ad-40c4-a90b-0a9e8d822c22),
[MS-CSOMSPT `GetSharingInformation`](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-csomspt/e8604c72-262b-490f-933f-ece357258d63),
[MS-CSOMSPT `UpdateDocumentSharingInfo`](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-csomspt/fad1d6ca-77e9-42fa-93b3-73d7747fce18),
and [MS-DOCSWS](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-docsws/78d4c36e-0916-4843-88b4-33f965d0ccd5).

## WOPI integration paths

| Path | Host contract | CellBridge fit |
| --- | --- | --- |
| Ordinary WOPI | File information, file reads/writes, authorization and WOPI locks. | Does not require FSSHTTP merely because it uses WOPI. |
| WOPI Cobalt | `SupportsCobalt` enables `ExecuteCellStorageRequest` and `ExecuteCellStorageRelativeRequest`. The `COBALT` override carries MS-FSSHTTP through a WOPI file route. | Reuse the current FSSHTTP engine through an adapter that supplies the resolved document, actor and transport context. |
| WOPI CSPP Plus coauthoring | Additional coauthor locks/table, chunked file operations, sequence numbers, token metadata and OCS/RTC discovery. | A separate integration feature. The native RTC relay does not implement this contract. |

Microsoft defines the [WOPI Cobalt operation](https://learn.microsoft.com/en-us/openspecs/office_protocols/ms-wopi/5c52df20-c7af-4446-9e65-3a1836528f09)
as an MS-FSSHTTP operation at the WOPI route. Its
[capability documentation](https://learn.microsoft.com/en-us/microsoft-365/cloud-storage-partner-program/rest/files/checkfileinfo/checkfileinfo-response)
distinguishes `SupportsCobalt` from ordinary lock and update support.

The [CSPP Plus contract](https://learn.microsoft.com/en-us/microsoft-365/cloud-storage-partner-program/rest/files/checkfileinfo/checkfileinfo-csppp)
separately requires `SupportsCoauth`, the collaboration service endpoints and
other metadata. Setting it also promises `GetCoauthLock`, `RefreshCoauthLock`,
`UnlockCoauthLock`, `GetCoauthTable`, `GetChunkedFile`, `PutChunkedFile` and
`GetSequenceNumber`. It must not be enabled solely because a native WebSocket
test succeeds.

### WopiHost

WopiHost's proposed [CellBridge integration](https://github.com/petrsvihlik/WopiHost/pull/735)
uses `ICobaltProcessor` for MS-FSSHTTP carried by WOPI for Office Online Server.
The common FSSHTTP engine is the integration point; package compatibility alone
does not establish Office Online Server editing compatibility.

Native URL discovery headers, forms authentication and the optional RTC hub
should not become prerequisites for that processor. A processor-only host can disable RTC.
Enabling it requires stored grants or an immutable versioned authorization policy,
which an existing WOPI adapter may not supply. Optional identity metadata must
come from the host's trusted user context, rather than Microsoft account aliases.

WopiHost still needs to qualify its real OOS request framing and preserve any
required SOAP/MTOM transport context. It also needs one write authority for WOPI
and FSSHTTP and recoverable external publication if its file store is separate.
CellBridge's base host-lock helper excludes conflicting FSSHTTP locks; it does
not implement WOPI shared/extended coauthor locks or cross-protocol conversion.
See [the package boundary](package-integration.md#wopi-integration-boundary) and
[external host reliability](external-host-reliability.md).

An adapter must use shared locks, permission ceilings, conditional external
publication and verified acknowledgements. Use the indexed repository and
service APIs rather than loading complete document state or history.
`SharedDocumentLocks.ReadAsync` provides authorized lock observation.

Content no-ops also require destination verification. An empty outbox alone
does not establish that the external destination still matches the acknowledged
revision. Use indexed delivery and revision reads for that decision. A test
destination does not establish a production revision-store adapter.

## Support direction

Keep the published FSSHTTP contract and existing binary profiles in the shared
engine. Keep native RTC discovery and transport optional. Adapt WOPI Cobalt at
the host boundary, preserving the same document identities, authorization,
revision store and publication fences. Treat CSPP Plus as a distinct optional
host integration if a consumer needs it.

Test these paths separately: native file URL without RTC, native URL with RTC,
WOPI Cobalt against real OOS, and CSPP Plus only when its full host contract is
implemented. A capability can change the client's workflow even when the file
bytes and underlying protocol engine are unchanged.
