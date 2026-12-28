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
| RTC | Transfers transient typing, presence and notifications. | The observed service uses SignalR over a WebSocket. CellBridge's relay is enabled by default and implements a bounded observed subset. Multiple hosts require explicit Redis coordination. RTC does not publish file revisions. |
| OCS | Maintains an active collaboration session and periodically saves to the host. | The experimental single-host endpoint supports Excel `revStream`. Word's WPM formats remain unsupported. |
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

### Experimental Excel revision stream

On an opted-in host, `PropertyGet` at `/_vti_bin/cellstorage.svc` supplies
`OfficeCollaborationServiceEndpointUrl`, `WopiSrc`, `WopiAccessToken` and
`DocumentAccessTokenTtl` for authorized Excel writers. The TTL is an absolute
UTC Unix timestamp in milliseconds. The source is the canonical document URL.
CellBridge binds the protected ticket to that URL, the endpoint, document,
lifecycle, policy, identity, access limit and expiry. The server checks current
write access again on each operation. Avoid recording the discovery response
or `MOCSI-AccessToken` and `MOCSI-SessionToken` headers.

Office posts to `/_cellbridge/ocs` with `MOCSI-Override`, `MOCSI-WopiSrc`,
`MOCSI-AccessToken` and `MOCSI-ClientID`. After joining, it also sends
the three session headers returned by the host.

1. `JOIN_SESSION` or `JOIN_EXISTING_SESSION` negotiates `revStream`.
   The response supplies `MOCSI-SessionID`, `MOCSI-ClientSessionID` and
   `MOCSI-SessionToken` headers. `RequiredRequestHeaders` is a flat array
   of alternating names and values. This endpoint returns an empty array.
2. `GET_REVISION` checks the optional `RequiredHostVersion` against the file
   partition's Cobalt knowledge serial. `RevisionContent.Items` contains
   `Key` and optional `Value` fields. A value is a one-element array with
   `BlobReference`, `BlobSize` and `Attributes`. A key alone means deletion.
   `NewRevisionId` contains `SequenceNumber`, `OCSSessionId` and
   `RevisionStreamType`. A full dictionary uses format 2. A change since an
   available `BaseRevisionId` uses format 1. An idle poll returns an empty
   overlay at the same sequence. `GET_BLOBS` fetches named payloads.
3. `PUT_BLOBS` stages checked blobs for one participant. `UPDATE` can also
   carry blob frames directly. A writer must hold the matching Excel schema
   lease. The server checks the session, base, optional clock, request ID
   and revision stream. If a stale writer requests the latest content, the
   response sets `ChangeAccepted=false` and returns the intervening changes.
   Excel can submit a new update that includes those changes. An accepted
   replay returns the prior sequence without applying the edit twice.
   An idle `UPDATE` at the current base returns `{}`.
4. `main/` refers to ZIP members in the host file. `alt/` contains Excel's
   revision log. Excel can upload a workbook that covers only the first
   part of the log. The host checks the saved revision ID and the final
   value of each covered cell against the proposed workbook. It publishes
   the compressed members through the file partition graph and retains later
   edits in the room. `LastKnownHostState` tracks the last checkpoint
   independently of the current room sequence.
   `LEAVE_SESSION` removes the participant. See [checkpoint conditions and
   limits](package-integration.md#experimental-excel-collaboration).

Excel uses different JSON shapes for a read and an update. `GET_REVISION`
returns `RevisionContent` and `LastKnownHostState` as objects. For an accepted
`UPDATE`, `ChangeAccepted` is `true`, `ContainsChangeOnlyFromThisUpdate` is
`[true]` and `NewRevisionContent` is a one-element array containing the
accepted format-1 dictionary. The update also wraps `LastKnownHostState` in
a one-element array. Both responses use an object for `NewRevisionId`.
Within the host state, `VersionToken` encodes the file partition's knowledge
serial. The storage index serial can differ after a save. `OCSRevisionId` and
the one-element `LastHostFullSaveRevisionId` array identify the saved sequence.

Blob IDs encode the 16-byte little-endian SpookyHash V2 result over the
original ZIP member payload, including its compression. IDs identify bytes
for Office and confer no access rights. The 16-byte little-endian ZIP
attributes contain version 1 and compression method as 16-bit integers,
followed by CRC32, expanded length and compressed length as 32-bit integers.
The server validates uploaded content before publishing it.

The host computes IDs during ZIP validation and protects a copy with the
package digest and block position. A host with the same Data Protection keys
can reuse these IDs after a restart. Older indexes or a missing key can
require reading the compressed payloads once to rebuild the in-memory cache.
`AlreadyKnownBlobs` and `NoBlobsInResponse` suppress unnecessary transfers.
CellBridge recognizes the observed Excel exclusion filter without executing
client-supplied regular expressions. With a batch content store, the host
groups the remaining payload ranges as it streams the response.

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

Native Word, Excel and PowerPoint tests exchanged saved changes between two
authenticated editors. Word cursor indicators and Excel remote selections
appeared, but participant names remained unresolved. See
[client coverage and remaining work](interoperability.md#client-coverage) for
the tested scope and limits.

Protocol admission uses bounded FIFO waits to absorb native opening bursts
while retaining executing-request limits. RTC admission pressure returns a
transient busy result rather than an authorization denial that would remove
a valid participant. See [host request limits](package-integration.md).

Coauthor exit retries retain client/schema/subject keys for the current shared
session. CellBridge limits that session to 128 active and departed participants
to bound the retained replay state. A new shared session resets the keys. This
is a local storage limit, rather than a limit defined by MS-FSSHTTP.

RTC is enabled by default. Hosts can set `EnableOfficeRealTime = false` to disable
RTC discovery and endpoints. Excel OCS has a separate option and is off by default.

Remaining modern-collaboration work includes reliable native startup, resolved
participant identity, token recovery after interruption, server-generated notifications
after publication, measured delivery latency and additional revision formats.
Multiple RTC hosts require explicit
[Redis room coordination](multi-host-rtc.md). Native discovery must describe capabilities the
host actually provides, with its own identity and endpoints.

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
