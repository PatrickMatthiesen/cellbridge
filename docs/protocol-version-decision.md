# Protocol scope

CellBridge implements MS-FSSHTTP and MS-FSSHTTPB together. MS-OCPROTO describes
how Office discovers and uses these protocols. The
[requirements ledger](protocol-requirements.md) distinguishes implemented rules
from conditional facilities and the remaining audit. SharePoint lists, search and
unrelated APIs are outside this project's scope.

See [Office protocol profiles](office-protocol-profiles.md) for the comparison
of native OneDrive behavior, SharePoint synchronization, WOPI Cobalt and optional
modern collaboration services.

The bounded MS-SHDACCWS `IsOnlyClient` operation at
`/_vti_bin/sharedaccess.asmx` lets an idle Office client detect a coauthor
transition. It reads the same persisted transition state as MS-FSSHTTP and
requires current read access to the document identified by its transition GUID.

Authenticated root and document-directory OPTIONS advertise `X-MSFSSHTTP: 1.5`.
Microsoft 365 16.0.20527 used that discovery version for its native history workflow
in the observed OneDrive traffic and CellBridge tests. This HTTP discovery value
is separate from the inner binary protocol version below. `GetVersions` requires
at least 1.1 according to MS-FSSHTTP section 3.1.4.10. See
[revision history](revision-history.md) for catalog configuration and selectors.

## Outer SOAP protocol

MS-FSSHTTP defines the endpoint `/_vti_bin/cellstorage.svc`, the
`CellStorageRequest` and `CellStorageResponse` envelopes, and typed subrequests
such as Cell, Coauth, SchemaLock, EditorsTable, WhoAmI and ServerTime.

The SOAP action is
`http://schemas.microsoft.com/sharepoint/soap/ICellStorages/ExecuteCellStorageRequest`.
The server supports inline base64 and MTOM/XOP binary payloads. Dependency
conditions determine whether dependent subrequests execute.

`OnExecute` permits continuation after an evaluated `OnNotSupported` fallback.
It excludes failures caused by `OnSuccess`, `OnFail` or `OnExecute` dependencies,
as defined by [DependencyTypes](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttp/97e4cd04-106e-459d-89cd-95589978456c).
This distinction preserves the Coauth → SchemaLock fallback → Cell open sequence
used by Word.

`GetFileProps` supplements the selected Cell response with file properties; it
does not replace its binary graph. The default Cell selector is file contents.
The explicit metadata selector is `383ADC0B-E66E-4438-95E6-E39EF9720122`; the
editors-table selector is `7808F4DD-2385-49D6-B7CE-37ACA5E43602`.

## Inner binary protocol

MS-FSSHTTPB defines QueryAccess, QueryChanges and PutChanges, framed with Stream
Object Headers. The request signature is `0x9B069439F329CF9C` and the response
signature is `0x9B069439F329CF9D`. The standalone library defaults to binary
protocol version 12 with minimum version 11. The HTTP endpoint uses the
`SharePoint13_11` compatibility profile and writes version 13 with minimum 11.

A complete QueryChanges response includes the storage index and a Knowledge
structure as well as its data-element package. When client knowledge covers
every selected element, a version 14 request receives an empty package
and a null index ID. Desktop Office resolves the ID against that package.
Naming an absent index made Word and PowerPoint discard their knowledge and
repeat the download. Versions 12 and 13 retain the known index ID.

Bounded complete-element pages
set `PartialResult` and withhold knowledge for omitted elements and the final
waterline. The final page returns the storage index. Clients continue using
returned knowledge; each page selects the
current graph rather than a pinned revision. `MaxDataElements` starts partial
delivery at a byte threshold; the last complete element can exceed it. The
server's independent response limit remains a hard bound. Fragmented element
downloads are not implemented. Each partition retains
its own identities and serials. File-partition PutChanges applies graph changes
and validates coherency before publication. Unsupported upload modes return
explicit protocol errors.

Request-wide schema-1 hashing is implemented for selected complete inline query
groups. The [hashing guide](protocol-hashing.md) records MS-PCCRC encoding,
object ordering, excluded-data forms, full-data fallbacks and evidence limits.
`ReturnFileHash` retains the distinct SP2010/2013 ignore decision.

See [protocol support and compatibility](interoperability.md) for implemented
operations and tested clients.

## Synchronization knowledge

File queries compare client GUID/serial ranges against stored metadata before
loading payloads. Mapping serials identify mappings independently of their target
elements. New elements receive server serials above the stored high-water mark;
retries preserve existing serials. Reusing a nonnull mapping serial for a different
key or target fails before publication. Snapshots retain this metadata and reject
incomplete state. Ambiguous element serials cause conservative retransmission.
These rules follow [data-element serial assignment](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttpb/9db15fa4-0dc2-4b17-b091-d33886d8a0f6)
and [storage-index mapping knowledge](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttpb/f5724986-bd0f-488d-9b85-7d5f954d8e9a).
The PutChanges writer retains the observed legacy serial-reassignment stream shape.

Waterline-only knowledge does not establish possession. Whole-cell rounding returns
all visible elements when any are unknown. Filtered knowledge excludes withheld
elements unless the request includes them explicitly. Unknown knowledge
specializations or more than 10,000 decoded entries fall back to a complete
response after validating the exchange. Partial ranges never suppress payloads;
malformed framing fails. Optional unsupported filters are ignored by default; CellBridge returns an error
when `FailIfUnsupported` permits failure. See the [Query Changes rules](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttpb/5b8d1d29-0adf-4b29-b3d1-1a1fe8590642).

## Graph retention

The host keeps graph history because later edits can reference earlier revisions.
Even a constant-size file can have a growing chain of required parts. Object-group
metadata records [change frequencies](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttpb/507c6b42-2772-4319-b530-8fbbf4d34afd)
and carries no references. `AnalyzeRetention` resolves references within the
declaring revision and its explicit base chain, following the
[protocol data model](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttpb/6c7e4447-6ccd-4764-8dbc-17a382fb631d).
Incomplete analysis reports a lower bound only.

The standalone `Compact` API rejects incomplete analysis. The HTTP host does
not invoke it; saves reject at a storage quota rather than deleting required
history. See [storage limits](storage-providers.md#limits-and-qualification).

## Binary validation and materialization

The selected revision manifest identifies the revision named by the cell/storage
index. Materialization follows that revision's explicit object-group references;
missing objects fail even when an unrelated retained revision contains them.
Self-contained graphs can materialize with an unavailable base revision, but
retention analysis blocks compaction until dependencies resolve.

Parsing uses bounded memory views for intermediate bodies. Snapshots and public
parsed content own defensive copies of mutable input. Array materialization
validates the graph and allocates one exact output buffer. `MaterializeTo` and
`MaterializeToAsync` support non-seekable destinations and leave them open.
References, cycles, represented sizes and byte limits are validated before
writing; structural failures leave the destination untouched. I/O failure or
cancellation can leave partial output. Do not mutate `ObjectGroupGraph` during
materialization.

Data-element framing, diagnostic object parsing and PutChanges response framing
allow 33 nested stream objects. Lengths are checked before offsets are computed.
The contiguous binary writer returns independent arrays. The segmented writer
borrows element payloads until the response has finished writing.
Graphs allow 256 objects on an active path and one million visits per materialization,
including repeated references. The visit budget also bounds zero-byte expansion.

## Response serialization

SOAP responses place `ResponseVersion` and `ResponseCollection` directly inside
the SOAP body, as in the MS-FSSHTTP schema and captured OneDrive responses.
The response preserves the request's SOAP 1.1 or SOAP 1.2 envelope namespace and
uses the matching XML media type, including the MTOM root-part metadata.

For HTTP MTOM `QueryChanges`, the server checks each selected element's
length and SHA-256 before sending any bytes. The in-memory content store
lends its immutable buffers to the response. Filesystem stores verify each
object in place. The response keeps up to 32 files open and uses read-only
memory mappings for additional objects. Both forms refer to the verified
file even if another process replaces its path.

Other stores read up to 64 elements at a time. PostgreSQL and SQL Server
stream ordered chunks of up to 64 KiB each. They group up to 32 MiB of
elements per query and stream a larger element on its own. Other providers
materialize up to 1 MiB per batch and stream larger elements individually.

The server keeps up to 256 KiB of staged data in memory and writes larger
batches to a private temporary file. If it cannot create or extend the file,
it keeps the remaining bytes in pooled pages of up to 1 MiB and clears
them before returning them to the pool. `MaxGraphBytes` bounds all staged
bytes in the request, across the temporary file and memory. A rejected
query releases provisional bytes and verified handles. Queries that
exceed the budget return `RequestNotSupported`.

The request also allows up to `MaxGraphBytes` of distinct in-memory payloads
for generated indexes, save acknowledgments, and negotiated hash projections.
Completed Cells share byte-identical buffers. The server checks each proposed
Cell package against the buffers retained by earlier Cells and checks all
save payloads before publication. Negotiated hashing can require a
complete object group in memory during parsing. `IncludeHashes` writes
the hash prefix followed by the original verified bytes.
`HashesInsteadOfData` writes the replacement directly from memory. The
request releases the remaining scratch file and pages when it ends.

After verification the server rechecks access and the document lifecycle
before capture or HTTP output. Capture and HTTP use the same
verified bytes and exact `Content-Length`. The HTTP writer groups framing
and data into blocks of up to 256 KiB and reads file ranges directly into
the response pipe.

For ordinary in-memory results, `FssHttpSubResponse.SetBinaryResponse` prepares binary framing and borrows
the data-element buffers. `MtomResponseMessage` writes those segments between
the multipart headers and boundaries. Capture and HTTP use the same prepared
message and content length. Keep borrowed buffers unchanged until both writes
finish. Explicit access to `SubResponseDataBase64` materializes the contiguous
binary payload. SOAP without MTOM still emits inline base64. Raw response XML
continues to take precedence.

## Authorities

The [protocol requirements ledger](protocol-requirements.md) records normative
requirements, selected fallbacks, fixture scope and unresolved acceptance checks.
See [client coverage](interoperability.md#client-coverage) for saved-change
checks and [Office collaboration](interoperability.md#office-collaboration) for
native OCS runs. [Multi-host RTC](multi-host-rtc.md#qualification) describes
the relay checks. OneNote has separate [desktop coverage](onenote-online.md).

- [MS-OCPROTO](https://learn.microsoft.com/en-us/openspecs/office_protocols/ms-ocproto/)
- [MS-FSSHTTP](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttp/)
- [MS-FSSHTTPB](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttpb/)
- [MS-SHDACCWS](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-shdaccws/6e4c7e58-ff2b-43c5-9255-50da41fdecef)
- [OfficeDev Interop-TestSuites](https://github.com/OfficeDev/Interop-TestSuites)

Protocol types stay in the standalone serialization libraries, with unit tests.
Changes to supported wire behavior should add a focused regression and, when
client decisions may change, a real desktop test with correlated server capture.
