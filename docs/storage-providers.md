# Storage providers and reusable hosting

CellBridge stores canonical protocol graphs and typed document metadata. A
`DocumentPackage` identifies an immutable graph root, reconstruction version,
byte length and chunk-tree digest. Each revision references its ZIP validation
index. Changes can reuse the existing graph elements and verified entry metadata.

The `CellBridge` package contains the protocol and storage contracts.
`CellBridge.AspNetCore` supplies HTTP endpoints and hosting registration.
PostgreSQL and SQL Server providers use the same normalized repository operations
with their own EF mappings and migrations. Document and Lists packages have
independent dependencies and schemas. All shipping CellBridge packages use the
same beta version and target .NET 11.

See [tested environments](supported-environments.md), the
[design decision](office-storage-design.md) and the [host update procedure](#updating-a-host).
Database and filesystem durability still require qualification on the deployment's
actual storage. Live Office editing against SQL Server remains unverified.

## Consume the packages

Initialize the database with setup credentials and all hosts stopped. Constructors,
registration, health checks and requests do not create or migrate schemas.
Use the provider's migrator or call `InitializeAsync` on a
`PostgreSqlStateStore` or `SqlServerStateStore` constructed with setup credentials.
Use a separate instance with restricted runtime credentials in the host.

The setup tool accepts `PostgreSql` and `SqlServer` for `Storage:Provider` or
`Lists:Provider`. It defaults to PostgreSQL when the relevant setting is absent.
It rejects empty or unknown values before selecting a database.
Use `CellBridge.Storage.Setup --help` or `CellBridge.Lists.Setup --help`
to check the accepted options without connecting to a database.

`CellBridge.Lists.Setup` and `CellBridge.Storage.Setup --initialize-lists`
use `Lists:Provider` and prefer `ConnectionStrings:lists-admin` over
`ConnectionStrings:lists`. Supply setup credentials and a separate
`Lists:RuntimeRole`. Set `Lists:RuntimePassword` for provisioning and
the runtime health check. For a PostgreSQL role already provisioned by
an operator, the standalone Lists tool also accepts just the role name.

For PostgreSQL:

```csharp
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;
using Npgsql;

var limits = new StorageLimits();
await using var setupSource = NpgsqlDataSource.Create(setupConnectionString);
await new PostgreSqlStorageMigrator(setupSource, limits).MigrateAsync();
```

The runtime host uses its own credentials:

```csharp
using CellBridge.AspNetCore;

var builder = WebApplication.CreateBuilder(args);
var source = NpgsqlDataSource.Create(runtimeConnectionString);
builder.Services.AddSingleton(source);
var content = new PostgreSqlContentStore(source, limits.MaxObjectBytes);
var documents = new PostgreSqlStateStore(source, limits, content);
var provider = new StorageProvider(documents, content, limits);
builder.Services.AddCellBridge(provider, multipleInstances: true,
    configure: options =>
    {
        options.OfficeRealTimeRedisConnectionString = redisConnectionString;
        options.OfficeRealTimeRedisNamespace = "customer-workspace-documents";
    });

// Register authentication and map validated claims to cellbridge:subject.
var app = builder.Build();
app.UseAuthentication();
app.UseAuthorization();
await provider.CheckHealthAsync();
app.MapCellBridge();
app.MapHealthChecks("/health");
await app.RunAsync();
```

See [authentication integration](authentication.md#reusable-hosts) for the subject
claim and Office sign-in exchange. Stored document grants deny access by default.
See [Office collaboration](package-integration.md#office-collaboration) for
shared OCS storage and [multi-host RTC](multi-host-rtc.md) for Redis and
connection affinity.
The host must authorize document creation and provide the authenticated actor.
GUID-first creation/import overloads preserve a host's stable resource identity.
Unknown resource IDs never fall back to a path or create a document.

### Pending Office edits

The in-memory repository holds OCS rooms until they are closed or the
repository is disposed. PostgreSQL and SQL Server keep rooms across restarts.
Room cache eviction has no effect on stored edits. A pending room has no
expiry. The repository refuses competing file changes, restores, renames and
deletion until a writer publishes the edits or the owner
[discards the abandoned room](package-integration.md#recover-abandoned-edits).
An owner with write access can discard only after all participant tickets,
editor leases, schema leases, exclusive locks and host locks have expired
or been released. Discard removes the selected room and its records in one
operation. The published file, content version and history stay intact.

Implement `ICollaborationRepository.ReadPendingCollaborationAsync` using one
consistent view of the pending room and its participant headers. Return the
latest participant expiry in UTC, including readers. A null expiry means the
room has no participants. Reject malformed membership data. The built-in
providers select the existing `PendingCollaborationRead.MemberPrefix` records
and apply `PendingCollaborationRead.LatestExpiry` to each header, starting
with null. They read no file or upload pages. Document schema version 2
already stores these headers.

Under the same document guard used for publication, compare the expected
resource ID and head state version and call `CollaborationChange.Matches`
against the current head and room before applying a change. These checks
bind a discard to the selected lifecycle, content version, room epoch and
room version. Joins, renewals and edits advance the room cursor. Changes
to editors, locks and stored grants invalidate the head selection. A failed
comparison must leave the entire room intact.

### SQL Server setup

For SQL Server, initialize separately:

```csharp
using CellBridge.Storage.SqlServer;
using Microsoft.EntityFrameworkCore;

var setupOptions = new DbContextOptionsBuilder<SqlServerDocumentDbContext>()
    .UseSqlServer(setupConnectionString).Options;
await new SqlServerStorageMigrator(setupOptions, limits).MigrateAsync();

var runtimeOptions = new DbContextOptionsBuilder<SqlServerDocumentDbContext>()
    .UseSqlServer(runtimeConnectionString).Options;
var content = new SqlServerContentStore(runtimeOptions, limits.MaxObjectBytes);
var documents = new SqlServerStateStore(runtimeOptions, limits, content);
var provider = new StorageProvider(documents, content, limits);
```

SQL Server requires `DELAYED_DURABILITY = DISABLED` and
`ALLOW_SNAPSHOT_ISOLATION = ON`. Explicit initialization enables snapshot isolation.
Runtime credentials need access to the normalized document tables, immutable
objects/chunks and recovery receipts, and read access to the schema version.
The setup tool grants runtime read, insert, update and delete access to
`cellbridge_documents.repository_collaboration` and
`cellbridge_documents.repository_collaboration_pages`.
The setup tool grants the runtime role `VIEW DEFINITION` on
`cellbridge_documents.repository_references` so health checks can verify that
the filtered index selects pending references. This grant applies only to that
table.

### SQL Server retention permissions

Initialization and maintenance use separate credentials. The setup tool grants
runtime access without permission to migrate schemas or delete content objects.
Before enabling revision retention, rerun `tools/CellBridge.Storage.Setup` with
the SQL Server setup connection, the existing runtime role and password, and
the same `Storage:RetainLatestRevisions` value you plan to use in the host.
Setup grants that role `DELETE` on `cellbridge_documents.repository_revisions`
and `cellbridge_documents.repository_package_indexes`.
Clearing `Storage:RetainLatestRevisions` stops future revision pruning. The SQL
Server grants remain in effect. To remove them, a database administrator
can run these statements in the document database with the actual runtime role.

```sql
REVOKE DELETE ON OBJECT::cellbridge_documents.repository_revisions FROM [runtime_role];
REVOKE DELETE ON OBJECT::cellbridge_documents.repository_package_indexes FROM [runtime_role];
```

Use a non-retrying EF execution strategy. `EnableRetryOnFailure` is rejected
because CellBridge owns transactions and resolves uncertain outcomes through
receipts. Supplied options retain connection settings, timeouts, logging and
interceptors. Providers normalize migration and tracking settings on a copy.
Each operation owns its context. SQL Server and PostgreSQL pool runtime
contexts when configured with connection strings. Custom interceptors must
support reuse and concurrent operations. Do not share one context across concurrent
operations, and dispose content read streams. Database chunks and their repository
must use the same database and schema configuration.

### Provider composition constraints

`StorageProvider.Documents` is the required `IDocumentRepository`.
`StorageProvider.Content` stores immutable physical objects, and
`StorageProvider.Packages` reads verified derived packages. Every repository must
provide the typed read, publication, control, lifecycle, delivery and complete
recovery operations. There is no optional aggregate callback path.

For catalog paging, implement `ListAfterAsync` in the same `PathKey`, then
`ResourceId` order as `ListAsync`. A null key starts at the first live document.
Otherwise return up to `limit` live heads strictly after the supplied key, even
if the document at that key has since moved or been deleted. Use the same
collation and ID ordering for the comparison and the sort.

Pass consistent `StorageLimits` to the repository, content object's size limit,
provider and initializer. Pass the actual content reader to the repository when
physical objects use another backend. This lets publication verify physical
payloads and their indexed metadata before acquiring a document guard.

For PostgreSQL-inventoried filesystem content:

```csharp
var content = new PostgreSqlFileSystemContentStore(source, root,
    limits.MaxObjectBytes, shared: false);
var documents = new PostgreSqlStateStore(source, limits, content);
var provider = new StorageProvider(documents, content, limits);
builder.Services.AddCellBridge(provider, multipleInstances: false);
```

Schema setup runs independently of the filesystem content reader. Changing
the runtime configuration does not move objects. Use the
[provider portability workflow](provider-portability.md) to move a recovery
point between supported stores.

For disposable development:

```csharp
using CellBridge.Storage.InMemory;

var content = new InMemoryContentStore(limits.MaxObjectBytes);
var provider = new StorageProvider(new InMemoryDocumentRepository(content, limits),
    content, limits);
builder.Services.AddCellBridge(provider, requireDurability: false);
```

In-memory state and content disappear when the process stops. Registration with `requireDurability: true` rejects providers whose data cannot
survive a restart. Multi-instance registration also requires shared storage.
Filesystem storage supplies content only. Separate local directories on separate
machines are not shared storage.

## Run the PostgreSQL sample

Stop Aspire before building outputs used by its processes:

```sh
dotnet build CellBridge.slnx
aspire start --isolated --apphost src/CellBridge.AppHost/CellBridge.AppHost.csproj --non-interactive
aspire wait webdemo --apphost src/CellBridge.AppHost/CellBridge.AppHost.csproj --non-interactive
```

The AppHost retains PostgreSQL data in its development volume and runs explicit
storage initialization before WebDemo. Imports create only missing documents;
saves do not write back to the import directory. Removing the database volume
removes its persisted data. See [account setup](authentication.md#first-setup).

Outside Aspire, run explicit setup before starting the host:

```sh
dotnet run --project tools/CellBridge.Storage.Setup
```

For PostgreSQL, supply the setup connection through `ConnectionStrings__cellbridge`.
For SQL Server, set `Storage__Provider=SqlServer` and supply
`ConnectionStrings__documents`, `Storage__RuntimeRole` and
`Storage__RuntimePassword`. Both database providers require document schema
version 2. The `20261229064851_AddRepositoryCollaboration` migration adds room and
blob-page storage and upgrades `20261227120000_InitialNormalizedDocumentStorage`
in place. Setup rejects unsupported migration histories and leaves their data in
place.
The provider health check verifies access to the package index table
before writing its content probe. Lists and authentication have independent
schema histories.

### Configuration

Environment variables use double underscores, such as
`Storage__ContentProvider=FileSystem`.

| Setting | Meaning |
| --- | --- |
| `Storage:Provider` | `PostgreSql`, `SqlServer` or explicitly volatile `InMemory`. Aspire defaults to PostgreSQL. |
| `ConnectionStrings:cellbridge` | PostgreSQL connection string, supplied by Aspire in local development. |
| `ConnectionStrings:documents` | SQL Server document connection string. |
| `Storage:ContentProvider` | `PostgreSql` or `FileSystem` for PostgreSQL repository storage. |
| `Storage:ContentRoot` | Absolute filesystem content directory, required for filesystem objects and their collection. |
| `Storage:MultipleInstances` | Require shared repository and content guarantees. |
| `Storage:SharedContent` | Operator declaration that the filesystem root is actually shared and has verified flush/rename behavior. Default false. |
| `Storage:RetainLatestRevisions` | Optional number of recent application revisions to retain at each new publication. See [retention and upgrades](revision-history.md#retention-and-upgrades). |
| `Protocol:MaxRequestBytes` | Maximum SOAP/MTOM body, default 128 MiB. |
| SOAP XML limit | Fixed 16 Mi characters, independent of the HTTP body limit. Inline base64 reaches this ceiling before a 128 MiB transport body. |
| `Protocol:MaxConcurrentRequests` | Cellstorage POSTs and current/history document GETs share eight active requests per process, including chunk reads and delivery. Excess requests return HTTP 503. |
| `Protocol:MaxConcurrentRequestsPerSubject` | Shared active-request limit per authenticated subject, default 2. Excess requests return HTTP 429. |
| `Protocol:RequestTimeout` | Absolute deadline through request reading, chunk reads and response delivery, default `00:02:00`. |
| `Protocol:PublicOrigin` | Optional fixed external HTTPS origin. Without a fixed Office/Protocol origin, configure specific remote `AllowedHosts`. |
| `Protocol:MaxMtomParts` | Maximum MIME parts per request, default 128. |
| `Protocol:MaxMtomHeaderBytes` | Maximum header bytes per MIME part, default 16 KiB. |
| `Protocol:CaptureDirectory` | Optional correlated raw traffic capture directory. Disabled by default. |
| `Protocol:MaxCaptureBytes` | Per-process capture limit, including existing evidence, default 1 GiB. Use a separate directory per process. |

### Deployment constraints

`SharedContent` does not turn a local directory into shared storage or change its
permissions. Every host and recovery environment must see the same objects.
New content directories use Unix mode `0700`; new content, spool and recovery
files use `0600`. Existing permissions are preserved. Shared filesystem hosts
should use the same operating-system identity, or explicitly configured restricted
ACLs that also cover newly created files. On Windows, files inherit the parent
ACL. Restrict content, recovery output and service temporary directories.

Request bodies larger than 256 KiB, whole-file uploads and content writes can
use temporary files. HTTP MTOM queries reuse immutable buffers and files
directly. For other data, [response staging](protocol-version-decision.md#response-serialization)
uses a temporary file above 256 KiB. If the file cannot be created or
extended, budget up to `MaxGraphBytes` of staged data in RAM per request.
Aspire points `TMPDIR`, `TMP` and `TEMP` at `artifacts/tmp`
by default. `Parameters__TemporaryDirectory` overrides it. Other hosts can set
the operating system's temporary directory before starting the process. Use a
private disk-backed directory. A `tmpfs` temporary directory consumes RAM.
Normal operation removes scratch files on close. Interrupted processes can
leave files that require explicit cleanup.

Body staging does not eliminate parsing allocations. Eight requests at the
128 MiB body limit can allocate 1 GiB for bodies alone, before graph and parsing
objects. Request concurrency is not a process memory limit, and direct service
calls do not use HTTP admission limits. Set sizes and concurrency for the host's
available memory.

## Package reads and validation

The file graph determines chunk order. CellBridge resolves the selected
storage index, cell, revision and file objects. It checks references, cycles,
represented sizes and limits while building a `FileChunkMap` from metadata.
A chunk can occupy part of a framed object group or a separate BLOB. The
physical `ContentHandle.Sha256` covers the complete stored element. The
leaf's `DataSha256` covers only its file bytes.

`DocumentPackage.PackageDigest` uses `ChunkTreeDigest` over the ordered
nonempty leaf lengths and SHA-256 values. It also binds total length and
leaf count. Rechunking identical bytes can change this digest. Use
`ContentSha256` for the optional flat hash recorded at creation or whole-file
upload. To obtain a flat hash for any revision, hash its open package stream
as you read it. ETags and Office wire hashes retain their own semantics.

`ChunkMapStream` checks the map against the package descriptor on open.
Seeking reads no payloads. Reading fetches and verifies each intersecting
physical element and checks the corresponding file slice before returning it.
Independent views of one download share verified slices and a cache that
retains up to 4 MiB or one larger element by default. Each view has its own cursor.
A small read can require a large object when a client groups many parts
together. Corruption in an untouched element surfaces when the element is
read or during offline validation. An error after HTTP output starts can
interrupt the transfer.

Current and historical downloads use the same authorization and admission
rules. HEAD and matching conditional GET requests can return metadata without
opening content. A single satisfiable range returns HTTP 206 and opens only
the covering chunks. Multipart ranges fall back to a full response. The
server rechecks access and lifecycle after the first read and before sending
headers. A slow transfer occupies its slot through completion, disconnection
or the request deadline. Direct service calls need caller-managed admission.

Host creation accepts opaque content as well as Office files. For DOCX, XLSX
and PPTX paths it recognizes ZIPs by their signature or end record and
validates them before writing graph elements. DOCM, XLSM and PPTM paths
always require a validated [macro-enabled package](macro-enabled-office.md).
The first file publication
records whether the host accepted opaque bytes. Internal recovery verifies
those bytes against the original flat SHA-256, even after a rename. They
cannot supply a ZIP index. Protocol file saves and whole-file Office uploads
always require a valid package for the selected extension. After a rename,
internal recovery checks each Office revision using the main part in its own
package metadata.
Portable archives require an index for Office ZIP revisions and check each
package against the selected path. [Text notes and standalone OneNote files](notes-storage.md)
use whole-file validation and the regular file graph. [Online OneNote files](onenote-online.md)
store graph metadata and an attachment directory before the attachment bytes.
Scoped queries and page edits can reuse immutable attachment chunks. Reading
an older section without this directory still loads its full graph.

The first HTTP download, HEAD or range request for an online revision can
require a full standalone export. The process caches up to 16 exports and
128 MiB in total. Exports over 256 KiB use temporary files when available.
Every request still checks access to the selected revision. Eviction or a
restart forces a new export.

For Office saves, CellBridge reads the ZIP end record and central directory,
checks the file type and bounds each local record by the next record or
directory. Each validated entry records the local header and record lengths,
compression settings, CRC, actual expanded size, SHA-256 and ordered slices
of the complete local record. Each slice identifies a leaf by its file-byte
digest, offset within that leaf and length. The package descriptor binds the
index with `ZipIndexSha256`. A delta save fails before staging if the recorded
parent index is missing or its checksum differs. Some desktop Office files
include zero padding after a DEFLATE stream. Validation accepts that padding
and checks the DEFLATE end marker, expanded length and CRC.

A changed central-directory offset alone permits reuse. The entry name,
flags, method, sizes, CRC and exact local-record slices must still match.
New or modified entries undergo local-header, descriptor, decompression,
size and CRC checks. Both reused and freshly verified expanded sizes count
toward `MaxDocumentBytes`. These checks do not certify every Office XML part
or establish desktop compatibility.

For macro-enabled files, the index also binds summaries of the main part,
content types and relationships. Validation reuses a summary only after
checking the part digest. Changes to the set of VBA-owned parts also require
rechecking which relationships target them. Older indexes and parts that
exceed the summary limits require reading the corresponding XML again.

The browser editors, in-process MCP handles and the Excel and PowerPoint
operations endpoints prefetch the ZIP directory and relevant XML
asynchronously within the cache budget. One batch can cover parts at
different offsets without reading the media between them. Synchronous
readers can still fetch parts outside that budget.
Word and PowerPoint can project image URLs and dimensions from the verified
index. An authorized
`/images/{digest}` request fetches the selected image on demand. A matching
`If-None-Match` can return 304 from the authorized projection. Rewrites
combine replacement records and a rebuilt directory with existing file
ranges. A save can reference a self-contained leaf group directly. If a
retained group has other bindings or a separate BLOB, the save inherits
the selected parent revision to preserve its effective object definitions.
Repeated saves that retain such a group extend the revision chain. Cuts
through a leaf require reading and reframing the surviving bytes. A delta
can combine adjacent small XML edits and cut XML ranges in one new leaf
of up to 64 KiB. It keeps whole parent leaves, binary records and the ZIP
directory separate. Whole-file imports isolate binary records and large
ZIP entries to improve reuse. Excel SDK edits
collect changed and deleted parts in a writable overlay. Standalone byte
inputs and interleaved OPC pieces can require a contiguous package.

Payload work depends on the changed or requested chunks and expanded
entries. The graph metadata, ZIP directory and validation index still scale
with the number of bindings, leaves and entries. Full downloads, full uploads
and recovery can process the entire file.

## Commit and retry behavior

Save preparation reads a coherent current control view, selected bindings and
explicitly affected mapping keys. Immutable elements and metadata use scoped,
targeted lookups. Ordinary controls, metadata reads and package downloads do not
decode a retained `DocumentState` aggregate or enumerate application history.

Immutable physical input is staged and verified before the affected document's
publication guard. Publication obtains provider time and checks current authority,
lifecycle, receipts, coordination and mapping fences. It atomically accepts the
new roots, indexed records, document counters, receipt and any outbox entry.
PostgreSQL uses affected-head row locks and repeatable-read snapshot reads.
SQL Server uses affected-head update locks and snapshot reads. Ordinary operations
do not take provider-wide publication or namespace gates.

Storage-index wire elements are transmission envelopes. Key updates apply
atomically without replacing unrelated mapping keys. Providers keep current
mapping values and historical visibility intervals, with logical root identities
for selected versions. Raw incoming index envelopes do not accumulate as canonical
graph objects.

Current bindings support latest-version reads. Immutable effective changes and
synchronously prepared checkpoints support historical reads. The shipping policy
bounds a replay tail at 128 publication changes and 1 MiB of encoded changes.
Providers reject a publication that requires a checkpoint but omits it. These
prototype bounds require measurement before tuning; they are not a throughput
qualification.

Receipts bind an operation to its digest, actor, lifecycle and accepted result.
A current accepted retry reuses the receipt without publishing another version.
Protocol replay rejects a superseded file content version or metadata index.
Whole-file and restore receipts retain their accepted immutable revision.
Unknown commit outcomes require receipt lookup before retrying. Current access is required for replay; an old
accepted save does not restore revoked permissions. Genuine ownerless legacy
receipts remain preserved and cannot authorize replay.

A stale preparation returns a reprepare result. Explicit client coherency
preconditions still produce their protocol error. Metadata publications can add
an application revision while retaining file bytes, file content version and file
authorship/modification fields. Changed file publications advance the file version
and enqueue delivery when a destination is bound. A whole-file unchanged retry
can record its receipt without adding an application revision.

The whole-file save path validates the uploaded ZIP and its expanded size on
a private staging file. It uses the checked ZIP record offsets to build the
graph from that file with a reusable 1 MiB buffer. The framed elements stay
in memory through publication. The service resolves the graph and verifies
the path, length and SHA-256 digest against the input before publishing.
Protocol saves and restores validate the selected graph through its chunk map.
A whole-file upload with the same length as a delta revision may compare both
streams when the revision has no recorded flat hash.

Supported operations commit independently. A later failing operation does not
undo an earlier accepted save. Unsupported partial upload modes remain explicit
errors; hints do not enable partial-upload support. Session, permission and lease
changes use typed controls under the document guard. Waiting does not extend a
lease because the provider reads authoritative time after acquiring the guard.

PostgreSQL requires `fsync=on`, sets `synchronous_commit=on`, and uses five-second
lock and 30-second statement timeouts. Read from the primary. Replication failover
must preserve acknowledged commits. SQL Server requires delayed durability to be
disabled. A storage failure never switches the host to volatile storage.

## Filesystem writes and retention

Physical writes accept non-seekable streams, enforce the object limit and publish
complete immutable objects under their SHA-256 keys. The filesystem store hashes
stream input while writing a private temporary file in the content directory.
For a prepared save it reuses the digest of each private, immutable buffer.
When the key already exists, it verifies the file and checks any PostgreSQL
reservation without writing another temporary file.
It flushes the file to disk before renaming it. With PostgreSQL, the store commits
the object reservation before publishing the file. Linux synchronizes directories
and newly created parent entries. Windows uses `MOVEFILE_WRITE_THROUGH` for the
rename. If the key already exists, the store verifies the existing file before
reusing it.

Reads verify length and SHA-256. Filesystem reads verify before returning a stream.
PostgreSQL verifies chunks while streaming. Dispose every returned stream.

Application revisions, immutable protocol records, operation receipts and pending
deliveries have separate purposes. Controls update small current records instead
of appending complete provider snapshots. Historical packages select their
immutable graph root and resolved bindings. Exports include the normalized
records, BLOB metadata and ZIP indexes for the selected document lifecycle.

### Collect orphan content

When SQL state and content use the same configured database, Office, whole-file
and restore saves buffer up to 8 MiB and 64 provisional objects in owned memory.
The provider validates their graph records before opening the write transaction,
inserts the payloads, then locks the affected document row and publishes its
records, limits, receipt and delivery together. Rejection, replay or cancellation
before commit rolls back tentative content. An uncertain commit still resolves
through the operation receipt. Physical content and its document ownership charge commit together.

External content stores and saves that exceed the provisional buffer instead
reserve capacity in the affected document before writing new physical content. Each unique handle and its ownership record
count toward `MaxDocumentStoredBytes`, including when the save later fails.
Reservation takes that document's row lock and does not advance its version.
Repeated attempts with the same handle reuse the charge. Publication completes
the ownership records in its transaction without charging the payload again.
No provider-wide counter or bucket participates.

A pending reservation may have complete bytes, partial external staging, or no
physical object after cancellation or a failed write. Recovery preserves its
descriptor and charge without treating it as published content. Only offline,
quiescent collection releases unused reservations. Raw `IContentStore` writes
are trusted storage operations outside this document admission contract. Fresh
document creation remains a separate host-authorized operation with no global
document-count limit.

Failed staging can leave unreferenced physical objects. Interrupted filesystem
writes can leave `.tmp` files. File age and the latest package alone cannot
establish that an object is unreferenced.

Use the setup tool to preview orphan content on PostgreSQL or SQL Server.

```sh
dotnet tools/CellBridge.Storage.Setup/bin/Release/net11.0/CellBridge.Storage.Setup.dll --collect-orphans
```

Supply the maintenance connection as `ConnectionStrings:cellbridge` for
PostgreSQL. For SQL Server, set `Storage:Provider=SqlServer` and use
`ConnectionStrings:documents`. Set `Storage:ContentRoot` for a PostgreSQL
filesystem store. Collection needs only the configured maintenance connection
and storage settings. Stop every host, reader, writer and delivery worker before
adding `--apply --quiescent` to the command. Collection preserves published
physical references, including those owned by tombstones and recreated ancestors.
It checks complete normalized metadata and reference inventories before deleting
orphan candidates. Missing reference records fail collection before any deletion.
Deletion and recreation reject a document with pending delivery entries.

SQL Server exposes the same explicit operation:

```csharp
var maintenance = new CellBridge.Storage.SqlServer.StorageMaintenance(setupOptions, limits);
var preview = await maintenance.CollectOrphansAsync();
var applied = await maintenance.CollectOrphansAsync(apply: true, quiescent: true);
```

Apply releases pending reservations and deletes only unreferenced objects/chunks.
It does not prune graph history.
Use maintenance credentials with content deletion rights. In-memory storage has
no persistent collector.

### Backup and recovery

`IDocumentRepository` requires complete provider recovery. A coherent capture
contains every normalized identity, including retired documents; immutable graph
records and intervals; mappings and logical roots; binding changes/checkpoints;
application revisions; permissions; receipts; outbox records; path claims and
physical references. Capturing only current heads and application revisions would
lose intermediate protocol publications.

Import validates complete normalized bundles and referenced content. It publishes
all document state and the archive operation's stored receipt atomically into an
empty namespace. A repeated accepted archive operation returns its receipt; a
conflicting fingerprint fails. A lost commit response is resolved through that
ledger. Recovery-only coordination does not participate in ordinary requests.
Current portable recovery rejects host-owned authorization bindings and active
editor sessions or leases. See [portable recovery](provider-portability.md).

Native database backups are a separate operational choice. With filesystem
content, preserve every immutable object referenced by the database recovery
point. Backup recovery points are not collector roots. Test the chosen restore
process, retain matching content and never replace missing objects by reseeding.

### Updating a host

1. Record package versions, database schema, content configuration and credentials.
   Keep the prior binaries and configuration.
2. Stop all writers and delivery workers. Back up the database and referenced
   filesystem objects. Test restoration separately.
3. Update shipping CellBridge packages together and build matching setup tooling.
4. Run explicit initialization on a fresh database or one with a supported
   normalized migration history. Setup upgrades normalized version 1 to
   version 2. Keep earlier database layouts with their matching binaries.
5. Start one host and verify health, identities, permissions, downloads and a
   save/reopen cycle before enabling other writers or delivery workers.

Initialization does not downgrade databases. Rollback requires stopped writers
and restoration of the matching prior database, content, binaries and settings.
Keep old writers off the new schema.

## Implement a provider

Implement `IDocumentRepository` and `IContentStore`, then compose a
`StorageProvider`. Repository durability and sharing flags describe actual backend
guarantees. The complete configuration must satisfy restart-persistence and multi-host registration requirements.

### Repository contract

Return detached typed records. Keep the current `DocumentHead` bounded; application
history, receipts, graph records and outbox entries have indexed records of their
own. Multi-record reads must be coherent. Identity lookup has one explicit target;
unknown resource IDs cannot resolve through a URL fallback.

Dispatch typed controls through `DocumentControlReducer`. Publication must honor
actor/authority generations, lifecycle, coordination, prepared file versions,
operation receipts and affected mapping preconditions. Invoke no arbitrary
whole-history callback. `ReserveContentAsync` checks current write authority and
charges new handles under the affected document guard before physical staging.
Publication takes that guard again and commits the document records together.
Matching SQL providers can also implement `IAtomicDocumentPublisher` to insert
owned provisional content and publish the document in one transaction. They must
roll back those inserts on every rejected or replayed publication, validate the
supplied bytes before taking the document guard, and preserve content-key lock
ordering. This optional operation does not replace external staging admission.
Preserve pending reservations after cancellation or an uncertain commit; their
bytes may already exist. Do not retry an arbitrary mutation after an unknown
commit outcome.

Mapping serial claims retain their scoped key/target meaning. Mapping updates
change only requested keys. Persist the current catalog's visibility intervals,
current resolved bindings and historical effective changes/checkpoints. Historical
reads replay a bounded tail from a checkpoint. Full mapping enumeration is an
explicit query/export operation; ordinary preparation reads only affected keys.
Keep package readers and control-only operations independent of retained history.

Providers can implement `IIndexedGroupBatchSource` to fetch object definitions
for multiple groups in one coherent read. Keep results within the requested
document generation and partition. Return one entry per distinct group ID in
the request, with definitions in ordinal order. Use an empty immutable array
for a group with no objects and a default array for a missing group. Providers
without this interface continue to resolve each group through `ReadGroupAsync`.

### Content and package contracts

`IContentStore.WriteAsync` returns a handle only after the provider stores the complete immutable
object according to its declared persistence guarantees. Never recycle keys or
hide corruption. Check all aliases before caching or deduplicating a key.
`IContentBatchReader` and `IContentBatchWriter` may batch object operations while
preserving length/hash checks, cancellation and atomic batch failure.

Stores used for ordinary document saves must return the lowercase SHA-256 digest
as both `Key` and `Sha256` for new content. This lets the service reserve a known
handle before any committed write. All bundled stores follow this rule. Trusted
offline recovery can still remap provider-specific keys, and retained historical
handles remain readable; that does not qualify an arbitrary-key writer for new
document saves.

Implement `ReadBlobMetadataAsync` and `ReadPackageIndexAsync` for scoped,
immutable metadata reads. Return the selected parent index in file save
preparation. Publish new BLOB metadata, validation indexes, references and
their storage charges atomically with the revision. Revisions in the same
document lifecycle can share an index by package digest.

`IDocumentPackageReader` opens an exact immutable version. The
`GraphDocumentPackageReader` constructor takes a map loader, content store,
document and object limits, and an optional ZIP index loader. A package
descriptor is independent of the physical keys used by the provider.

### Stream large Office packages

Use `CellBridgeDocumentService.ImportStreamAsync` to create a document from
the remaining bytes of a readable stream. It leaves the input open and
preserves existing paths. Use `SaveWholeFileIfCurrentAsync` with the selected
lifecycle, revision and lock to replace a package. The service spools the
input to a private file for ZIP validation and graph verification. It keeps
chunk descriptors in memory and writes distinct payloads in batches of up
to 16 groups. Large replacements stage only new groups after checking graph,
history, receipt and delivery limits. Existing groups keep their identities
and serial numbers. ZIP64 packages use fixed-size chunks of up to 1 MiB.

For example, these environment variables allow a 10 GiB package with room
for a second, different version. Set the same limits for the admin tool and
the host. Choose budgets for the actual number of retained versions and
pending external deliveries.

```sh
export Storage__MaxDocumentBytes=10737418240
export Storage__MaxGraphBytes=25769803776
export Storage__MaxDocumentStoredBytes=34359738368
export Storage__MaxPendingExternalBytes=21474836480
```

Streams for paths outside the supported Office package formats are also
limited to `Array.MaxLength` bytes on both import and whole-file save.
The document limit also applies to expanded ZIP bytes. The central directory
has a separate 16 MiB limit and at most 100,000 entries. The existing VBA
validation limits still apply. Use a disk-backed content store and allow space
for the full private copy per active upload, plus any macro rewrite. Keep
`MaxObjectBytes` large enough for the largest individual group or manifest.
The in-memory content store keeps all stored bytes in the process.

For resumable imports and conditional saves, pass a `ResumableFileTransfer`
to `ImportResumableAsync` or `SaveResumableAsync`. The host supplies a private
directory, stable transfer ID, length, whole-file SHA-256 and a callback
that opens the same immutable source at an absolute byte offset. The returned
stream must end at the declared length. CellBridge disposes it. Reuse the
same actor, target and source details on retry. For a save, also reuse the
operation key and version expectations. The normal lock and write checks
apply when publication resumes.

```csharp
var transfer = new ResumableFileTransfer(stagingDirectory, transferId,
    length, expectedSha256, openAtOffset);
var result = await service.SaveResumableAsync(resourceId, transfer,
    operationKey, actor, lifecycle, revision, lockToken, cancellationToken);
```

Each complete 4 MiB block and the final short block are flushed before their
SHA-256 records. After interruption the service verifies the local prefix,
discards the first damaged block and everything after it, then requests only
the missing suffix. A complete staged file can retry publication without
opening the source. A whole-file digest mismatch resets the transfer.
Publication still validates the package and graph. An accepted save can
replay from its receipt without fetching the source. If cleanup was interrupted,
a matching receipt lets the retry remove its own checkpoints under the same
exclusive lease. An import retry at an existing path removes its checkpoints
only when the published length and SHA-256 match the transfer.

Keep checkpoints outside web and import roots. Use trusted parent directories,
owner-only permissions on Unix and a restricted parent ACL on Windows.
Parent aliases are resolved before use. The checkpoint directory itself
and its files must not be symbolic links or reparse points.
Retries after a process restart need the same persistent files and exclusive
file locking. A cleanup failure leaves the committed result intact.
Limit concurrent transfers and expire abandoned files while writers are
stopped. Their disk usage falls outside the document's storage quota.

Keep protocol POSTs bounded by `MaxRequestBytes`. A large package can use
small native `PutChanges` requests and paged `QueryChanges` responses. In-process
callers should set `MaxDataElements` to a byte budget and carry the returned
knowledge to the next page. For downloads, request a single byte range with
`If-Range` and the original ETag. Check the host and proxy timeouts for slow
connections. Resumable transfers are a host API. They do not add a partial
or multi-request FSSHTTP upload operation or change desktop Office limits.

### Recovery contract

`IIndexedRepositoryRecovery` includes whole-provider capture, receipt lookup and
atomic import. `NormalizedDocumentSnapshot` uses format 2 and
contains provider-independent domain records. Do not export EF rows or silently
omit history. Validate duplicate/cross-scope identities, intervals, bindings,
immutable metadata, package roots, physical references and counters before import.
The receipt ledger commits with every imported head.

## Limits and qualification

`StorageLimits` bounds individual operations and documents. Providers do not cap
total stored bytes or document count, and independent documents update no shared
usage counter or allowance bucket.

| Setting | Default | Scope |
| --- | --- | --- |
| `MaxDocumentBytes` | 128 MiB | Derived package and expanded ZIP bytes. |
| `MaxGraphBytes` | 512 MiB | Retained canonical element payload bytes per document. |
| `MaxGraphElements` | 100,000 | Retained canonical element records per document. |
| `MaxDocumentStoredBytes` | 1 GiB | Canonically charged metadata and unique document-owned physical references. |
| `MaxObjectBytes` | 512 MiB | One physical content object. |
| `MaxSaveReceipts` | 10,000 | Protocol operation receipts per document. |
| `MaxHistoryRevisions` | 1,000 | Hard limit on application revisions per document, including revisions protected by receipts or pending deliveries. |
| `RetainLatestRevisions` | Unset | Number of newest revisions kept at each publication, including the incoming revision, plus any protected older revisions. Valid values are 1 through `MaxHistoryRevisions`. |
| `MaxRestoreReceipts` | 1,000 | Keyed restore receipts per document. |
| `MaxWholeFileSaveReceipts` | 10,000 | Keyed whole-file save receipts per document. |
| `MaxRetiredPathKeys` | 128 | Permanently claimed aliases per resource. |
| `MaxPendingExternalRevisions` | 128 | Pending delivery entries per document. |
| `MaxPendingExternalBytes` | 1 GiB | Pending derived package lengths per document. |

Metadata charges use UTF-8 domain JSON, owned path strings and unique physical
reference lengths. The head's own `StoredBytes` field is serialized as zero when
charging the head, so its decimal representation does not change its own charge.
Current mapping values and their immutable intervals each occupy a charged record.
Validation indexes count toward stored metadata once per distinct package digest
in a document lifecycle. Database row and index overhead, WAL, scratch files
and process allocations fall outside these logical limits.

Creation maps quota failures to HTTP 507; file saves use Win32 `ERROR_DISK_FULL`
112. Oversized HTTP bodies return 413, and a proxy can reject a request earlier.
Defaults are admission bounds rather than qualified Office file-size claims.
Opt-in [revision retention](revision-history.md#retention-and-upgrades) removes
expired application revisions and unused ZIP validation indexes. Protocol graphs,
receipts and physical content references remain stored and count toward their limits. See
[protocol retention](protocol-version-decision.md#synchronization-knowledge).
