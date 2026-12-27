# OneNote notebooks

Desktop OneNote synchronizes notebook folders over HTTPS. A notebook has one
`Open Notebook.onetoc2` index and a separate `.one` file for each section.
OneNote renders the pages. [Browser Notes](browser-notes.md) edits independent
Markdown and plain-text files. Neither feature requires the other.

## Start a notebook

For WebDemo, enable `Parameters__EnableOneNoteDiscovery=true` before starting
the development AppHost. See [the demo library](demo-library.md#create-and-open-a-onenote-notebook)
for the creation form and desktop launch link.

For a reusable host, set `CellBridgeOptions.EnableOneNoteDiscovery = true`
and configure a trusted HTTPS public origin. Map the regular CellBridge
endpoints after authentication and authorization. Create the files under a new
folder. Use the same notebook ID and section ID in the two graphs.

```csharp
using CellBridge.FssHttpB;

var notebookId = Guid.NewGuid();
var sectionId = Guid.NewGuid();
var section = OneNoteOnlineFactory.CreateSection("Notes.one", sectionId, notebookId);
var index = OneNoteOnlineFactory.CreateTableOfContents(
    "Open Notebook.onetoc2", [new("Notes.one", sectionId)], notebookId);
```

Pass each graph, its escaped path and the creator to
`CellBridgeDocumentService.CreateOneNoteFileAsync`. A null result means the
path was occupied. Creation of the two resources uses separate commits.
WebDemo claims the index first and rolls it back on a known section conflict
only when the index is still the exact version it created. After an uncertain
result, check both resources before retrying.

Grant access to the index and the intended sections individually. Folder
discovery supports HEAD and depth 0 or 1 PROPFIND. It lists only readable
immediate sections and the index. Both `/shared/Notes` and `/shared/Notes/`
work in OneNote's Open dialog. The server returns a canonical folder URL
with a trailing slash. Without a trailing slash, an accessible file at
the exact path takes precedence. Each resource has independent history
and permissions. The index itself contains section names and ordering.
Only share the index with people who may see that metadata. A missing
resource is never created by an Office lookup.

## Add a section from OneNote

On a host using stored grants and notebook discovery, the index owner
can add a section in desktop OneNote if they have document creation rights
and read and write access to the index. The starter section and each new
section have independent permissions. Share new sections separately.

The client sends a single coalesced `PutChanges` to an HTTPS path in the
notebook folder. Its expected index explicitly declares the storage
manifest and both cells absent. CellBridge checks the new graph, the
filename checksum and the parent notebook ID. The host creates the resource
only if its path is free. An identical retry at revision one returns the
previous assignment. Requests that supply a resource ID, use a limited
grant or target another origin cannot create a section this way. The
client updates the table of contents in a separate request.

## How synchronization works

The service answers complete and scoped `QueryChanges` calls using a selected
revision. A header request gets a projected index containing just the required
mappings. A native edit can arrive as several complete `PutChanges` calls.
For example, the section may link to a new page before the page and its
history context arrive. Each accepted call has its own receipt and revision.
The service verifies graph references, expected mappings, access, locks and
the document revision before publishing. Retrying the same accepted operation
at the same head returns its acknowledgement. On a stale head, requery first.

`ReadOneNoteFileAsync` returns the authorized online store for the current
revision or a selected historical revision. A nonempty `PendingCells`
collection means the page or history context is still arriving. The preceding
complete revision is available through history while retained. The service
rejects restoring such a partial revision, and HTTP download returns 409
until its referenced cells are present. A later upload creates another
revision. It does not modify an earlier incomplete one.

### Section history and Page Versions

[Saved history](demo-library.md#recover-a-saved-file) lists server revisions
of an entire section. A single edit can produce several such revisions.
Desktop **Page Versions** looks for a version history on the individual page.
The [OneNote file format](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-one/9d9201e8-6533-4587-9aeb-28b645f8aec1)
uses explicit links to prior page contexts. The server preserves supplied
contexts and does not invent a Page Versions entry for each upload.
Restarting the client cannot add absent links to a saved file.

For a section saved by desktop OneNote, a fresh `QueryChanges` response
contained the current page, a history container and a linked prior page.
The prior page had its own revision and text. This checks which versions
the service returns. OneNote controls the entries shown in its user interface.

A section can contain a history container with no prior versions. Such a
container is supported. A standalone export with a linked prior page is
currently disabled. A synthetic section passed the binary round trip but
desktop OneNote closed unexpectedly when opening it. The download returns
422 for that representation. The online graph remains available and the
server keeps its retained revisions. Use an earlier exportable revision or
save a local copy in OneNote. Keep the original file when importing.

The service stores a versioned encoding of the online graph, including element
identities, prior revision dependencies and opaque values. It currently
rebuilds the selected graph in memory and publishes a complete encoded
snapshot through document storage. Apply document and graph limits. Large
notebooks with extensive revision chains need measurement before deployment.

## Standalone import and export

Use `ImportOneNoteFileAsync` to convert a supported standalone section or
index into a new synchronizable resource. Import each section and the index
under the matching filenames. The reader selects the latest committed active
revisions and resolves dependencies and rooted objects. Copy the original
file separately if you need every byte of its prior history. The regular
[standalone storage API](notes-storage.md) keeps the supplied file bytes.

Use the document GET or a history download to obtain a standalone file from
an online resource. HEAD reports the exported length. Byte ranges and
repeated downloads of that revision use consistent bytes. Directory discovery
omits the size for online resources to avoid exporting every section.
Unsupported export representations return 422. For programmatic conversion,
use `OneNoteStandaloneReader.Read(bytes, fileName)` and
`OneNoteStandaloneWriter.Write(store)`. The overload taking a version seed
is repeatable for the same graph and seed. The underlying `OpenDocumentAsync`
returns canonical storage bytes, which include CellBridge's private graph
encoding for online files.

Both converters bound standalone files to 128 MiB. They support unencrypted
sections and indexes, current rooted content, empty history containers,
inline picture data and embedded files. External file references, unresolved
objects, encrypted sections, partial transfers and arbitrary object classes
outside the supported root layouts are unsupported. A pasted image can omit
the false invalid-data flag in the desktop profile. Its file GUID, extension
and referenced BLOB must still be present.

## Online graph format

`CellBridge.FssHttpB.OneNoteOnlineStore` reads the MS-ONESTORE §2.7
representation of a OneNote section or table of contents (TOC) from a
complete, selected `GenericPartitionGraphSnapshot`. It validates the header
and data roots, resolves current object partitions through base revisions,
and preserves the original graph and payloads.

| Kind | Storage manifest schema | Default content root JCID |
| --- | --- | --- |
| Section (`.one`) | `1F937CB4-B26F-445F-B9F8-17E20160E461` | `0x00060007` |
| TOC (`.onetoc2`) | `E4DBFD38-E5C7-408B-A8A1-0E7B421E1F5F` | `0x00020001` |

The storage root IDs and the revision root role IDs are separate namespaces.
The data cell's first Extended GUID is the wire default context. Its second
Extended GUID is the root object space ID. The header uses a fixed cell and
root object. The standard profile checks the header group ID against the transmitted
header revision ID. It accepts a revision ID that differs from the recommended
header-derived value because MS-ONESTORE Appendix A note 9 documents that
behavior for OneNote Online. Sections also require the metadata root
`0x00020031`. [Storage manifest](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-onestore/5d2c46d7-df4b-4ed3-ba27-49b7b34a31e2),
[header cell](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-onestore/07a5dc4d-0d97-4a4c-ab69-aa7957d7115c),
[revision roles](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-onestore/344c9aa5-2826-4b61-b1bb-1ef841b1b79e),
[section rules](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-one/4d4809c4-b8c0-4c4b-89b3-b319d8069639),
[TOC rules](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-one/962bee35-290f-45e7-8c82-b81e375ac0d3).

## Read and preserve a graph

Pass the data elements and the storage-index ID from a complete QueryChanges
result. If the client already has some elements, assemble the complete selected
graph before calling this API. Use `GenericGraphLimits` to bound the input and
graph traversal. The reader also bounds property parsing and nesting.

```csharp
using CellBridge.FssHttpB;

var graph = GenericPartitionGraphSnapshot.Create(package.DataElements, storageIndex);
var oneNote = OneNoteOnlineStore.Read(graph);

var header = oneNote.Header;
var rootPartitions = graph.GetObjectPartitions(oneNote.DataCell, oneNote.ContentRoot);
foreach (var cell in oneNote.DataCells)
{
    var objects = graph.GetObjects(cell);
    // Each object has its original IDs, ordered references and partition bytes.
}

// Copy the original element identities, serials and type-specific bytes.
var preserved = new DataElementPackage { DataElements = oneNote.Graph.Elements.ToList() };
var writer = new BinaryWriterEx();
preserved.Serialize(writer);
```

Use `oneNote.Graph.VisitElementsAsync` to stream retained element payloads
without copying the entire graph. File data objects use partition 2, and
`GetObjectPartitions` returns the bytes of their specifically referenced BLOB.
Property sets and unknown property values remain in their original bytes.
The adapter distinguishes object-space links from same-space context links.
It rejects cycles in object and object-space links and bounds traversal of
context links, which can form cycles. Unselected elements and superseded
payloads retain their original bytes. [MS-ONESTORE §§2.1, 2.6 and 2.7](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-onestore/),
[MS-FSSHTTPB data model](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttpb/6c7e4447-6ccd-4764-8dbc-17a382fb631d).

## Native OneDrive discovery

The optional `OneNoteOnlineReadProfile.OneDrive` follows the single group
referenced by the header revision even if the group ID was assigned independently.
It accepts a TOC or section writer version of `0x27` and a section header with a zero
static metadata JCID followed by the data partition. If this section header
omits the last writer version, `LastWriterVersion` is null.

Use `OneNoteOnlineStore.ReadHeaderCell(elements, storageIndex, OneNoteOnlineReadProfile.OneDrive)`
for a query that returned just the header cell and the storage manifest. This
method returns metadata only. The full graph reader still requires both roots.

Desktop OneNote sent MS-FSSHTTPB 14/11 queries and received 13/11 responses
from personal OneDrive. Individual complete exchanges verified the full TOC
and section header readers, including chained access HRESULTs. The reference
capture also contained cancelled requests. The save evidence below comes
from a separate live CellBridge run.

## Tested scope

On Windows x64, Microsoft 365 OneNote 16.0.20625 opened a section from a
CellBridge HTTPS host backed by PostgreSQL, created a page, edited the same
page, synchronized a PNG and an embedded text file, and closed the notebook.
After web process restarts the server recovered the saved revisions and
OneNote reopened the page with the expected content. The stored BLOBs
matched the three uploads for the picture, attached file and file icon.
Desktop OneNote opened the exported section and the re-imported and
re-exported copy. Both contained the original PNG and attached text bytes.

The attachment test used a loopback host with a test identity. The same
setup also accepted new sections, including one with accented characters.
After the web process stopped, a local edit arrived on the next explicit
sync after reconnection. Desktop OneNote reopened it after another restart.

A separate WebDemo test used the native Office forms sign-in dialog. After
sign-in, OneNote opened the folder and synchronized a page in the starter
section. A second section initially failed to sync with `0xE4010655`.
After enabling the explicit section creation operation, OneNote retried,
reported both notebooks up to date and the downloaded section contained
the saved text. This verifies recovery in this case. The error code alone
does not identify the cause of other sync failures.

With [Microsoft Entra](authentication.md#microsoft-entra-sign-in) enabled,
desktop OneNote exchanged its bearer token for a session, opened the notebook
and read all three sections. An independent test notebook received a new page
through this session. The text was present in the stored section. After closing
the notebook and restarting the server, the desktop Open dialog listed the
index for the URL without its final slash. Reopening the index displayed the
saved page without another sign-in.

On a later application launch with the same Windows account, OneNote
obtained another session through the native exchange and synchronized the
notebook without another interactive prompt.

On a second Windows computer, OneNote opened the same test notebook under
the same Microsoft account and read the first computer's page. The second
computer added a page with accented text. The server stored both pages.
After a normal exit and restart on the second computer, OneNote completed a
fresh native exchange with no prompt and read both pages exactly once. In
another notebook the second client read all four pages, eight images and
two ink drawings from three synchronized sections.

In separate protocol tests two writers changed the same page mapping at
the same time. One committed. The other received `CoherencyFailure`,
read the new mapping and committed a fresh proposal. Replaying the winning
request did not create an additional save.

The first launch needed manual interaction with sign-in dialogs and a
second open. One-click sign-in on a new profile, simultaneous edits from
two OneNote clients and section groups need separate qualification.
[Example file header](https://officeprotocoldocs-f5hpbjgea6b8gneq.b02.azurefd.net/files/MS-ONESTORE/%5BMS-ONESTORE%5D.pdf#page=76),
[online-format reading example](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-onestore/0ca8cbf7-85dd-4e34-b144-89d1ca16b5e2).
