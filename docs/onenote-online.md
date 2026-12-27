# OneNote online revision stores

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
It accepts a TOC writer version of `0x27` and a section header with a zero
static metadata JCID followed by the data partition. If this section header
omits the last writer version, `LastWriterVersion` is null.

Use `OneNoteOnlineStore.ReadHeaderCell(elements, storageIndex, OneNoteOnlineReadProfile.OneDrive)`
for a query that returned just the header cell and the storage manifest. This
method returns metadata only. The full graph reader still requires both roots.

Desktop OneNote sent MS-FSSHTTPB 14/11 queries and received 13/11 responses
from personal OneDrive. Individual complete exchanges verified the full TOC
and section header readers, including chained access HRESULTs. The capture
also contained cancelled requests. It did not establish a complete section
upload or a successful sync against CellBridge.

## Boundaries and interop evidence

The adapter reads unencrypted online graphs. It validates OneNote headers,
root roles, object partitions and property-set wire structure. It leaves page
rendering and editing, TOC-to-section discovery, standalone revision-store
files and the §2.8 file envelope outside this API. Current CellBridge
PutChanges publication rejects both OneNote schemas.

Offline tests use graphs built from the documented layouts and published
example header values. Microsoft's online-format reading example describes
the graph traversal. Native client qualification needs a successful discovery,
open, save and independent reopen against a real test notebook. For that work,
retain the discovery URLs and resource identities, negotiated binary profile,
selected storage index and complete resolved section and TOC graphs. Record
the exact PutChanges target partition and the cell IDs changed by the save.
[Example file header](https://officeprotocoldocs-f5hpbjgea6b8gneq.b02.azurefd.net/files/MS-ONESTORE/%5BMS-ONESTORE%5D.pdf#page=76),
[online-format reading example](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-onestore/0ca8cbf7-85dd-4e34-b144-89d1ca16b5e2).
