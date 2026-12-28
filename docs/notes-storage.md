# Standalone note storage

The core document service accepts complete UTF-8 Markdown and plain-text files
with `.md` and `.txt` extensions. It preserves empty files, byte order marks
and line endings. Invalid UTF-8 and NUL bytes are rejected. The service also
accepts standalone Microsoft OneNote section files (`.one`) and table-of-contents
files (`.onetoc2`). Extension checks are case-insensitive.

OneNote admission checks the file-kind and revision-store GUIDs, header version,
length and bounds of the header's chunk references. The section, notebook and
embedded data remain opaque. Hosts can store and recover the original bytes of
each file independently. To synchronize with desktop OneNote, create or
import the notebook through the [online file API](onenote-online.md).
See [MS-ONESTORE, section 2.3.1][header].

## Saving and recovering notes

Use `CreateAsync` or `ImportAsync` with the matching extension. To publish an
edit, pass the complete replacement stream and the document's observed
`LifecycleGeneration` and `LatestRevisionNumber` to
`SaveWholeFileIfCurrentAsync`. For Markdown and plain text this conditional
save can proceed without acquiring a new host lease. Active locks still apply.
For a nonempty standalone OneNote file, acquire the usual host write lease and
pass its token. An authorized caller can save an empty current file without
a token when no conflicting lease exists.

A stale version raises `WholeFileSaveConflictException`. After a successful
save, an authorized retry with the same operation key, expected version, bytes
and lock token returns the originally accepted revision while the receipt is
retained, even if subsequent edits advanced the head. Saving identical bytes
against the current version records a receipt without appending a revision.

Notes use the same file graph, immutable revisions, authorized restore and
portable recovery as Office documents. File size and graph quotas apply.
Rename and move operations preserve the note's extension, allowing changes in
letter case. Native Cell requests cannot replace a standalone note's file
content. Download the file or a retained revision through the core package read
APIs, and use `RestoreRevisionAsync` to republish a historical revision.

[header]: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-onestore/2b394c6b-8788-441f-b631-da1583d772fd
