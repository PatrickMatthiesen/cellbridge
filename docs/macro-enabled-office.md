# Macro-enabled Office files

Import an existing XLSM, DOCM or PPTM through the host's document creation or
import flow. CellBridge lets you edit document content while preserving the
original VBA. It never runs or authors VBA. The blank templates still create
XLSX, DOCX and PPTX files.

| File | Browser and .NET client examples | Windows desktop save tested |
| --- | --- | --- |
| XLSM | Change cell values on an existing worksheet | Excel cell edit |
| DOCM | Edit paragraph text | Word paragraph edit |
| PPTM | Add a text box to a slide | PowerPoint slide text edit |

The editors apply their usual document and package limits. XLSM edits can
also update calculation settings, the calculation chain and browser cell
styles. Sheet management, layout changes and object editing are outside the
XLSM editor scope. Current and historical downloads keep the original file
extension and Office media type.

## What survives a save

A macro-enabled file can have no VBA project. CellBridge checks the main
part's declared type and XML root against the filename extension. It rejects
renames across macro-enabled format boundaries. Portable recovery checks the
format against the archived filename.

The server checks VBA parts, their content types, the parts they own and
their relationships before publishing an edit. When these match, an
incremental save uses the existing chunk map and ZIP index. Adding or
removing a project, changing module source or changing a protected dependency
is unsupported.

Desktop Office can rebuild the compiled cache or renumber the implicit VBA
relationship when saving an ordinary edit. For supported unsigned packages,
CellBridge checks that the relationship still selects the same project and
compares changed projects by module source, references and settings. It
recognizes specific Word rewrites of the Normal template reference and
default document metadata. The published file uses the original project's
bytes, including its compiled data. This can require reading both packages,
staging a replacement ZIP and retaining additional chunks for later edits.

The comparison allows up to 4 MiB per project file, 128 modules, 1 MiB of
expanded source per module and 4 MiB of expanded source in total. It applies
only when the project bytes change. A larger project can still save when
Office leaves it intact. If CellBridge cannot verify a rewrite, it rejects
the save and keeps the previous revision. Office may still appear to have
saved. Keep a local copy and check a fresh server download before discarding
changes to a file with an unfamiliar VBA project.

## Read-only and unsupported files

Packages with OPC signatures, VBA signatures, Excel 4.0 macro sheets or
ActiveX parts are read-only. Import and download retain their bytes. The
CellBridge editors also refuse edits when custom VBA relationships could
make document content part of the project. Reimport older opaque files as
validated Office packages before editing them.

Encrypted Office containers, legacy binary formats such as XLS, binary
workbooks such as XLSB, macro-enabled templates and add-ins are outside this
scope. Live coauthoring with embedded VBA remains unverified.

## Verification

With macro execution disabled, Windows desktop Office opened two files per
format over HTTPS, one generated externally and one previously saved by
Office. Each contained an unsigned VBA project. Each application saved two
edits without closing the file. Fresh downloads after each save contained
the edit and byte-identical VBA parts. Fresh Office processes reopened all
six files with the final edit.

The browser editor HTTP APIs and .NET clients also saved ordinary edits in
all three formats. Desktop Office reopened the browser editor downloads.
These checks used test identities. They did not exercise the browser UI or
run the macros.
