# Macro-enabled Office files

CellBridge can store existing macro-enabled OOXML packages and serve their
current bytes with the original extension and the Office media type. Supply
the package bytes through the host's document creation or import flow. The
blank-document templates create DOCX, XLSX and PPTX.

| Format | Host storage, download and portable recovery | FSSHTTP file-partition and whole-file saves | CellBridge client and browser editing |
| --- | --- | --- | --- |
| XLSM | Supported | Existing package and VBA preserved | Supported worksheet cell edits |
| DOCM | Supported | Existing package and VBA preserved | Download only |
| PPTM | Supported | Existing package and VBA preserved | Download only |

On Windows, Word, Excel and PowerPoint saved and reopened their respective
macro-enabled formats over HTTPS against a PostgreSQL-backed test host.
The host supplied test identities. Excel also reopened an XLSM workbook
with a second writer's edit from the browser editor API. These files had
no VBA project. Offline tests cover preservation of inert project bytes
and rejection of changed VBA parts. Live coauthoring with an actual VBA
project remains unverified.

## What survives a save

CellBridge checks the filename extension against the type declared for the
main part referenced by the package's root relationship. It also checks the
XML root of that part. A macro-enabled document may have no VBA project.
Renaming a file across a macro-enabled extension boundary is rejected.
Portable recovery checks the format again against the archived filename.

The server validates the candidate package before publication. It compares
the existing VBA part bytes, their content types, the parts they own and
the relationships connecting them. A save that adds, removes or changes
that content is rejected. Incremental saves continue to validate through
the file partition's chunk map and ZIP index. There is no whole-file
buffering step in that path.

The Excel client and browser support cell changes on existing worksheets,
subject to their usual cell and workbook restrictions. Cell saves may also
update the calculation chain, recalculation settings and, in the browser,
styles used by the edited cells. They leave the VBA parts and their
relationships intact. Sheet management, layout changes and object editing
are outside the XLSM editor scope. Browser current and historical workbook
downloads retain the XLSM extension and media type.

## Read-only and unsupported files

Macro-enabled packages with OPC signatures, VBA signatures, Excel 4.0
macro sheets or ActiveX parts are read-only. Import and download
retain their bytes. Use a matching package and extension when importing an
existing file. An older macro-enabled file stored as opaque host content
requires reimport as a validated Office package before editing.

This support covers existing VBA as opaque data. CellBridge does not run
or author VBA. Encrypted Office containers, legacy binary formats such as
XLS and XLSB, macro-enabled templates and add-ins are outside this scope.
Offline tests use inert placeholder bytes in the VBA and signature parts.
