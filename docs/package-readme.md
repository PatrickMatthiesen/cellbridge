# CellBridge

![CellBridge logo](https://raw.githubusercontent.com/PatrickMatthiesen/cellbridge/main/src/CellBridge.WebDemo/wwwroot/images/cellbridge-logo.png)

CellBridge implements MS-FSSHTTP and MS-FSSHTTPB for ASP.NET Core hosts on .NET 11.
It is experimental software. The packages contain the protocol
libraries, reusable host and storage providers. API and storage compatibility
may change before a stable release.

Install `CellBridge`, `CellBridge.AspNetCore` and a storage provider. Core
contains SOAP/MTOM handling, document execution and storage contracts.
`CellBridge.AspNetCore` contains HTTP, login and dependency-registration code.
Providers depend on core, not the HTTP package. `CellBridge.FssHttpB` is a
standalone binary protocol package. PostgreSQL is the
sample host's default storage. `CellBridge.Storage.InMemory` loses its contents
when the process stops. Applications provide authentication and
document permissions. `AddCellBridgeIdentityLogin<TUser>` reuses existing Identity
accounts and cookies, with packaged browser pages, authenticator codes
and recovery codes. `AddCellBridgeCookieLogin` sets up a cookie and connects custom account systems
through `ICellBridgeLoginAuthenticator`. Use `AddCellBridgeLogin` when a host
already registers that cookie. These integrations supply CSRF protection. Custom HTML
is optional. Enable MS-OFBA separately with
`AddCellBridgeOfficeFormsAuthentication` for the same cookie scheme, using the
packaged pages or an existing complete login flow. OAuth-to-MS-OFBA fallback is
a separate opt-in and defaults to disabled. WebDemo explicitly enables forms
authentication for testing; its configuration is not the library default.
Native Office Entra authentication is included in `CellBridge.AspNetCore`.
Enable it in the `AddCellBridge` hosting callback with `Authentication`,
`UseIdentity<TUser>` (or a custom `ICellBridgeExternalIdentityMapper`) and
`UseEntra`. `MapCellBridge()` maps the enabled native exchange automatically.
Hosts explicitly configure the selected cookie, provision and link accounts,
and choose browser sign-in providers. Fixed-tenant native authentication needs
no client secret. Opt into `DiscoverAccountTypes` with a credential for the
read-only Microsoft Graph registration lookup to follow Azure's supported
account types without code changes or restarts. Expired discovery failures
return 503; account links and document permissions still apply. This server
policy support does not enable direct personal-account sign-in. Direct personal
Microsoft accounts are currently unsupported in CellBridge's native Office
integration.
The sample account database is not packaged.

`CellBridge.Client` opens stateful document sessions over MS-FSSHTTP and
MS-FSSHTTPB. Use `HttpCellBridgeTransport` with an authenticated `HttpClient`
and the host's public origin. Use `InProcessCellBridgeTransport` with a
`CellBridgeRequestProcessor` and a host-resolved actor. Reader sessions can
sync document snapshots. Writer sessions can submit a package against the
revision they read. `ExcelWorkbookSession` reads and edits `.xlsx` cells
and reports conflicts when edits overlap. Automatic refresh in desktop Excel
after a client save still needs desktop interoperability testing.

`WordDocumentSession` reads and edits direct main-body paragraphs and adds
paragraph comments in `.docx` files. `PowerPointPresentationSession` reads
slides and edits shape text, speaker notes and the slide list in `.pptx` files.
Both wrap a caller-owned `CellBridgeDocumentSession`, compare retained revisions
and require the base revision for each edit. They rewrite affected Open XML
package parts through the raw ZIP layer and report conflicts when changes
overlap or a target cannot be matched safely.

`CellBridge.Editors.AspNetCore` is an optional browser editor package for an
existing authenticated CellBridge app. The app supplies authentication,
`CellBridgeDocumentService` and document permissions. The package embeds its
HTML, JavaScript and CSS and runs without Razor or WebDemo.

```csharp
using CellBridge.Editors.AspNetCore;

// Before building the app.
services.AddCellBridgeEditors();

// After building the app.
app.MapGroup("/edit").MapCellBridgeEditors(options => options.LibraryPath = "/files");
```

Link to `/edit/word/{id}`, `/edit/workbooks/{id}` or `/edit/slides/{id}` with
the document's resource GUID. `EnableWord`, `EnableWorkbook` and `EnableSlides`
default to `true`. Set a switch to `false` to omit that editor. Include the
app's path base in links. The package includes it in generated URLs and the
`LibraryPath` fallback for Back. Pass a URL-encoded local `returnUrl` query
value to choose a Back destination. Include the path base in that value too.

- **Word.** In **Editing** mode, apply text highlighting from the palette or
  choose **No color**. Set paragraph line spacing to 1, 1.15, 1.5 or 2. Text
  edits preserve imported exact and minimum line spacing and spacing before or
  after paragraphs. The preview uses a fixed line height for both exact and
  minimum spacing. Use desktop Word to adjust those settings and edit tables
  and fields.
- **Excel.** Apply bold, italic, font color and solid fill or remove fill on
  editable cells. Number formats are General, Number, Percent, Currency in US
  dollars and Date in `yyyy-mm-dd`. Number, Percent and Currency show two
  decimal places. The grid shows raw values for unsupported number formats.
  The file keeps those formats and styles you leave alone, such as borders
  and patterned fills. Use desktop Excel to see and edit them.
- **Slides.** Apply bold, italic, font size from 1 to 400 pt, text color and
  left, center or right alignment to the active paragraph. The preview uses the
  first nonempty text run's formatting for mixed paragraphs. Saves keep run
  differences for properties you leave alone and preserve omitted content such
  as pictures. If a paragraph has several text colors,
  changing its alignment preserves the colors. Applying one color replaces
  them. After saving, Undo cannot restore the original colors or a font size
  above 400 pt that you replaced. Use desktop PowerPoint to edit individual
  runs or see the full layout.

Visible browser editors check the stored document version about every five
seconds. They refresh automatically after a save when there is no local draft
or pending editor action. If the editor is busy, the update waits. The checks
report saved versions only. Unsaved keystrokes stay in the local editor.

**Also here** shows other browser users with read access to that document,
including readers. Set a display name on the authenticated CellBridge actor
to make that user visible. The list shows one entry per other account and
omits missing names and names that match the account's subject ID. Desktop
Office users do not join browser presence.

Browser presence lives in each host process. The host tracks up to 2,048 tabs,
32 per document generation under an editor route and 8 per account in that
group. At capacity, new tabs can still check for saved versions.
With a load balancer, keep an open editor's document and presence requests on
the same process. Route collaborators on the same document there if they
need to see each other. Desktop Office Redis coordination is separate.

Hidden or closing tabs try to leave. Entries expire 20 seconds after their
last check-in, or sooner when the authentication ticket expires. Visible tabs
resume checks on reconnect and retry temporary failures with increasing delays.
If the host restarts or the editor reaches another process, copy any unsaved
edits and reopen the document. If sign-in expired, sign in again before reopening.

Word stores suggestions and comments in the DOCX. The editor autosaves ordinary
edits. A user must submit a suggestion or comment before the editor saves it.
When Track Changes is on, the editor opens in Suggesting mode for writers.
The host supplies the author's display name through the authenticated CellBridge
actor. Each review action checks the document version and write permission.

The native Word review route is `/api/word/{id}/revisions` under the editor
route group. GET returns the current version, revisions, review permission
and antiforgery token. POST takes `version`, `source`, `id` and a `decision`
of `accept` or `reject`. Send the same session cookies and the token in
`X-CellBridge-CSRF`. Copy the source and ID from the same response. Source
is a body block index that counts tables. A stale base requires a fresh read.

Use `CellBridge.Client.Word.IWordReviewSession` to review the same document
through either provider. For native access, sign in with
`NativeWordReviewClient.SignInAsync` and call `ForDocument(resourceId)`.
For Office, pass a caller-owned `CellBridgeDocumentSession` to
`new OfficeWordReviewSession(document)`. Open it in `LazyWriter` mode for
decisions. Use `ListAsync` and pass the returned version, source and ID to
`DecideAsync`. Versions belong to one provider. After an uncertain outcome,
reopen the document and check the remaining revisions before deciding again.

`CellBridge.Mcp.AspNetCore` adds opt-in Model Context Protocol tools for
existing `.xlsx`, `.docx` and `.pptx` files. Register them with `AddCellBridgeMcp`
and expose the Streamable HTTP endpoint with `MapCellBridgeMcp("/mcp")`. Configure a
host-validated bearer scheme. Each tool call checks the current document grants
of the authenticated user or dedicated agent account. Sessions join Coauth on
their first write. Session state lives in the serving process and requires
sticky routing across replicas. See
[MCP Office document hosting](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/mcp-workbooks.md).

`CellBridge.Storage.SqlServer` supplies document state and content. It is
independent of PostgreSQL and `CellBridge.Lists.SqlServer`. Use the same version
for all CellBridge packages. Configure
`DbContextOptions<SqlServerDocumentDbContext>` with EF Core `UseSqlServer`, then
call `await new SqlServerStorageMigrator(setupOptions, limits).MigrateAsync()`
from a separate initializer with setup credentials. Construct both runtime stores
with the same restricted runtime options instance.
Registration, health checks and requests never migrate schemas. The hosting guide
below has complete examples and permission requirements. SQL Server has not been tested with live Office editing or every provider contract.

Hosts can map the HTTP endpoints or execute parsed SOAP requests through
`CellBridgeRequestProcessor`. They can supply GUID resource identities, apply
document-scoped request permission limits and inspect accepted-save receipts.
A request permission limit only restricts the configured access evaluator;
it cannot grant access by itself. Receipts identify committed revisions, but
do not replace external publication. Opt-in ordered delivery requires a destination
with atomic revision comparison and stored operation receipts.

The core `CellBridge.OfficeDocumentTemplates` API creates blank Office files:
`CreateWordDocument()`, `CreateExcelWorkbook()` and
`CreatePowerPointPresentation()`. Each returns an independently owned `byte[]`
for `documentService.CreateAsync(path, bytes, actor, cancellationToken)` with the
current authenticated actor. Word uses an empty paragraph and compatibility mode
15, the Word 2013+ model supported by current Word. Excel has one empty `Sheet1`;
PowerPoint has one blank slide with its master, layout and theme. File compatibility
metadata is independent of negotiated Office protocol versions. Imported files
and custom templates remain unchanged. See the embedding guide below for usage.

Desktop Word, Excel and PowerPoint have been tested for authenticated editing,
saving and reopening on a PostgreSQL-backed host. Bounded two-desktop tests
verified saved-change propagation; they do not establish reliable startup,
character-by-character delivery or production concurrency. RTC is enabled by
default. Multiple hosts require Redis coordination and shared document storage;
multi-host validation uses simulated protocol/SignalR traffic rather than native
Office. OneNote desktop synchronization and Office Online Server integration
remain unqualified. True partial and unsupported non-file uploads are rejected.
Shared base-lock authority, recoverable external publication and
conditional document lifecycle APIs are available for hosts to adopt. Their
presence does not qualify every external backend or desktop client.

Existing database installations require explicit migration with hosts stopped.
Back up state and content before upgrading. Follow the current provider upgrade
instructions and tested recovery limits in the hosting guide before changing an
installation with stored documents. Do not run old writers against a migrated schema.

- [Hosting and provider contracts](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/storage-providers.md)
- [Embedding in another host](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/package-integration.md)
- [Capabilities and limitations](https://github.com/PatrickMatthiesen/cellbridge/blob/main/README.md)
- [Multi-host RTC setup and limits](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/multi-host-rtc.md)
- [Package consumer example](https://github.com/PatrickMatthiesen/cellbridge/tree/main/examples/NuGetConsumer)
- [HostAuthorizedLists example](https://github.com/PatrickMatthiesen/cellbridge/tree/main/examples/HostAuthorizedLists)
- [DocumentLibrary example](https://github.com/PatrickMatthiesen/cellbridge/tree/main/examples/DocumentLibrary)

## License

Licensed under the [MIT License](https://github.com/PatrickMatthiesen/cellbridge/blob/main/LICENSE).

### Microsoft protocol licensing

CellBridge implements Microsoft Office interoperability protocols, including
MS-FSSHTTP and MS-FSSHTTPB, based on Microsoft's publicly available Open
Specifications.

CellBridge is distributed under the MIT License. This license does not grant
rights to patents held by Microsoft or other third parties.

Microsoft provides an Interoperability Principles Patent Pledge for Open Source
Developers, under which Microsoft agrees not to assert certain patent claims
against qualifying open-source developers implementing covered specifications,
subject to the pledge's terms and limitations. See
[Microsoft's patent pledge](https://learn.microsoft.com/en-us/openspecs/dev_center/ms-devcentlp/d84cac00-b312-44ee-9156-23bde6477c3d#interoperability-principles-patent-pledge-for-open-source-developers).

The pledge does not automatically extend to all downstream uses of the software.
Users should review the applicable terms when evaluating their own deployment
or distribution requirements.

CellBridge is an independent project and is not affiliated with or endorsed by
Microsoft.
