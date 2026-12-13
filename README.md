# CellBridge

<p><img src="src/CellBridge.WebDemo/wwwroot/images/cellbridge-logo.png" alt="CellBridge logo" width="420" height="112" /></p>

[![Build and tests](https://github.com/PatrickMatthiesen/cellbridge/actions/workflows/capture-kit.yml/badge.svg?branch=main)](https://github.com/PatrickMatthiesen/cellbridge/actions/workflows/capture-kit.yml)
[![.NET 11](https://img.shields.io/badge/.NET-11-512BD4?logo=dotnet&logoColor=white)](src/CellBridge/CellBridge.csproj)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

Edit Microsoft Office documents in their desktop apps and save them to your own
ASP.NET Core server. CellBridge implements MS-FSSHTTP and MS-FSSHTTPB, the
protocols Office uses to open documents, send changes and coordinate editing.

The repository ships thirteen NuGet packages, one development AppHost and three
examples. The shipping packages are `CellBridge`, `CellBridge.FssHttpB`,
`CellBridge.AspNetCore`, `CellBridge.Client`, `CellBridge.Mcp.AspNetCore`,
`CellBridge.Storage.InMemory`, `CellBridge.Storage.PostgreSql`, `CellBridge.Storage.SqlServer`,
`CellBridge.Storage.FileSystem`, `CellBridge.Lists`,
`CellBridge.Lists.PostgreSql`, `CellBridge.Lists.SqlServer` and
`CellBridge.Lists.AspNetCore`. The `CellBridge` core package contains SOAP/MTOM
handling, document execution and storage contracts. `CellBridge.AspNetCore` adds HTTP endpoints,
login integration and dependency registration. Storage providers depend on
core, not the HTTP package. `CellBridge.FssHttpB` remains standalone.

The examples cover document hosting with NuGet packages, Lists-only hosting
with HostAuthorizedLists, and Documents plus Lists composition with
DocumentLibrary. WebDemo is the richer development application for desktop
editing and manual protocol checks.

CellBridge is experimental. The APIs may change, and CellBridge has not been
tested at production scale.

Optional [customer workspace list libraries](docs/lists.md) provide typed schemas,
company templates, custom fields, record merge previews, references and authorized
extracts. They use independent PostgreSQL or SQL Server storage and a native HTTP API. Hosts
provide their own customer lifecycle and user interface.

## Features

| Feature | Current support |
| --- | --- |
| Word editing | Open, edit, save and reopen tested while signed in. |
| Excel editing | Open, edit, save and reopen tested while signed in on the PostgreSQL-backed host. |
| PowerPoint editing | Save and reopen presentations, including complex Copilot-generated slides. |
| Document library | Create blank Office files, import existing documents and download saved files. |
| Accounts and permissions | Local and optional [Microsoft Entra sign-in](docs/authentication.md), document ownership, read-only/editing access and revocation. |
| Persistent storage | PostgreSQL document state with PostgreSQL or filesystem file content. |
| Revision history | Native Word, Excel and PowerPoint version listing, historical open and restore tested on Microsoft 365 16.0.20527. Authorized SOAP and reusable APIs use the same history. Hosts can opt in to [retaining recent revisions](docs/revision-history.md#retention-and-upgrades). |
| Incremental transfers | Reuse stored file parts and send parts the client does not already have. |
| Coauthoring | Two Windows desktops exchanged saved Word, Excel and PowerPoint changes under distinct accounts with AutoSave. Independent downloads retained both editors' changes. See [client coverage](docs/interoperability.md#client-coverage). |
| Real-time collaboration | RTC is enabled by default. Multiple hosts require [Redis coordination](docs/multi-host-rtc.md). Set `CellBridgeOptions.EnableOfficeRealTime = false` to disable it, or `Protocol:EnableOfficeRealTime=false` in WebDemo. Tests observed remote Excel selections and Word cursor indicators on a single host. Desktop trials have not reproduced [live typing before a save](docs/capture-kit.md#compare-typing-before-commit). Reliable startup across all three apps remains unverified. OCS is unimplemented. |
| Programmatic Office editing | The .NET client, CellBridge CLI and opt-in MCP endpoint support targeted edits to existing `.xlsx`, `.docx` and `.pptx` files. See the [demo guide](docs/demo-library.md), [MCP Office tools](docs/mcp-workbooks.md) and [migration plan](docs/document-client-migration.md). |

Direct personal Microsoft accounts are currently unsupported in CellBridge's
native Office integration. Got a personal account through the maze? Send us a
tested PR. We'll happily retire this footnote.

Some advanced synchronization options and automatic graph pruning remain
unimplemented or disabled. See [revision history](docs/revision-history.md),
[protocol support and compatibility](docs/interoperability.md) and the
[requirements ledger](docs/protocol-requirements.md) for exact coverage and open work.

## Try the demo

The development application `src/CellBridge.WebDemo` hosts the protocol endpoints
and a Razor Pages library at `/library`. It creates blank documents and uses
the sample Identity accounts.

Install the .NET 11 SDK pinned in `global.json`, Docker and Python 3.12 or newer.
Use an Aspire CLI compatible with the preview packages pinned in
`src/CellBridge.AppHost/CellBridge.AppHost.csproj`.
Desktop editing requires Office on Windows.

From the repository root:

```sh
aspire start --isolated --apphost src/CellBridge.AppHost/CellBridge.AppHost.csproj --non-interactive
aspire wait webdemo --apphost src/CellBridge.AppHost/CellBridge.AppHost.csproj --non-interactive
aspire ps --non-interactive
```

Aspire starts PostgreSQL with persistent storage, initializes the schema and
then starts WebDemo.
[Provision an account](docs/authentication.md#first-setup), then open
the HTTPS endpoint shown for `webdemo`, followed by `/library`. Sign in, create
a document and use its Office open link to edit and save it.

Choose **Edit in browser** on a Word document, Excel workbook or PowerPoint
presentation. Browser editors and desktop Office use the same files, permissions
and revision history. The editors autosave after a 1.5-second pause. Choose
**Save** to save immediately. **Back** saves pending changes before returning
to the opening page or the library. If a save fails, the editor keeps your
changes on the page and **Back** stays in the editor. A compatible coauthor
can stay connected. If another application holds an incompatible lock, wait
for it to release the lock and retry.

A visible editor checks for saved changes about every five seconds and refreshes
automatically when idle. Keystrokes stay in your tab until a save or autosave.
If you have an unsaved draft or a save in progress, the editor keeps your work
on the page and shows that an update is pending.

Open **Also here** to see the display names of other people using the browser
editor for the same file on the same host. Desktop Office users do not appear
in this list. Hidden tabs stop checking and try to leave the list. An entry
expires after 20 seconds without a check-in, or sooner if sign-in expires.
Checks resume when the tab is visible and back online. After a host restart or
sign-in expiry, copy any unsaved edits before reopening the file.

If another writer saves first, the browser checks whether it can combine
your edits with theirs. For example, two people can change different cells
in the same workbook. If both change the same cell, the browser keeps your
draft and reports a conflict. Copy your draft and reopen the document to
compare the two versions. If the browser loses the save response, check what
was saved before reapplying any edits.

* **Word.** Create a `.docx`, type a heading and choose Heading 1. Use the
  outline to navigate. Use **Text highlight color** on selected text or set it
  before typing in **Editing** mode. Choose **No color** to remove highlighting.
  **Line spacing** sets selected paragraphs to 1, 1.15, 1.5 or 2 lines. The
  browser shows a continuous document with Aptos at 12 pt as the fallback for
  body text.
  The spacing control identifies inherited, exact and minimum spacing. The
  preview uses a fixed line height for both exact and minimum spacing. Text
  edits preserve spacing before and after paragraphs. Use desktop Word to
  adjust those settings.
  Use the list buttons for bullets or numbering. Choose **Find** to replace
  text. Choose **Suggesting** and select a paragraph to propose new wording.
  Submit the proposal to save it as tracked changes. Use **Review** to accept
  or reject individual changes, edit a proposed insertion or discuss a comment.
  Select text in an ordinary paragraph to add a comment. You can reply, resolve,
  reopen or delete a thread. Choose **Viewing** to read without editing.
  Use desktop Word for tables, fields and unsupported revision structures.
* **Excel.** Enter numbers in A1 and A2 and type `=SUM(A1:A2)` in A3.
  The editor calculates the result when it saves. It supports basic formulas and
  rectangular selections within `A1:AZ500` on visible sheets. Select all
  columns of a data range before sorting. Exclude the header row. Enter a
  range such as `A1:C10` in the address box to select it. Fill down and
  fill right adjust relative formula references. Use `=VLOOKUP(A2,D2:E20,2,FALSE)`
  for an exact match.
  Format editable cells with bold, italic, font color, solid fill or **No fill**.
  **Number format** offers General, Number, Percent, Currency in US dollars
  and Date in `yyyy-mm-dd`. Number, Percent and Currency show two decimal
  places. The grid shows raw values for unsupported number formats. The file
  keeps those formats and styles you leave alone, such as borders and patterned
  fills. Use desktop Excel to see and edit those styles and number formats.
* **Slides.** Use thumbnails to navigate a `.pptx`, edit supported text boxes
  or add a slide at the end. Set bold, italic, font size from 1 to 400 pt,
  text color and left, center or right alignment for the active paragraph.
  **Present** uses the same simplified preview. A mixed paragraph previews
  the first nonempty text run's formatting and keeps run differences for
  properties you leave alone. If a paragraph has several text colors,
  changing its alignment preserves the colors. Applying one color replaces
  them. After saving, Undo cannot restore the original colors or a font size
  above 400 pt that you replaced. Use desktop PowerPoint to edit individual
  runs or see the full layout.

The editors accept files up to 16 MiB. Word accepts up to 2 MiB per save.
Excel accepts up to 1,000 cell changes within 256 KiB. Slides accepts up to
1,000 paragraph changes within 2 MiB. Complex files have further limits.
The editor package embeds the built Word engine.
To rebuild it, run `npm ci` and `npm run build` in
`tools/word-editor`. Run `npm test` there to check editing and saving.
See [manual browser formatting checks](docs/automated-testing.md#manual-browser-formatting-checks)
for steps to check formatting and reopen saved files.

For native Version History, configure one stable catalog GUID through
`Parameters__DocumentLibraryId`. To opt in to revision retention in WebDemo, set
`Storage__RetainLatestRevisions`. See [revision history](docs/revision-history.md)
for the rollout steps, limits and tested client behavior.

For another computer, set `Parameters__PublicOrigin` to an HTTPS origin that
Office can reach and trust. The [demo guide](docs/demo-library.md) covers imports
and remote clients.

Stop Aspire before rebuilding locked outputs. If a capture is active, stop it
with `tools/capture/stop.py` first, then run `aspire stop --non-interactive`.

## Use in ASP.NET Core

After configuring authentication and a `StorageProvider`, register the
services and endpoints in `Program.cs`:

```csharp
using CellBridge.AspNetCore;

builder.Services.AddCellBridge(provider);
var app = builder.Build();
app.UseAuthentication();
app.UseAuthorization();
app.MapCellBridge();
await app.RunAsync();
```

Follow the [hosting guide](docs/storage-providers.md#consume-the-packages) for
provider setup and the [authentication guide](docs/authentication.md#reusable-hosts)
for identity mapping. The [package consumer](examples/NuGetConsumer/README.md)
provides a complete example with bearer authentication and in-memory storage.
For standard browser login pages, use `AddCellBridgeIdentityLogin<TUser>`
with existing ASP.NET Core Identity accounts, including authenticator and recovery-code
sign-in. For a custom account system, `AddCellBridgeCookieLogin` registers a cookie and the
standard pages with a credential checker. Use `AddCellBridgeLogin` for an existing cookie.
Custom HTML is optional. These helpers handle sign-in and CSRF. Enable the Office
forms challenge/completion flow separately with
`AddCellBridgeOfficeFormsAuthentication` for the selected cookie. OAuth-to-forms
fallback requires another explicit opt-in and defaults to disabled. See
[login integration](docs/package-integration.md#use-the-built-in-login-page).

Native Office Entra authentication is included in `CellBridge.AspNetCore`.
Enable it through the `AddCellBridge` hosting callback with `Authentication`,
`UseIdentity<TUser>` and `UseEntra`, after registering the host's Identity accounts
and native-compatible application cookie.
`MapCellBridge()` maps its endpoints. Custom account systems implement
`ICellBridgeExternalIdentityMapper` instead of using the Identity adapter.
The host owns account creation, external-login linking and browser providers.
Package consumers can opt into `DiscoverAccountTypes` to read Azure's supported
account types through Microsoft Graph. WebDemo enables this when Entra is enabled;
it refreshes the policy without a restart. Existing cookies retain their session
rules. These server policies do not enable direct personal-account sign-in in
native Office.
See [native Entra setup](docs/authentication.md#native-office-entra-authentication)
and [Azure-driven account policy](docs/authentication.md#follow-azures-supported-account-types).

For applications with their own document permissions, start with
[async host authorization](docs/async-document-authorization.md).
The [HostAuthorizedLists example](examples/HostAuthorizedLists/README.md) shows
Lists-only host authorization. DocumentLibrary shows how one ASP.NET Core host
maps both endpoint families and derives their actors from the same identity.
The [integration guide](docs/package-integration.md) covers parsed SOAP requests,
resource IDs and save receipts. To publish saves to an external file store or
share locks with WOPI, follow [external host reliability](docs/external-host-reliability.md).

## Build and test

```sh
dotnet build CellBridge.slnx
dotnet test CellBridge.slnx -m:1
```

CI runs protocol, PostgreSQL, WebDemo and parser checks on Linux, and capture
checks on Linux and Windows.
See [automated testing](docs/automated-testing.md) for disposable PostgreSQL
and replay fixtures and desktop tests. [HTTP interoperability tests](tests/CellBridge.Interop.Tests/README.md)
own disposable hosts by default. Remote and desktop checks remain opt-in.

## Documentation

- [Provider export, migration and recovery](docs/provider-portability.md)
- [Document library and desktop editing](docs/demo-library.md)
- [Authentication and permissions](docs/authentication.md)
- [Storage and hosting](docs/storage-providers.md)
- [Document paths and migration](docs/document-paths.md)
- [Protocol support and compatibility](docs/interoperability.md)
- [Architecture](docs/architecture.md)
- [Protocol scope and references](docs/protocol-version-decision.md)
- [Automated testing](docs/automated-testing.md)
- [SharePoint capture tooling](docs/capture-kit.md)

## License

[MIT](LICENSE). Vendored Microsoft protocol test code retains its
[notice](tests/CellBridge.Interop.Tests/MicrosoftProtocol/FssHttpB/NOTICE.md)
and [license](tests/CellBridge.Interop.Tests/MicrosoftProtocol/FssHttpB/LICENSE-MIT.txt).
Adapted synthetic-client scenarios retain a separate
[notice and source mapping](tests/CellBridge.Interop.Tests/NOTICE-Interop-TestSuites.md).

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
