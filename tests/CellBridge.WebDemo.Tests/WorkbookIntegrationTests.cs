using System.Globalization;
using System.Net;
using System.Net.Http.Json;
using System.Text.RegularExpressions;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.FssHttp;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class WorkbookIntegrationTests
{
    private const string WorkbookName = "Budget.xlsx";
    private const string SheetName = "Sheet1";
    private const string Owner = "owner";
    private const string Reader = "reader";

    [Fact]
    public async Task LibraryLinksToTheAuthenticatedWorkbookEditorWithScriptsInOrder()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        await CreateWorkbookAsync(owner);

        var library = await owner.GetStringAsync("/library");
        var link = Regex.Match(library, """<a\b[^>]*\shref="([^"]+)"[^>]*>\s*Edit in browser\s*</a>""");
        Assert.True(link.Success, "The library did not render an Edit in browser link.");
        var editorPath = WebUtility.HtmlDecode(link.Groups[1].Value);
        var workbook = Assert.Single(await fixture.Service.Provider.Documents.ListAsync(0, 100));
        Assert.Equal($"/workbooks/{workbook.ResourceId:D}", editorPath);

        using var editor = await owner.GetAsync(editorPath);
        Assert.Equal(HttpStatusCode.OK, editor.StatusCode);
        Assert.Equal("text/html", editor.Content.Headers.ContentType?.MediaType);
        var html = await editor.Content.ReadAsStringAsync();
        Assert.Contains("id=\"grid\"", html);
        Assert.Contains("id=\"cell-editor\"", html);
        Assert.Contains($"data-document-id=\"{workbook.ResourceId:D}\"", html);
        Assert.Contains($"data-api-url=\"/api/workbooks/{workbook.ResourceId:D}\"", html);
        var scripts = Regex.Matches(html, """<script\b[^>]*\ssrc="/_cellbridge/editors/[^/"?]+/((?:editor-session|workbook(?:-client|-summary)?)\.js)"[^>]*>""");
        Assert.Equal(new[] { "workbook-client.js", "workbook-summary.js", "editor-session.js", "workbook.js" },
            scripts.Select(script => script.Groups[1].Value));

        using var anonymous = fixture.CreateClient();
        using var challenge = await anonymous.GetAsync(editorPath);
        Assert.Equal(HttpStatusCode.Redirect, challenge.StatusCode);
        Assert.Equal($"/Account/Login?ReturnUrl={Uri.EscapeDataString(editorPath)}", challenge.Headers.Location?.PathAndQuery);
    }

    [Fact]
    public async Task BrowserSavesUpdateTheSharedDownloadAndRejectStaleVersions()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (path, download) = await CreateWorkbookAsync(owner);

        var blank = await ReadWorkbookAsync(owner, path);
        Assert.Equal(WorkbookName, blank.Name);
        Assert.True(blank.CanEdit);
        Assert.False(string.IsNullOrWhiteSpace(blank.Version));
        Assert.False(string.IsNullOrWhiteSpace(blank.CsrfToken));
        var sheet = Assert.Single(blank.Sheets);
        Assert.Equal(SheetName, sheet.Name);
        Assert.DoesNotContain(sheet.Cells, cell => !string.IsNullOrEmpty(cell.Value));

        using var firstSave = await SaveAsync(owner, path, blank, blank.CsrfToken, "A1", "Revenue");
        var first = await ReadResponseAsync(firstSave);
        Assert.NotEqual(blank.Version, first.Version);
        AssertCell(first, "A1", "Revenue");

        var reopened = await ReadWorkbookAsync(owner, path);
        Assert.Equal(first.Version, reopened.Version);
        AssertCell(reopened, "A1", "Revenue");
        var firstDownload = await DownloadCellsAsync(owner, download);
        Assert.Equal("Revenue", firstDownload["A1"].Value);

        using var secondSave = await SaveAsync(owner, path, reopened, reopened.CsrfToken, "B2", "Expenses");
        var second = await ReadResponseAsync(secondSave);
        Assert.NotEqual(first.Version, second.Version);
        AssertCell(second, "A1", "Revenue");
        AssertCell(second, "B2", "Expenses");

        using var staleSave = await SaveAsync(owner, path, reopened, reopened.CsrfToken, "A1", "Stale value");
        Assert.Equal(HttpStatusCode.Conflict, staleSave.StatusCode);
        Assert.Equal(second.Version, (await ReadWorkbookAsync(owner, path)).Version);
        var finalDownload = await DownloadCellsAsync(owner, download);
        Assert.Equal("Revenue", finalDownload["A1"].Value);
        Assert.Equal("Expenses", finalDownload["B2"].Value);
    }

    [Fact]
    public async Task BrowserSaveRequiresWriteAccessAndAnAntiforgeryToken()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (path, download) = await CreateWorkbookAsync(owner);
        var head = Assert.Single(await fixture.Service.Provider.Documents.ListAsync(0, 100));
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(head.ResourceId,
            head.LifecycleGeneration, head.AuthorityGeneration, Actor(Owner), new(Reader, Reader, Reader), DocumentAccess.Read));

        using var reader = await fixture.SignInAsync(Reader, canCreate: false);
        var readerView = await ReadWorkbookAsync(reader, path);
        Assert.False(readerView.CanEdit);
        using var forbidden = await SaveAsync(reader, path, readerView, readerView.CsrfToken, "A1", "Reader edit");
        Assert.Equal(HttpStatusCode.Forbidden, forbidden.StatusCode);

        var ownerView = await ReadWorkbookAsync(owner, path);
        using var missingToken = await SaveAsync(owner, path, ownerView, null, "A1", "Missing token");
        Assert.Equal(HttpStatusCode.BadRequest, missingToken.StatusCode);
        using var invalidToken = await SaveAsync(owner, path, ownerView, "invalid", "A1", "Invalid token");
        Assert.Equal(HttpStatusCode.BadRequest, invalidToken.StatusCode);

        Assert.Equal(ownerView.Version, (await ReadWorkbookAsync(owner, path)).Version);
        Assert.Empty(await DownloadCellsAsync(owner, download));
    }

    [Fact]
    public async Task BrowserSaveRejectsAnExistingHostLockAndSucceedsAfterRelease()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (path, download) = await CreateWorkbookAsync(owner);
        var head = Assert.Single(await fixture.Service.Provider.Documents.ListAsync(0, 100));
        var blank = await ReadWorkbookAsync(owner, path);
        var locks = new SharedDocumentLocks(fixture.Service);
        const string existingLock = "existing editor lock";
        Assert.True((await locks.ApplyAsync(head.ResourceId, HostLockOperation.Acquire, existingLock, Actor(Owner))).Success);

        using var locked = await SaveAsync(owner, path, blank, blank.CsrfToken, "A1", "Blocked edit");
        Assert.Equal(HttpStatusCode.Locked, locked.StatusCode);
        Assert.Equal(blank.Version, (await ReadWorkbookAsync(owner, path)).Version);
        Assert.Empty(await DownloadCellsAsync(owner, download));

        Assert.True((await locks.ApplyAsync(head.ResourceId, HostLockOperation.Release, existingLock, Actor(Owner))).Success);
        var unlocked = await ReadWorkbookAsync(owner, path);
        using var saved = await SaveAsync(owner, path, unlocked, unlocked.CsrfToken, "A1", "Accepted edit");
        AssertCell(await ReadResponseAsync(saved), "A1", "Accepted edit");
    }

    [Fact]
    public async Task BrowserSaveRejectsAnActiveOfficeSchemaLockAndSucceedsAfterRelease()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (path, download) = await CreateWorkbookAsync(owner);
        var blank = await ReadWorkbookAsync(owner, path);
        var documents = fixture.Service.Provider.Documents;
        var resourceId = Assert.Single(await documents.ListAsync(0, 100)).ResourceId;
        var actor = Actor(Owner);
        var clientId = Guid.NewGuid().ToString("D");
        var schemaLockId = Guid.NewGuid().ToString("D");

        await ApplySchemaLockAsync("GetLock");

        using var locked = await SaveAsync(owner, path, blank, blank.CsrfToken, "A1", "Office is editing");
        Assert.Equal(HttpStatusCode.Locked, locked.StatusCode);
        Assert.Equal(blank.Version, (await ReadWorkbookAsync(owner, path)).Version);
        Assert.Empty(await DownloadCellsAsync(owner, download));

        await ApplySchemaLockAsync("ReleaseLock");

        using var saved = await SaveAsync(owner, path, blank, blank.CsrfToken, "A1", "Accepted edit");
        AssertCell(await ReadResponseAsync(saved), "A1", "Accepted edit");
        Assert.Equal("Accepted edit", (await DownloadCellsAsync(owner, download))["A1"].Value);

        async Task ApplySchemaLockAsync(string operation)
        {
            var head = await fixture.Service.GetDocumentMetadataAsync(resourceId, actor);
            var admission = new DocumentActorAdmission(actor.Identity, head.ResourceId, head.LifecycleGeneration,
                head.Security.AuthorizationPolicy, head.Security.AccessFor(actor.Identity.Subject))
            {
                AuthorityGeneration = head.AuthorityGeneration,
                StateVersion = head.StateVersion,
            };
            var result = await documents.ExecuteControlAsync(new DocumentControlCommand.Office(resourceId, admission, new()
            {
                Type = SubRequestType.SchemaLock,
                SubRequestDataAttributes =
                {
                    ["SchemaLockRequestType"] = operation,
                    ["SchemaLockID"] = schemaLockId,
                    ["ClientID"] = clientId,
                    ["Timeout"] = "3600",
                },
            }));
            Assert.Null(result.ErrorCode);
            Assert.True(result.Changed);
        }
    }

    [Fact]
    public async Task BrowserSavesAndRecalculatesFormulasWithoutPublishingUnsupportedEdits()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (path, download) = await CreateWorkbookAsync(owner);
        var blank = await ReadWorkbookAsync(owner, path);
        const string formula = "=SUM(A1:A2)";

        using var saved = await PostChangesAsync(owner, path, blank, blank.CsrfToken, new[]
        {
            new { sheet = SheetName, address = "A1", value = "2", formula = false },
            new { sheet = SheetName, address = "A2", value = "3", formula = false },
            new { sheet = SheetName, address = "A3", value = formula, formula = true },
        });
        var workbook = await ReadResponseAsync(saved);
        Assert.NotEqual(blank.Version, workbook.Version);
        AssertCalculatedFormula(workbook, "5");
        Assert.Equal("SUM(A1:A2)", (await DownloadCellsAsync(owner, download))["A3"].Formula);

        using var updated = await SaveAsync(owner, path, workbook, workbook.CsrfToken, "A2", "7");
        var recalculated = await ReadResponseAsync(updated);
        Assert.NotEqual(workbook.Version, recalculated.Version);
        AssertCalculatedFormula(recalculated, "9");

        using var rejected = await PostChangesAsync(owner, path, recalculated, recalculated.CsrfToken, new[]
        {
            new { sheet = SheetName, address = "A2", value = "10", formula = false },
            new { sheet = SheetName, address = "A3", value = "=CONCAT(A1,A2)", formula = true },
        });
        Assert.Equal(HttpStatusCode.UnprocessableEntity, rejected.StatusCode);
        var error = await rejected.Content.ReadAsStringAsync();
        Assert.Contains($"{SheetName}!A3", error);
        Assert.DoesNotContain("CONCAT", error);

        var reopened = await ReadWorkbookAsync(owner, path);
        Assert.Equal(recalculated.Version, reopened.Version);
        AssertCell(reopened, "A2", "7");
        AssertCalculatedFormula(reopened, "9");

        void AssertCalculatedFormula(WorkbookView view, string value)
        {
            var sheet = Assert.Single(view.Sheets);
            Assert.Equal(SheetName, sheet.Name);
            var cell = Assert.Single(sheet.Cells, cell => cell.Address == "A3");
            Assert.Equal(formula, cell.Formula);
            Assert.Equal(value, cell.Value);
            Assert.True(cell.Calculated);
        }
    }

    [Fact]
    public async Task BrowserSavePreservesNumbersAndPaddedIdsAtEditableBounds()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (path, download) = await CreateWorkbookAsync(owner);
        var blank = await ReadWorkbookAsync(owner, path);

        using var saved = await SaveAsync(owner, path, blank, blank.CsrfToken, ("A1", "42.5"), ("DX10000", "000123"));
        var workbook = await ReadResponseAsync(saved);
        AssertCell(workbook, "A1", "42.5");
        AssertCell(workbook, "DX10000", "000123");

        var cells = await DownloadCellsAsync(owner, download);
        var number = cells["A1"];
        Assert.Equal("42.5", number.Value);
        Assert.Equal(CellValues.Number, number.DataType ?? CellValues.Number);
        var paddedId = cells["DX10000"];
        Assert.Equal("000123", paddedId.Value);
        Assert.Contains(paddedId.DataType, new CellValues?[] { CellValues.InlineString, CellValues.SharedString, CellValues.String });
    }

    [Theory]
    [InlineData("DX10001")]
    [InlineData("DY10000")]
    [InlineData("DY10001")]
    public async Task BrowserSaveRejectsTheEntireBatchWhenACellIsOutsideTheEditableBounds(string outOfBoundsAddress)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (path, download) = await CreateWorkbookAsync(owner);
        var blank = await ReadWorkbookAsync(owner, path);
        using var initial = await SaveAsync(owner, path, blank, blank.CsrfToken, "A1", "Original value");
        var workbook = await ReadResponseAsync(initial);

        using var rejected = await SaveAsync(owner, path, workbook, workbook.CsrfToken,
            ("A1", "Partial edit"), (outOfBoundsAddress, "Outside the editable bounds"));
        Assert.Equal(HttpStatusCode.UnprocessableEntity, rejected.StatusCode);

        var reopened = await ReadWorkbookAsync(owner, path);
        Assert.Equal(workbook.Version, reopened.Version);
        AssertCell(reopened, "A1", "Original value");
        var (address, cell) = Assert.Single(await DownloadCellsAsync(owner, download));
        Assert.Equal("A1", address);
        Assert.Equal("Original value", cell.Value);
    }

    private static CellBridgeActor Actor(string subject) => new(new(subject, subject, subject));

    private static async Task<(string Path, string Download)> CreateWorkbookAsync(HttpClient client)
    {
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(client, WorkbookName, "xlsx");
        return ($"/api/workbooks/{id:D}", download);
    }

    private static async Task<WorkbookView> ReadWorkbookAsync(HttpClient client, string path)
    {
        using var response = await client.GetAsync(path);
        return await ReadResponseAsync(response);
    }

    private static async Task<WorkbookView> ReadResponseAsync(HttpResponseMessage response)
    {
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        return Assert.IsType<WorkbookView>(await response.Content.ReadFromJsonAsync<WorkbookView>());
    }

    private static Task<HttpResponseMessage> SaveAsync(HttpClient client, string path, WorkbookView workbook,
        string? token, string address, string value) => SaveAsync(client, path, workbook, token, (address, value));

    private static Task<HttpResponseMessage> SaveAsync(HttpClient client, string path, WorkbookView workbook,
        string? token, params (string Address, string Value)[] changes) =>
        PostChangesAsync(client, path, workbook, token,
            changes.Select(change => new { sheet = SheetName, address = change.Address, value = change.Value }));

    private static async Task<HttpResponseMessage> PostChangesAsync(HttpClient client, string path, WorkbookView workbook,
        string? token, object changes)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path)
        {
            Content = JsonContent.Create(new
            {
                version = workbook.Version,
                changes,
            }),
        };
        if (token is not null)
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, token);
        return await client.SendAsync(request);
    }

    private static void AssertCell(WorkbookView workbook, string address, string value)
    {
        var cell = Assert.Single(Assert.Single(workbook.Sheets).Cells, cell => cell.Address == address);
        Assert.Equal(value, cell.Value);
        Assert.True(string.IsNullOrEmpty(cell.Formula));
        Assert.False(cell.ReadOnly);
    }

    private static async Task<Dictionary<string, (string Value, CellValues? DataType, string? Formula)>> DownloadCellsAsync(
        HttpClient client, string path)
    {
        using var response = await client.GetAsync(path);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal("attachment", response.Content.Headers.ContentDisposition?.DispositionType);
        using var stream = new MemoryStream(await response.Content.ReadAsByteArrayAsync());
        using var file = SpreadsheetDocument.Open(stream, isEditable: false);
        var workbookPart = Assert.IsType<WorkbookPart>(file.WorkbookPart);
        var workbook = Assert.IsType<Workbook>(workbookPart.Workbook);
        var sheet = Assert.Single(workbook.Sheets!.Elements<Sheet>());
        Assert.Equal(SheetName, sheet.Name?.Value);
        var worksheetPart = Assert.IsType<WorksheetPart>(workbookPart.GetPartById(sheet.Id!.Value!));
        var worksheet = Assert.IsType<Worksheet>(worksheetPart.Worksheet);
        return worksheet.Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!,
            cell => (ReadCell(cell), cell.DataType?.Value, cell.CellFormula?.Text));

        string ReadCell(Cell cell)
        {
            if (cell.DataType?.Value == CellValues.SharedString)
            {
                var index = int.Parse(cell.CellValue!.InnerText, CultureInfo.InvariantCulture);
                var table = Assert.IsType<SharedStringTable>(workbookPart.SharedStringTablePart?.SharedStringTable);
                return table.Elements<SharedStringItem>().ElementAt(index).InnerText;
            }
            return cell.InlineString?.InnerText ?? cell.CellValue?.InnerText ?? string.Empty;
        }
    }

    private sealed record WorkbookView(string Name, string Version, bool CanEdit, WorkbookSheet[] Sheets, string CsrfToken);
    private sealed record WorkbookSheet(string Name, WorkbookCell[] Cells);
    private sealed record WorkbookCell(string Address, string? Value, string? Formula, bool ReadOnly, bool Calculated);
}
