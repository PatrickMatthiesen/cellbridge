using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.WebDemo.Tests;

public sealed class WorkbookPreviewTests
{
    private const string Owner = "preview-owner";
    private const string SheetName = "Sheet1";

    [Fact]
    public async Task PreviewReturnsCalculatedCellsAndPreservesTheSavedWorkbook()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Preview.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var blank = await owner.GetFromJsonAsync<JsonElement>(path);

        using var save = await PostChangesAsync(owner, path, blank,
            new { sheet = SheetName, address = "A1", value = "2", formula = false },
            new { sheet = SheetName, address = "A2", value = "=A1*3", formula = true });
        Assert.Equal(HttpStatusCode.OK, save.StatusCode);
        var saved = await save.Content.ReadFromJsonAsync<JsonElement>();
        var original = await owner.GetByteArrayAsync(download);

        using var preview = await PostChangesAsync(owner, $"{path}/preview", saved,
            new { sheet = SheetName, address = "A1", value = "7", formula = false });
        Assert.Equal(HttpStatusCode.OK, preview.StatusCode);
        var result = await preview.Content.ReadFromJsonAsync<JsonElement>();
        var version = saved.GetProperty("version").GetString();
        Assert.Equal(version, result.GetProperty("version").GetString());
        var sheet = Assert.Single(result.GetProperty("sheets").EnumerateArray());
        Assert.Equal(SheetName, sheet.GetProperty("name").GetString());
        Assert.Equal(JsonValueKind.Null, sheet.GetProperty("charts").ValueKind);
        var calculated = Assert.Single(sheet.GetProperty("cells").EnumerateArray());
        Assert.Equal("A2", calculated.GetProperty("address").GetString());
        Assert.Equal("21", calculated.GetProperty("value").GetString());
        Assert.Equal("number", calculated.GetProperty("resultType").GetString());

        var reopened = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.Equal(version, reopened.GetProperty("version").GetString());
        var cells = Assert.Single(reopened.GetProperty("sheets").EnumerateArray())
            .GetProperty("cells").EnumerateArray().ToDictionary(cell => cell.GetProperty("address").GetString()!);
        Assert.Equal("2", cells["A1"].GetProperty("value").GetString());
        Assert.Equal("6", cells["A2"].GetProperty("value").GetString());
        Assert.Equal(original, await owner.GetByteArrayAsync(download));
    }

    [Theory]
    [InlineData("")]
    [InlineData("/preview")]
    public async Task ReportsTheCellWithAnUnresolvedFormula(string suffix)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Preview.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var view = await owner.GetFromJsonAsync<JsonElement>(path);

        using var response = await PostChangesAsync(owner, path + suffix, view,
            new { sheet = SheetName, address = "A1", value = "=IF(FALSE,Missing!A1,3)", formula = true });
        Assert.Equal(HttpStatusCode.UnprocessableEntity, response.StatusCode);
        var error = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.Contains("Sheet1!A1", error.GetProperty("error").GetString());
    }

    [Fact]
    public async Task QualifiedFormulaPreviewsAndReopensAfterSave()
    {
        const string formula = "=SUM('Sheet1'!A1:A2)";
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Preview.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var blank = await owner.GetFromJsonAsync<JsonElement>(path);
        var version = blank.GetProperty("version").GetString();
        var original = await owner.GetByteArrayAsync(download);
        object[] changes =
        [
            new { sheet = SheetName, address = "A1", value = "2", formula = false },
            new { sheet = SheetName, address = "A2", value = "3", formula = false },
            new { sheet = SheetName, address = "A3", value = formula, formula = true },
        ];

        using var preview = await PostChangesAsync(owner, $"{path}/preview", blank, changes);
        Assert.Equal(HttpStatusCode.OK, preview.StatusCode);
        var result = await preview.Content.ReadFromJsonAsync<JsonElement>();
        Assert.Equal(version, result.GetProperty("version").GetString());
        var sheet = Assert.Single(result.GetProperty("sheets").EnumerateArray());
        Assert.Equal(SheetName, sheet.GetProperty("name").GetString());
        var calculated = Assert.Single(sheet.GetProperty("cells").EnumerateArray());
        Assert.Equal("A3", calculated.GetProperty("address").GetString());
        Assert.Equal("5", calculated.GetProperty("value").GetString());
        Assert.Equal("number", calculated.GetProperty("resultType").GetString());
        Assert.Equal(original, await owner.GetByteArrayAsync(download));

        using var save = await PostChangesAsync(owner, path, blank, changes);
        Assert.Equal(HttpStatusCode.OK, save.StatusCode);
        var saved = await save.Content.ReadFromJsonAsync<JsonElement>();
        var savedVersion = saved.GetProperty("version").GetString();
        Assert.NotEqual(version, savedVersion);

        var reopened = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.Equal(savedVersion, reopened.GetProperty("version").GetString());
        var reopenedSheet = Assert.Single(reopened.GetProperty("sheets").EnumerateArray());
        Assert.Equal(SheetName, reopenedSheet.GetProperty("name").GetString());
        var cell = Assert.Single(reopenedSheet.GetProperty("cells").EnumerateArray(),
            cell => cell.GetProperty("address").GetString() == "A3");
        Assert.Equal(formula, cell.GetProperty("formula").GetString());
        Assert.Equal("5", cell.GetProperty("value").GetString());
        Assert.Equal("number", cell.GetProperty("resultType").GetString());
        Assert.True(cell.GetProperty("calculated").GetBoolean());
    }

    [Theory]
    [InlineData("/preview")]
    [InlineData("")]
    public async Task UnresolvedSheetReferenceRejectsWholeBatchAtTheInvalidCell(string endpointSuffix)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Preview.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var blank = await owner.GetFromJsonAsync<JsonElement>(path);
        var version = blank.GetProperty("version").GetString();
        var original = await owner.GetByteArrayAsync(download);

        using var response = await PostChangesAsync(owner, path + endpointSuffix, blank,
            new { sheet = SheetName, address = "A1", value = "2", formula = false },
            new { sheet = SheetName, address = "A2", value = "3", formula = false },
            new { sheet = SheetName, address = "A3", value = "=SUM('Sheet1'!A1:A2)", formula = true },
            new { sheet = SheetName, address = "B4", value = "='Missing Sheet'!A1", formula = true });
        Assert.Equal(HttpStatusCode.UnprocessableEntity, response.StatusCode);
        var problem = await response.Content.ReadFromJsonAsync<JsonElement>();
        var error = problem.GetProperty("error").GetString();
        Assert.Contains($"{SheetName}!B4.", error);
        Assert.DoesNotContain($"{SheetName}!A3", error);

        var reopened = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.Equal(version, reopened.GetProperty("version").GetString());
        Assert.Equal(original, await owner.GetByteArrayAsync(download));
    }

    [Fact]
    public async Task PreviewRequiresTheCurrentVersionAndAValidAntiforgeryToken()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Preview.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var blank = await owner.GetFromJsonAsync<JsonElement>(path);
        using var save = await PostChangesAsync(owner, path, blank,
            new { sheet = SheetName, address = "A1", value = "2" });
        Assert.Equal(HttpStatusCode.OK, save.StatusCode);
        var saved = await save.Content.ReadFromJsonAsync<JsonElement>();
        var version = saved.GetProperty("version").GetString();
        Assert.NotEqual(blank.GetProperty("version").GetString(), version);
        var original = await owner.GetByteArrayAsync(download);
        var change = new { sheet = SheetName, address = "A1", value = "7" };

        using var stale = await PostChangesAsync(owner, $"{path}/preview", blank, change);
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        using var invalid = await PostChangesWithTokenAsync(owner, $"{path}/preview", saved, "invalid", change);
        Assert.Equal(HttpStatusCode.BadRequest, invalid.StatusCode);

        var reopened = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.Equal(version, reopened.GetProperty("version").GetString());
        Assert.Equal(original, await owner.GetByteArrayAsync(download));
    }

    [Fact]
    public async Task PreviewRequiresWriteAccess()
    {
        const string readerSubject = "preview-reader";
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Preview.xlsx", "xlsx");
        var head = Assert.Single(await fixture.Service.Provider.Documents.ListAsync(0, 100));
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(id,
            head.LifecycleGeneration, head.AuthorityGeneration, new(new(Owner, Owner, Owner)),
            new(readerSubject, readerSubject, readerSubject), DocumentAccess.Read));

        using var reader = await fixture.SignInAsync(readerSubject, canCreate: false);
        var path = $"/api/workbooks/{id:D}";
        var view = await reader.GetFromJsonAsync<JsonElement>(path);
        Assert.False(view.GetProperty("canEdit").GetBoolean());
        using var response = await PostChangesAsync(reader, $"{path}/preview", view,
            new { sheet = SheetName, address = "A1", value = "7" });
        Assert.Equal(HttpStatusCode.Forbidden, response.StatusCode);
    }

    [Theory]
    [InlineData("")]
    [InlineData("/preview")]
    public async Task SaveAndPreviewRejectWriteAccessLostDuringOpen(string suffix)
    {
        var authority = new RevokingWriteAuthority();
        await using var fixture = await BrowserEditorFixture.StartAsync(
            services => services.AddSingleton<IDocumentAuthorizationProvider>(authority), enableOfficeRealTime: false);
        using var owner = await fixture.SignInAsync(Owner);
        var actor = new CellBridgeActor(new(Owner, Owner, Owner), CanCreate: true);
        var id = Guid.NewGuid();
        var original = Assert.IsType<DocumentHead>(await fixture.Service.ImportExternalAsync(id, "/shared/Preview.xlsx",
            OfficeDocumentTemplates.CreateExcelWorkbook(), new("tenant", "workspace"), actor.Identity, actor));
        var path = $"/api/workbooks/{id:D}";
        var view = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.True(view.GetProperty("canEdit").GetBoolean());
        authority.RevokeDuringOpen = true;

        // This formula would fail processing before the save reached the commit.
        using var response = await PostChangesAsync(owner, path + suffix, view,
            new { sheet = SheetName, address = "A1", value = "=IF(FALSE,Missing!A1,3)", formula = true });
        Assert.Equal(HttpStatusCode.Forbidden, response.StatusCode);
        Assert.True(authority.WriteDenied);
        Assert.Equal(original.Package, (await fixture.Service.GetDocumentMetadataAsync(id, actor)).Package);
    }

    private static Task<HttpResponseMessage> PostChangesAsync(HttpClient client, string path, JsonElement view,
        params object[] changes) =>
        PostChangesWithTokenAsync(client, path, view, view.GetProperty("csrfToken").GetString()!, changes);

    private static async Task<HttpResponseMessage> PostChangesWithTokenAsync(HttpClient client, string path,
        JsonElement view, string token, params object[] changes)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path)
        {
            Content = JsonContent.Create(new { version = view.GetProperty("version"), changes }),
        };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, token);
        return await client.SendAsync(request);
    }

    private sealed class RevokingWriteAuthority : IDocumentAuthorizationProvider
    {
        private bool _writeChecked;
        private bool _writeRevoked;
        public string PolicyDomain => "tests:browser-editor";
        public bool RevokeDuringOpen { get; set; }
        public bool WriteDenied { get; private set; }

        public ValueTask<DocumentAuthorizationDecision> AuthorizeAsync(DocumentAuthorizationRequest request,
            CancellationToken cancellationToken = default)
        {
            var allowed = true;
            if (RevokeDuringOpen)
            {
                if (request.Action == DocumentAction.Write)
                {
                    _writeChecked = true;
                    allowed = !_writeRevoked;
                    WriteDenied |= !allowed;
                }
                else if (request.Action == DocumentAction.Read && _writeChecked)
                {
                    _writeRevoked = true;
                }
            }
            var now = DateTimeOffset.UtcNow;
            return ValueTask.FromResult(new DocumentAuthorizationDecision(allowed, now, now.AddMinutes(1)));
        }
    }
}
