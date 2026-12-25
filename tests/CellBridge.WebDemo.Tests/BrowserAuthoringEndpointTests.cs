using System.Net;
using System.Net.Http.Json;
using System.Text;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserAuthoringEndpointTests
{
    [Theory]
    [InlineData("word", "docx", "", """
        "tableEdit":{"kind":"insert","source":0},"paragraphs":[]
        """)]
    [InlineData("word", "docx", "", """
        "tableEdit":{"kind":"insert","source":0},"pictureInsert":{"source":0,"data":"aW1hZ2U=","alt":"","width":10,"height":10}
        """)]
    [InlineData("word", "docx", "", """
        "tableEdit":{"kind":"insert"}
        """)]
    [InlineData("word", "docx", "", """
        "pictureInsert":{"data":"aW1hZ2U=","alt":"","width":10,"height":10}
        """)]
    [InlineData("workbooks", "xlsx", "", """
        "edit":{"kind":"rowHeight","sheet":"Sheet1","range":"A1","size":20},
        "changes":[{"sheet":"Sheet1","address":"A1","value":"changed"}]
        """)]
    [InlineData("workbooks", "xlsx", "", """
        "edit":{"kind":"rowHeight","sheet":"Sheet1","range":"A1","size":20},
        "edit":{"kind":"rowHeight","sheet":"Sheet1","range":"A2","size":30}
        """)]
    [InlineData("workbooks", "xlsx", "/preview", """
        "edit":{"kind":"rowHeight","sheet":"Sheet1","range":"A1","size":20},
        "changes":[{"sheet":"Sheet1","address":"A1","value":"changed"}]
        """)]
    [InlineData("slides", "pptx", "", """
        "edit":{"kind":"tableInsert","slide":0},"changes":[{"slide":0,"shape":-1,"paragraph":0,"text":"Changed"}]
        """)]
    [InlineData("slides", "pptx", "", """
        "edit":{"kind":"tableInsert"}
        """)]
    public async Task RejectsAmbiguousEditsAndMissingTargets(string section, string extension, string suffix, string fields)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync("authoring-owner");
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"Authoring.{extension}", extension);
        var path = $"/api/{section}/{id:D}";
        var view = await owner.GetFromJsonAsync<JsonElement>(path);
        var version = view.GetProperty("version");
        var bytes = await owner.GetByteArrayAsync(download);

        using var request = new HttpRequestMessage(HttpMethod.Post, path + suffix)
        {
            Content = new StringContent($$"""{"version":{{version.GetRawText()}},{{fields}}}""", Encoding.UTF8, "application/json"),
        };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, view.GetProperty("csrfToken").GetString());
        using var response = await owner.SendAsync(request);

        Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        Assert.Equal(version.GetString(), (await owner.GetFromJsonAsync<JsonElement>(path)).GetProperty("version").GetString());
        Assert.Equal(bytes, await owner.GetByteArrayAsync(download));
    }

    [Fact]
    public async Task WordTableInsertionReturnsTheSavedViewAndRejectsAnOldVersion()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync("authoring-owner");
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Authoring.docx", "docx");
        var path = $"/api/word/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var version = initial.GetProperty("version").GetString();
        var edit = new { version, tableEdit = new { kind = "insert", source = -1, rows = 2, columns = 2 } };

        using var first = await PostEditAsync(owner, path, initial, edit);
        Assert.Equal(HttpStatusCode.OK, first.StatusCode);
        var saved = await first.Content.ReadFromJsonAsync<JsonElement>();
        var savedVersion = saved.GetProperty("version").GetString();
        Assert.NotEqual(version, savedVersion);
        Assert.Contains(saved.GetProperty("layout").GetProperty("blocks").EnumerateArray(),
            block => block.TryGetProperty("table", out var table) && table.ValueKind == JsonValueKind.Object);

        using var second = await PostEditAsync(owner, path, initial, edit);
        Assert.Equal(HttpStatusCode.Conflict, second.StatusCode);
        Assert.Equal(savedVersion, (await owner.GetFromJsonAsync<JsonElement>(path)).GetProperty("version").GetString());
    }

    [Fact]
    public async Task WorkbookAuthoringReturnsTheSavedWorksheet()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync("authoring-owner");
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Authoring.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var version = initial.GetProperty("version").GetString();
        var edit = new { version, edit = new { kind = "rowHeight", sheet = "Sheet1", range = "A1", size = 25 } };

        using var response = await PostEditAsync(owner, path, initial, edit);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var saved = await response.Content.ReadFromJsonAsync<JsonElement>();
        var reopened = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.NotEqual(version, saved.GetProperty("version").GetString());
        Assert.Equal(saved.GetProperty("version").GetString(), reopened.GetProperty("version").GetString());
        foreach (var view in new[] { saved, reopened })
        {
            var sheet = Assert.Single(view.GetProperty("sheets").EnumerateArray());
            Assert.Equal(25, sheet.GetProperty("layout").GetProperty("rowHeights").GetProperty("1").GetDouble());
        }
    }

    [Fact]
    public async Task TableValidationExplainsHowToCorrectTheEditWithoutChangingTheFile()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync("authoring-owner");
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Tables.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var version = initial.GetProperty("version").GetString();
        var bytes = await owner.GetByteArrayAsync(download);
        var edit = new { version, edit = new { kind = "createTable", sheet = "Sheet1", range = "C22:D23", name = "my table" } };
        using var response = await PostEditAsync(owner, path, initial, edit);
        Assert.Equal(HttpStatusCode.UnprocessableEntity, response.StatusCode);
        var message = (await response.Content.ReadFromJsonAsync<JsonElement>()).GetProperty("error").GetString();
        Assert.Contains("without spaces", message);
        Assert.DoesNotContain("my table", message);
        Assert.Equal(bytes, await owner.GetByteArrayAsync(download));
        Assert.Equal(version, (await owner.GetFromJsonAsync<JsonElement>(path)).GetProperty("version").GetString());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task WorkbookAuthoringRejectsWorkbookAndWorksheetProtection(bool protectWorkbook)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        const string subject = "authoring-owner";
        using var owner = await fixture.SignInAsync(subject);
        using var source = new MemoryStream();
        source.Write(OfficeDocumentTemplates.CreateExcelWorkbook());
        source.Position = 0;
        using (var document = SpreadsheetDocument.Open(source, isEditable: true))
        {
            var book = document.WorkbookPart!;
            if (protectWorkbook)
                book.Workbook!.AddChild(new S.WorkbookProtection { LockStructure = true });
            else
                Assert.Single(book.WorksheetParts).Worksheet!.AddChild(new S.SheetProtection { Sheet = true });
        }

        const string location = "/shared/Protected.xlsx";
        var bytes = source.ToArray();
        var actor = new CellBridgeActor(new(subject, subject, subject), CanCreate: true);
        var created = await fixture.Service.CreateAsync(location, bytes, actor);
        Assert.NotNull(created);
        var path = $"/api/workbooks/{created.ResourceId:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var version = initial.GetProperty("version").GetString();
        var edit = new { version, edit = new { kind = "rowHeight", sheet = "Sheet1", range = "A1", size = 25 } };

        using var response = await PostEditAsync(owner, path, initial, edit);
        Assert.Equal(HttpStatusCode.UnprocessableEntity, response.StatusCode);
        var error = (await response.Content.ReadFromJsonAsync<JsonElement>()).GetProperty("error").GetString();
        Assert.Equal(protectWorkbook
            ? "Open this protected, signed, or legacy shared workbook in Excel to edit it."
            : "Open this protected worksheet in Excel to edit it.", error);
        Assert.Equal(bytes, await owner.GetByteArrayAsync(location + "?download=true"));
    }

    [Fact]
    public async Task SlideDuplicationReturnsTheSavedDeck()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync("authoring-owner");
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Authoring.pptx", "pptx");
        var path = $"/api/slides/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var version = initial.GetProperty("version").GetString();
        var edit = new { version, edit = new { kind = "slideDuplicate", slide = 0 } };

        using var response = await PostEditAsync(owner, path, initial, edit);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var saved = await response.Content.ReadFromJsonAsync<JsonElement>();
        var reopened = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.NotEqual(version, saved.GetProperty("version").GetString());
        Assert.Equal(saved.GetProperty("version").GetString(), reopened.GetProperty("version").GetString());
        foreach (var view in new[] { saved, reopened })
        {
            var slides = view.GetProperty("deck").GetProperty("slides").EnumerateArray().ToArray();
            Assert.Equal(2, slides.Length);
            Assert.NotEqual(slides[0].GetProperty("slideId").GetUInt32(), slides[1].GetProperty("slideId").GetUInt32());
        }
    }

    private static async Task<HttpResponseMessage> PostEditAsync(HttpClient client, string path, JsonElement view, object edit)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(edit) };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, view.GetProperty("csrfToken").GetString());
        return await client.SendAsync(request);
    }
}
