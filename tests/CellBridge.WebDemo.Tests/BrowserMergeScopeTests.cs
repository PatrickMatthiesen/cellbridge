using System.IO.Compression;
using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserMergeScopeTests
{
    private const string Owner = "merge-scope-owner";
    private static readonly CellBridgeActor Actor = new(new(Owner, Owner, Owner), CanCreate: true);

    [Theory]
    [InlineData("docx", "word")]
    [InlineData("xlsx", "workbooks")]
    [InlineData("pptx", "slides")]
    public async Task ContentOnlySaveKeepsScopeAndStillRejectsStaleVersion(string type, string route)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"Scope.{type}", type);
        var path = $"/api/{route}/{id:D}";
        var before = await owner.GetFromJsonAsync<JsonElement>(path);
        var version = Version(before);
        const string text = "Edited content";
        object edit = type switch
        {
            "docx" => new { version, paragraphs = new[] { new
            {
                source = 0, style = "normal", align = "left", runs = new[] { new { text } },
            } } },
            "xlsx" => new { version, changes = new[] { new { sheet = "Sheet1", address = "A1", value = text } } },
            _ => new { version, changes = new[] { new { slide = 0, shape = -1, paragraph = 0, text } } },
        };

        using var saved = await PostAsync(owner, path, before, edit);
        var accepted = await ReadSuccessAsync(saved);
        Assert.NotEqual(version, Version(accepted));
        Assert.Equal(Scope(before), Scope(accepted));
        Assert.Contains(text, accepted.GetRawText());

        using var stale = await PostAsync(owner, path, before, edit);
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        var reopened = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.Equal(Version(accepted), Version(reopened));
        Assert.Equal(Scope(accepted), Scope(reopened));
        Assert.Contains(text, reopened.GetRawText());
    }

    [Fact]
    public async Task WordScopeMatchesMainPartPathAndDirectBodyBlockFields()
    {
        const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string word2010 = "http://schemas.microsoft.com/office/word/2010/wordml";
        const string other = "urn:scope-test";
        using var original = WordReviewDocument.Create($"""
            <w:p xmlns:w14="{word2010}" w14:paraId="a1b2c3d4"><w:r><w:t>First</w:t></w:r></w:p>
            <w:tbl><w:tr><w:tc><w:p xmlns:w14="{word2010}" w14:paraId="12345678"/></w:tc></w:tr></w:tbl>
            <x:p xmlns:x="{other}" xmlns:w14="{word2010}" w14:paraId="87654321"/>
            <w:p xmlns:w14="{word2010}" w14:paraId=""/>
            <w:p paraId="unqualified"/>
            """);
        await using var fixture = await BrowserEditorFixture.StartAsync();
        var head = Assert.IsType<DocumentHead>(
            await fixture.Service.CreateAsync("/shared/WordScopeFields.docx", original.ToArray(), Actor));
        using var expected = new BrowserMergeScope(head.Package, ".docx");
        foreach (var field in new string?[]
        {
            "/word/document.xml",
            word, "p", "a1b2c3d4",
            word, "tbl", null,
            other, "p", null,
            word, "p", "",
            word, "p", null,
        })
            expected.Append(field);

        using var actual = new BrowserMergeScope(head.Package, ".docx");
        BrowserWord.ReadView(original, actual);
        Assert.Equal(expected.Finish(), actual.Finish());
    }

    [Fact]
    public async Task WordScopeTracksParagraphOrderIdsAndAdditionalBlocks()
    {
        const string first = """
            <w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="11111111"><w:r><w:t>First</w:t></w:r></w:p>
            """;
        const string second = """
            <w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="22222222"><w:r><w:t>Second</w:t></w:r></w:p>
            """;
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var original = WordReviewDocument.Create(first + second);
        var head = Assert.IsType<DocumentHead>(
            await fixture.Service.CreateAsync("/shared/WordScope.docx", original.ToArray(), Actor));
        var path = $"/api/word/{head.ResourceId:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);

        using var reordered = WordReviewDocument.Create(second + first);
        var reorderedView = await ReplacePackageAsync(fixture, owner, head.ResourceId, path, reordered);
        Assert.NotEqual(Scope(initial), Scope(reorderedView));

        using var changedId = WordReviewDocument.Create(second.Replace("22222222", "33333333", StringComparison.Ordinal) + first);
        var changedIdView = await ReplacePackageAsync(fixture, owner, head.ResourceId, path, changedId);
        Assert.NotEqual(Scope(reorderedView), Scope(changedIdView));

        using var addedBlock = WordReviewDocument.Create(
            second.Replace("22222222", "33333333", StringComparison.Ordinal) + "<w:tbl/>" + first);
        var addedBlockView = await ReplacePackageAsync(fixture, owner, head.ResourceId, path, addedBlock);
        Assert.NotEqual(Scope(changedIdView), Scope(addedBlockView));
    }

    [Fact]
    public async Task WorkbookScopeTracksSheetOrderAndIdentityAndViewPreservesCellTypes()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var bytes = CreateWorkbook();
        var head = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync("/shared/WorkbookScope.xlsx", bytes, Actor));
        var path = $"/api/workbooks/{head.ResourceId:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var cells = initial.GetProperty("sheets")[0].GetProperty("cells").EnumerateArray()
            .ToDictionary(cell => cell.GetProperty("address").GetString()!);
        Assert.Equal("1", cells["A1"].GetProperty("value").GetString());
        Assert.Equal("1", cells["B1"].GetProperty("value").GetString());
        Assert.Equal("number", cells["A1"].GetProperty("rawType").GetString());
        Assert.Equal("string", cells["B1"].GetProperty("rawType").GetString());
        Assert.Equal("blank", cells["C1"].GetProperty("rawType").GetString());
        Assert.False(cells.ContainsKey("D1"));

        XNamespace sheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        using var reordered = RewritePart(bytes, "xl/workbook.xml", workbook =>
        {
            var sheets = workbook.Element(sheet + "sheets")!;
            var first = sheets.Elements().First();
            first.Remove();
            sheets.Add(first);
        });
        var reorderedView = await ReplacePackageAsync(fixture, owner, head.ResourceId, path, reordered);
        Assert.Equal("Second", reorderedView.GetProperty("sheets")[0].GetProperty("name").GetString());
        Assert.NotEqual(Scope(initial), Scope(reorderedView));

        using var changedId = RewritePart(reordered.ToArray(), "xl/workbook.xml", workbook =>
            workbook.Element(sheet + "sheets")!.Elements().First().SetAttributeValue("sheetId", 3));
        var changedIdView = await ReplacePackageAsync(fixture, owner, head.ResourceId, path, changedId);
        Assert.NotEqual(Scope(reorderedView), Scope(changedIdView));
    }

    [Fact]
    public async Task SlidesScopeTracksAppendOrderSlideIdsAndPartTargets()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "SlideScope.pptx", "pptx");
        var path = $"/api/slides/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        using var append = await PostAsync(owner, path, initial, new
        {
            version = Version(initial),
            changes = new[] { new { slide = 1, shape = 0, paragraph = 0, text = "" } },
        });
        var appended = await ReadSuccessAsync(append);
        Assert.NotEqual(Scope(initial), Scope(appended));
        Assert.Equal(Scope(appended), Scope(await owner.GetFromJsonAsync<JsonElement>(path)));

        var bytes = await owner.GetByteArrayAsync(download);
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using var swappedTargets = RewritePart(bytes, "ppt/presentation.xml", presentation =>
        {
            var ids = presentation.Element(p + "sldIdLst")!.Elements().ToArray();
            var first = ids[0].Attribute(r + "id")!;
            var second = ids[1].Attribute(r + "id")!;
            (first.Value, second.Value) = (second.Value, first.Value);
        });
        var swappedTargetView = await ReplacePackageAsync(fixture, owner, id, path, swappedTargets);
        Assert.NotEqual(Scope(appended), Scope(swappedTargetView));

        using var reordered = RewritePart(swappedTargets.ToArray(), "ppt/presentation.xml", presentation =>
        {
            var slides = presentation.Element(p + "sldIdLst")!;
            var first = slides.Elements().First();
            first.Remove();
            slides.Add(first);
        });
        var reorderedView = await ReplacePackageAsync(fixture, owner, id, path, reordered);
        Assert.NotEqual(Scope(swappedTargetView), Scope(reorderedView));

        using var changedId = RewritePart(reordered.ToArray(), "ppt/presentation.xml", presentation =>
            presentation.Element(p + "sldIdLst")!.Elements().First().SetAttributeValue("id", 1000));
        var changedIdView = await ReplacePackageAsync(fixture, owner, id, path, changedId);
        Assert.NotEqual(Scope(reorderedView), Scope(changedIdView));
    }

    [Fact]
    public async Task MergeScopeIsBoundToResourceAndLifecycle()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var bytes = OfficeDocumentTemplates.CreateWordDocument();
        var first = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync("/shared/First.docx", bytes, Actor));
        var second = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync("/shared/Second.docx", bytes, Actor));
        var firstView = await owner.GetFromJsonAsync<JsonElement>($"/api/word/{first.ResourceId:D}");
        var secondView = await owner.GetFromJsonAsync<JsonElement>($"/api/word/{second.ResourceId:D}");
        Assert.NotEqual(Scope(firstView), Scope(secondView));

        using var next = new BrowserMergeScope(first.Package with
        {
            LifecycleGeneration = first.LifecycleGeneration + 1,
        }, ".docx");
        using var package = new MemoryStream(bytes);
        BrowserWord.ReadView(package, next);
        Assert.NotEqual(Scope(firstView), next.Finish());
    }

    [Fact]
    public async Task TypedWordRevisionViewsOmitMergeScope()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var original = WordReviewDocument.Create("""
            <w:p><w:ins w:id="1" w:author="Office"><w:r><w:t>Proposed text</w:t></w:r></w:ins></w:p>
            """);
        var head = Assert.IsType<DocumentHead>(
            await fixture.Service.CreateAsync("/shared/ScopeReview.docx", original.ToArray(), Actor));
        var path = $"/api/word/{head.ResourceId:D}/revisions";
        var before = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.False(before.TryGetProperty("mergeScope", out _));
        var revision = Assert.Single(before.GetProperty("revisions").EnumerateArray());
        using var accepted = await PostAsync(owner, path, before, new
        {
            version = Version(before),
            source = revision.GetProperty("source").GetInt32(),
            id = revision.GetProperty("id").GetString(),
            decision = "accept",
        });
        var after = await ReadSuccessAsync(accepted);
        Assert.False(after.TryGetProperty("mergeScope", out _));
        Assert.Empty(after.GetProperty("revisions").EnumerateArray());
    }

    private static async Task<JsonElement> ReplacePackageAsync(BrowserEditorFixture fixture, HttpClient owner,
        Guid id, string path, Stream content)
    {
        var locks = new SharedDocumentLocks(fixture.Service);
        var token = Guid.NewGuid().ToString("N");
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, token, Actor)).Success);
        try
        {
            await fixture.Service.SaveWholeFileAsync(id, content, token, Actor, token);
        }
        finally
        {
            Assert.True((await locks.ApplyAsync(id, HostLockOperation.Release, token, Actor)).Success);
        }
        return await owner.GetFromJsonAsync<JsonElement>(path);
    }

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, string path, JsonElement view, object edit)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(edit) };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, view.GetProperty("csrfToken").GetString());
        return await client.SendAsync(request);
    }

    private static async Task<JsonElement> ReadSuccessAsync(HttpResponseMessage response)
    {
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        return await response.Content.ReadFromJsonAsync<JsonElement>();
    }

    private static string Scope(JsonElement view) => Assert.IsType<string>(view.GetProperty("mergeScope").GetString());

    private static string Version(JsonElement view) => view.GetProperty("version").GetString()!;

    private static byte[] CreateWorkbook()
    {
        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            var sheets = new Sheets();
            workbook.Workbook = new Workbook(sheets);
            AddSheet(1, "First",
                new Cell { CellReference = "A1", CellValue = new CellValue("1") },
                new Cell { CellReference = "B1", DataType = CellValues.InlineString, InlineString = new InlineString(new Text("1")) },
                new Cell { CellReference = "C1" });
            AddSheet(2, "Second");

            void AddSheet(uint id, string name, params Cell[] cells)
            {
                var part = workbook.AddNewPart<WorksheetPart>();
                part.Worksheet = new Worksheet(new SheetData(new Row(cells) { RowIndex = 1U }));
                sheets.Append(new Sheet { Id = workbook.GetIdOfPart(part), SheetId = id, Name = name });
            }
        }
        return stream.ToArray();
    }

    private static MemoryStream RewritePart(byte[] bytes, string partPath, Action<XElement> change)
    {
        var stream = new MemoryStream();
        stream.Write(bytes);
        stream.Position = 0;
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            var part = zip.GetEntry(partPath)!;
            XDocument document;
            using (var input = part.Open())
                document = XDocument.Load(input);
            change(document.Root!);
            part.Delete();
            using var output = zip.CreateEntry(partPath).Open();
            document.Save(output);
        }
        stream.Position = 0;
        return stream;
    }
}
