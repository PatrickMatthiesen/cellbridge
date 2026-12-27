using System.Net;
using System.Net.Http.Json;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.TestFixtures;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserDownloadAndSaveMemoryTests
{
    private const string Owner = "download-memory-owner";
    private static readonly CellBridgeActor OwnerActor = new(new(Owner, Owner, Owner), CanCreate: true);

    [Fact]
    public async Task StaleDownloadsSkipPackageReadsAndRecheckAccessForReaders()
    {
        var store = new InMemoryContentStore();
        var repository = new MetadataReadRepository(new InMemoryDocumentRepository(store));
        var service = new CellBridgeDocumentService(new(repository, store));
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton(service));
        using var reader = await fixture.SignInAsync("reader", canCreate: false);
        var bytes = OfficeDocumentTemplates.CreateWordDocument();
        var document = (await service.CreateAsync("/shared/Report.docx", bytes, OwnerActor))!;
        var path = $"/api/word/{document.ResourceId:D}";
        await Grant(DocumentAccess.Read);
        var reads = repository.MetadataReads;
        var view = await reader.GetFromJsonAsync<JsonElement>(path);
        Assert.False(view.GetProperty("canWrite").GetBoolean());
        Assert.Equal(reads + 2, repository.MetadataReads);
        var version = Field(view, "version");

        foreach (var route in new[] { path, path + "/versions/1" })
        {
            var before = repository.PackageReads;
            using var stale = await reader.GetAsync(route + "/download?version=stale");
            Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
            Assert.Equal(before, repository.PackageReads);
            var current = await reader.GetByteArrayAsync(route + "/download?version=" + version);
            Assert.Equal(bytes, current);
            Assert.Equal(before + 1, repository.PackageReads);
        }

        repository.AfterNextRead(() => Grant(DocumentAccess.None));
        using var denied = await reader.GetAsync(path + "/download?version=stale");
        Assert.Equal(HttpStatusCode.Forbidden, denied.StatusCode);

        async Task Grant(DocumentAccess access)
        {
            var current = await service.GetDocumentMetadataAsync(document.ResourceId, OwnerActor);
            Assert.Equal(DocumentSharingUpdateStatus.Applied, await service.SetRecipientGrantAsync(
                current.ResourceId, current.LifecycleGeneration, current.AuthorityGeneration, OwnerActor,
                new("reader", "reader", "Reader"), access));
        }
    }

    [Theory]
    [InlineData("word", "docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document")]
    [InlineData("workbooks", "xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")]
    [InlineData("slides", "pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation")]
    public async Task CurrentAndHistoricalDownloadsStreamVerifiedBytesWithSecurityHeaders(string editor, string extension,
        string mediaType)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var other = await fixture.SignInAsync("download-other", canCreate: false);
        var fileName = $"Streamed.{extension}";
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, fileName, extension);
        var path = $"/api/{editor}/{id:D}";

        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var initialVersion = Field(initial, "version");
        var originalBytes = await AssertDownloadAsync(owner, $"{path}/download?version={initialVersion}", mediaType, fileName);
        Assert.NotEmpty(originalBytes);

        var saved = await SaveEditAsync(owner, path, initial, editor);
        var latestVersion = Field(saved, "version");
        Assert.NotEqual(initialVersion, latestVersion);

        var latestBytes = await AssertDownloadAsync(owner, $"{path}/download?version={latestVersion}", mediaType, fileName);
        Assert.NotEqual(originalBytes, latestBytes);

        var historicalBytes = await AssertDownloadAsync(owner, $"{path}/versions/1/download?version={initialVersion}",
            mediaType, fileName);
        Assert.Equal(originalBytes, historicalBytes);

        using var stale = await owner.GetAsync($"{path}/download?version={initialVersion}");
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        Assert.True(stale.Headers.CacheControl?.NoStore);
        Assert.False(stale.Headers.Contains("X-Content-Type-Options"));
        Assert.False(stale.Headers.Contains("Content-Security-Policy"));

        using var denied = await other.GetAsync($"{path}/download?version={latestVersion}");
        Assert.Equal(HttpStatusCode.Forbidden, denied.StatusCode);
        Assert.True(denied.Headers.CacheControl?.NoStore);
    }

    [Fact]
    public async Task BrowserCellSaveAndDownloadsPreserveMacroFormatAndOpaqueParts()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var original = InertMacroOfficePackage.Create();
        var created = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync("/shared/Report.XLSM", original, OwnerActor));
        var path = $"/api/workbooks/{created.ResourceId:D}";
        var view = await owner.GetFromJsonAsync<JsonElement>(path);
        var version = Field(view, "version");
        using var structural = await Post(new { version, edit = new { kind = "freezePanes", sheet = "Sheet1", range = "B2" } });
        Assert.Equal(HttpStatusCode.UnprocessableEntity, structural.StatusCode);

        using var save = await Post(new { version, changes = new[] { new { sheet = "Sheet1", address = "A1", value = "17" } } });
        var saved = await save.Content.ReadFromJsonAsync<JsonElement>();
        Assert.True(save.IsSuccessStatusCode, saved.GetRawText());
        const string mediaType = "application/vnd.ms-excel.sheet.macroEnabled.12";
        var latest = await AssertDownloadAsync(owner, $"{path}/download?version={Field(saved, "version")}", mediaType, "Report.XLSM");
        Assert.Equal(original, await AssertDownloadAsync(owner, $"{path}/versions/1/download?version={version}", mediaType, "Report.XLSM"));
        var before = InertMacroOfficePackage.ReadParts(original);
        var after = InertMacroOfficePackage.ReadParts(latest);
        Assert.Equal(before.Keys.Order(), after.Keys.Order());
        foreach (var (name, entry) in before.Where(part => part.Key is not (InertMacroOfficePackage.Worksheet or "xl/workbook.xml")))
            Assert.Equal(entry, after[name]);
        using var sheetBytes = new MemoryStream(after[InertMacroOfficePackage.Worksheet]);
        var sheet = XDocument.Load(sheetBytes);
        Assert.Equal("17", Assert.Single(sheet.Descendants(), element => element.Name.LocalName == "v").Value);

        async Task<HttpResponseMessage> Post(object body)
        {
            using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(body) };
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, Field(view, "csrfToken"));
            return await owner.SendAsync(request);
        }
    }

    [Fact]
    public async Task EmptyDocumentDownloadStreamsZeroBytesWithHeaders()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        const string fileName = "Empty.docx";
        const string mediaType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
        var created = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync($"/shared/{fileName}", [], OwnerActor));
        var path = $"/api/word/{created.ResourceId:D}";
        var versions = await owner.GetFromJsonAsync<JsonElement>(path + "/versions");
        var version = Field(versions, "version");

        var current = await AssertDownloadAsync(owner, $"{path}/download?version={version}", mediaType, fileName);
        Assert.Empty(current);

        var historical = await AssertDownloadAsync(owner, $"{path}/versions/1/download?version={version}", mediaType, fileName);
        Assert.Empty(historical);
    }

    [Fact]
    public void WorkbookAuthorForSaveReturnsOwnedReadOnlyPackageMatchingAuthorAndColdProjection()
    {
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var edit = new BrowserWorkbookEdit("freezePanes", "Sheet1", "B2");

        using var sourceForSave = new MemoryStream(original, writable: false);
        using var forSave = BrowserWorkbook.AuthorForSave(sourceForSave, edit, int.MaxValue);
        using var sourceForAuthor = new MemoryStream(original, writable: false);
        using var author = BrowserWorkbook.Author(sourceForAuthor, edit);

        Assert.False(forSave.CanWrite);
        Assert.False(forSave.TryGetBuffer(out _));
        Assert.True(author.CanWrite);

        // A candidate over the endpoint limit must reach its size check
        // directly, without allocating a read-only copy of the workbook.
        using var limitedInput = new MemoryStream(original, writable: false);
        using var oversized = BrowserWorkbook.AuthorForSave(limitedInput, edit, maxBytes: 1);
        Assert.True(oversized.CanWrite);

        var savedBytes = forSave.ToArray();
        forSave.Position = 0;
        var projected = BrowserWorkbook.Read(forSave);
        using var reopened = new MemoryStream(savedBytes, writable: false);
        var cold = BrowserWorkbook.Read(reopened);
        var authored = BrowserWorkbook.Read(author);

        Assert.True(JsonElement.DeepEquals(
            JsonSerializer.SerializeToElement(cold),
            JsonSerializer.SerializeToElement(projected)));
        Assert.True(JsonElement.DeepEquals(
            JsonSerializer.SerializeToElement(authored),
            JsonSerializer.SerializeToElement(projected)));
    }

    [Fact]
    public void AuthoringProjectionCachesCalculationsUnderTheCommittedWorkbookHash()
    {
        using var template = new MemoryStream(OfficeDocumentTemplates.CreateExcelWorkbook(), writable: false);
        using var original = BrowserWorkbook.Apply(template, [new("Sheet1", "A1", "=1+2", Formula: true)]);
        using var candidate = BrowserWorkbook.AuthorForSave(original, new("freezePanes", "Sheet1", "B2"), int.MaxValue);
        using var cache = new BrowserFormula.CalculationCache();

        BrowserWorkbook.Read(candidate, cache: cache);

        var key = Convert.ToHexString(SHA256.HashData(candidate.ToArray()));
        Assert.NotNull(cache.Find(key));
    }

    private static async Task<byte[]> AssertDownloadAsync(HttpClient client, string url, string mediaType, string fileName)
    {
        using var response = await client.GetAsync(url);
        response.EnsureSuccessStatusCode();
        Assert.True(response.Headers.CacheControl?.NoStore);
        Assert.Equal("nosniff", Assert.Single(response.Headers.GetValues("X-Content-Type-Options")));
        Assert.Equal("sandbox; default-src 'none'", Assert.Single(response.Headers.GetValues("Content-Security-Policy")));
        Assert.Equal(mediaType, response.Content.Headers.ContentType?.MediaType);
        Assert.Equal("attachment", response.Content.Headers.ContentDisposition?.DispositionType);
        Assert.Equal(fileName, response.Content.Headers.ContentDisposition?.FileNameStar);
        var bytes = await response.Content.ReadAsByteArrayAsync();
        Assert.Equal(bytes.LongLength, response.Content.Headers.ContentLength);
        return bytes;
    }

    private static async Task<JsonElement> SaveEditAsync(HttpClient client, string path, JsonElement view, string editor)
    {
        var version = Field(view, "version");
        object body = editor switch
        {
            "word" => new { version, tableEdit = new { kind = "insert", source = -1, rows = 1, columns = 1 } },
            "workbooks" => new { version, edit = new { kind = "freezePanes", sheet = "Sheet1", range = "B2" } },
            "slides" => new { version, edit = new { kind = "slideDuplicate", slide = 0 } },
            _ => throw new ArgumentOutOfRangeException(nameof(editor)),
        };
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(body) };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, Field(view, "csrfToken"));
        using var response = await client.SendAsync(request);
        var saved = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.True(response.IsSuccessStatusCode, saved.GetRawText());
        Assert.True(response.Headers.CacheControl?.NoStore);
        return saved;
    }

    private static string Field(JsonElement value, string name) =>
        Assert.IsType<string>(value.GetProperty(name).GetString());
}
