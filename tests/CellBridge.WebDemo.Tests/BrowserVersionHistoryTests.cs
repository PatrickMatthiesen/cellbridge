using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserVersionHistoryTests
{
    private const string Owner = "version-owner";
    private const string DisplayName = "Version Author";
    private static readonly CellBridgeActor OwnerActor = new(new(Owner, Owner, DisplayName), CanCreate: true);

    [Theory]
    [InlineData("word", "docx", "layout")]
    [InlineData("workbooks", "xlsx", "sheets")]
    [InlineData("slides", "pptx", "deck")]
    public async Task EarlierRevisionsCanBePreviewedDownloadedAndRestoredAsNewVersions(string editor, string extension, string projection)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner, displayName: DisplayName);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"History.{extension}", extension);
        var path = $"/api/{editor}/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var initialVersion = Field(initial, "version");
        var originalBytes = await owner.GetByteArrayAsync($"{path}/download?version={initialVersion}");
        var saved = await SaveEditAsync(owner, path, initial, editor);
        var latestVersion = Field(saved, "version");
        Assert.NotEqual(initialVersion, latestVersion);
        Assert.False(JsonElement.DeepEquals(initial.GetProperty(projection), saved.GetProperty(projection)));

        using var listResponse = await owner.GetAsync(path + "/versions?offset=0");
        var list = await ReadSuccessAsync(listResponse);
        Assert.Equal(latestVersion, Field(list, "version"));
        Assert.Equal("2", Field(list, "currentRevision"));
        Assert.True(list.GetProperty("canRestore").GetBoolean());
        Assert.Equal(JsonValueKind.Null, list.GetProperty("nextOffset").ValueKind);
        var items = list.GetProperty("items").EnumerateArray().ToArray();
        Assert.Equal(new[] { "2", "1" }, items.Select(item => Field(item, "revision")));
        Assert.All(items, item =>
        {
            Assert.Equal(4, item.GetPropertyCount());
            Assert.Equal(DisplayName, Field(item, "author"));
            Assert.Equal(DateTimeKind.Utc, item.GetProperty("modifiedUtc").GetDateTime().Kind);
        });
        Assert.Equal(originalBytes.LongLength, items[1].GetProperty("size").GetInt64());

        using var previewResponse = await owner.GetAsync(path + "/versions/1");
        var preview = await ReadSuccessAsync(previewResponse);
        Assert.Equal(initialVersion, Field(preview, "version"));
        Assert.True(JsonElement.DeepEquals(initial.GetProperty(projection), preview.GetProperty(projection)));
        Assert.False(preview.GetProperty("canWrite").GetBoolean());
        Assert.False(preview.GetProperty("canEdit").GetBoolean());
        if (editor == "word") Assert.False(preview.GetProperty("canReview").GetBoolean());
        Assert.Equal(JsonValueKind.Null, preview.GetProperty("presenceScope").ValueKind);
        Assert.Equal(JsonValueKind.Null, preview.GetProperty("mergeScope").ValueKind);

        using var download = await owner.GetAsync($"{path}/versions/1/download?version={initialVersion}");
        download.EnsureSuccessStatusCode();
        Assert.True(download.Headers.CacheControl?.NoStore);
        Assert.Equal("nosniff", Assert.Single(download.Headers.GetValues("X-Content-Type-Options")));
        Assert.Equal(originalBytes, await download.Content.ReadAsByteArrayAsync());
        Assert.Equal(latestVersion, Field(await owner.GetFromJsonAsync<JsonElement>(path), "version"));

        using var response = await PostAsync(owner, path + "/versions/1/restore", RestoreCommand(list, initialVersion), Field(list, "csrfToken"));
        var restored = await ReadSuccessAsync(response);
        Assert.Equal("3", Field(restored, "revision"));
        var restoredVersion = Field(restored, "version");
        Assert.NotEqual(initialVersion, restoredVersion);
        Assert.NotEqual(latestVersion, restoredVersion);
        Assert.Equal(restoredVersion, Field(await owner.GetFromJsonAsync<JsonElement>(path), "version"));
        Assert.Equal(originalBytes, await owner.GetByteArrayAsync($"{path}/download?version={restoredVersion}"));
        var published = await fixture.Service.GetDocumentMetadataAsync(id, OwnerActor);
        Assert.Equal(1, published.Counters.RestoreReceipts);
        Assert.Equal(3, published.Counters.Revisions);
    }

    [Fact]
    public async Task VersionActionsRejectMissingStaleUnauthorizedAndLockedRequests()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var reader = await fixture.SignInAsync("version-reader", canCreate: false);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "History.docx", "docx");
        var path = $"/api/word/{id:D}";
        var first = await owner.GetFromJsonAsync<JsonElement>(path + "/versions");
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        await SaveEditAsync(owner, path, initial, "word");
        var current = await owner.GetFromJsonAsync<JsonElement>(path + "/versions");

        await AssertGetStatusAsync(reader, path + "/versions", HttpStatusCode.Forbidden);
        var head = await fixture.Service.GetDocumentMetadataAsync(id, OwnerActor);
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(id,
            head.LifecycleGeneration, head.AuthorityGeneration, OwnerActor, new("version-reader", "reader", "Reader"), DocumentAccess.Read));
        var readOnly = await reader.GetFromJsonAsync<JsonElement>(path + "/versions");
        Assert.False(readOnly.GetProperty("canRestore").GetBoolean());
        await AssertGetStatusAsync(reader, path + "/versions/1", HttpStatusCode.OK);
        await AssertGetStatusAsync(owner, path + "/versions/99", HttpStatusCode.NotFound);
        await AssertGetStatusAsync(owner, path + "/versions/99/download?version=" + Field(current, "version"), HttpStatusCode.NotFound);
        await AssertGetStatusAsync(owner, path + "/versions/1/download?version=" + Field(current, "version"), HttpStatusCode.Conflict);
        await AssertGetStatusAsync(owner, $"/api/workbooks/{id:D}/versions", HttpStatusCode.UnsupportedMediaType);
        await RejectRestoreAsync(reader, "1", readOnly, HttpStatusCode.Forbidden);
        await RejectRestoreAsync(owner, "1", current, HttpStatusCode.BadRequest, includeToken: false);
        await RejectRestoreAsync(owner, "1", first, HttpStatusCode.Conflict);
        await RejectRestoreAsync(owner, "2", current, HttpStatusCode.Conflict);
        await RejectRestoreAsync(owner, "1", current, HttpStatusCode.Conflict, previewVersion: Field(current, "version"));
        await RejectRestoreAsync(owner, "99", current, HttpStatusCode.NotFound);

        var locks = new SharedDocumentLocks(fixture.Service);
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, "version-history-lock", OwnerActor)).Success);
        await RejectRestoreAsync(owner, "1", current, HttpStatusCode.Locked);
        Assert.Equal(Field(current, "version"), Field(await owner.GetFromJsonAsync<JsonElement>(path), "version"));
        Assert.Equal(0, (await fixture.Service.GetDocumentMetadataAsync(id, OwnerActor)).Counters.RestoreReceipts);

        async Task RejectRestoreAsync(HttpClient client, string target, JsonElement source, HttpStatusCode status,
            bool includeToken = true, string? previewVersion = null)
        {
            using var response = await PostAsync(client, $"{path}/versions/{target}/restore",
                RestoreCommand(source, previewVersion ?? Field(initial, "version")),
                includeToken ? Field(source, "csrfToken") : null);
            Assert.Equal(status, response.StatusCode);
            Assert.True(response.Headers.CacheControl?.NoStore);
        }
    }

    [Fact]
    public async Task VersionHistoryUsesBoundedNewestFirstPages()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "History.docx", "docx");
        for (ulong revision = 1; revision <= 25; revision++)
            await fixture.Service.RestoreRevisionAsync(id, 1, revision, $"seed-{revision}", OwnerActor);

        var path = $"/api/word/{id:D}/versions";
        var first = await owner.GetFromJsonAsync<JsonElement>(path);
        var offset = first.GetProperty("nextOffset").GetInt32();
        var second = await owner.GetFromJsonAsync<JsonElement>($"{path}?offset={offset}");
        Assert.Equal(25, offset);
        Assert.Equal(Field(first, "version"), Field(second, "version"));
        Assert.Equal("26", Field(second, "currentRevision"));
        Assert.Equal(JsonValueKind.Null, second.GetProperty("nextOffset").ValueKind);
        Assert.Equal(Enumerable.Range(1, 26).Reverse().Select(number => number.ToString()),
            first.GetProperty("items").EnumerateArray().Concat(second.GetProperty("items").EnumerateArray())
                .Select(item => Field(item, "revision")));
        await AssertGetStatusAsync(owner, path + "?offset=-1", HttpStatusCode.BadRequest);
        await AssertGetStatusAsync(owner, path + "?offset=0&offset=1", HttpStatusCode.BadRequest);
    }

    [Fact]
    public async Task InvalidHistoricalFormatCannotBePreviewedOrRestored()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var created = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync("/shared/History.xlsx",
            OfficeDocumentTemplates.CreateExcelWorkbook(), OwnerActor));
        var id = created.ResourceId;
        await fixture.Service.RenameDocumentAsync(id, "History.docx", OwnerActor);
        var original = await owner.GetFromJsonAsync<JsonElement>($"/api/word/{id:D}/versions");
        var locks = new SharedDocumentLocks(fixture.Service);
        const string token = "replace-history-package";
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, token, OwnerActor)).Success);
        using var valid = new MemoryStream(OfficeDocumentTemplates.CreateWordDocument());
        await fixture.Service.SaveWholeFileAsync(id, valid, token, OwnerActor, token);
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Release, token, OwnerActor)).Success);

        var path = $"/api/word/{id:D}";
        var current = await owner.GetFromJsonAsync<JsonElement>(path + "/versions");
        await AssertGetStatusAsync(owner, path + "/versions/1", HttpStatusCode.UnprocessableEntity);
        using var response = await PostAsync(owner, path + "/versions/1/restore", RestoreCommand(current, Field(original, "version")), Field(current, "csrfToken"));
        Assert.Equal(HttpStatusCode.UnprocessableEntity, response.StatusCode);
        Assert.Equal(Field(current, "version"), Field(await owner.GetFromJsonAsync<JsonElement>(path), "version"));
    }

    private static async Task<JsonElement> SaveEditAsync(HttpClient client, string path, JsonElement view, string editor)
    {
        var version = Field(view, "version");
        object body = editor switch
        {
            "word" => new { version, tableEdit = new { kind = "insert", source = -1, rows = 1, columns = 1 } },
            "workbooks" => new { version, changes = new[] { new { sheet = "Sheet1", address = "A1", value = "Changed" } } },
            "slides" => new { version, edit = new { kind = "slideDuplicate", slide = 0 } },
            _ => throw new ArgumentOutOfRangeException(nameof(editor)),
        };
        using var response = await PostAsync(client, path, body, Field(view, "csrfToken"));
        return await ReadSuccessAsync(response);
    }

    private static object RestoreCommand(JsonElement list, string sourceVersion) =>
        new { version = Field(list, "version"), currentRevision = Field(list, "currentRevision"), sourceVersion };

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, string path, object body, string? token)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(body) };
        if (token is not null) request.Headers.Add(AuthenticationServices.AntiforgeryHeader, token);
        return await client.SendAsync(request);
    }

    private static async Task AssertGetStatusAsync(HttpClient client, string path, HttpStatusCode status)
    {
        using var response = await client.GetAsync(path);
        Assert.Equal(status, response.StatusCode);
        Assert.True(response.Headers.CacheControl?.NoStore);
    }

    private static async Task<JsonElement> ReadSuccessAsync(HttpResponseMessage response)
    {
        var body = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.True(response.IsSuccessStatusCode, body.GetRawText());
        Assert.True(response.Headers.CacheControl?.NoStore);
        return body;
    }

    private static string Field(JsonElement value, string name) => Assert.IsType<string>(value.GetProperty(name).GetString());
}
