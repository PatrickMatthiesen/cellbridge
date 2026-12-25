using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWordPageSetupTests
{
    private const string Owner = "word-page-setup-owner";
    private static readonly CellBridgeActor OwnerActor = new(new(Owner, Owner, Owner), CanCreate: true);
    private static readonly object LetterLandscape = new { width = 792, height = 612, top = 36, right = 54, bottom = 72, left = 84 };

    [Fact]
    public async Task WordPageSetupUsesExactRevisionHistoryWithTableEdits()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "PageSetup.docx", "docx");
        var path = $"/api/word/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.True(initial.GetProperty("canEditPageSetup").GetBoolean());
        var original = await DownloadAsync(owner, path, initial);

        var resized = await SaveAsync(owner, path, initial, new { version = Version(initial), pageSetup = LetterLandscape });
        Assert.True(resized.GetProperty("canEditPageSetup").GetBoolean());
        var page = resized.GetProperty("layout").GetProperty("page");
        Assert.Equal(792, page.GetProperty("width").GetDouble());
        Assert.Equal(612, page.GetProperty("height").GetDouble());
        Assert.Equal(36, page.GetProperty("top").GetDouble());
        Assert.Equal(54, page.GetProperty("right").GetDouble());
        Assert.Equal(72, page.GetProperty("bottom").GetDouble());
        Assert.Equal(84, page.GetProperty("left").GetDouble());
        var resizedBytes = await DownloadAsync(owner, path, resized);
        Assert.False(original.AsSpan().SequenceEqual(resizedBytes));

        var withTable = await SaveAsync(owner, path, resized, new
        {
            version = Version(resized), history = History(resized),
            tableEdit = new { kind = "insert", source = -1, rows = 1, columns = 1 },
        });
        var noTable = await SaveAsync(owner, path, withTable, Restore(withTable, withTable));
        Assert.Equal(resizedBytes, await DownloadAsync(owner, path, noTable));
        var undone = await SaveAsync(owner, path, noTable, Restore(noTable, resized));
        Assert.Equal(original, await DownloadAsync(owner, path, undone));
        var redone = await SaveAsync(owner, path, undone, Restore(undone, undone));
        Assert.Equal(resizedBytes, await DownloadAsync(owner, path, redone));
    }

    [Fact]
    public async Task WordPageSetupRequiresACompleteStandaloneCommandAndWriteAccess()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "PageSetup.docx", "docx");
        var path = $"/api/word/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var version = Version(initial);
        object[] invalid =
        [
            new { version, pageSetup = new { width = 792, height = 612, top = 36, right = 54, bottom = 72 } },
            new { version, pageSetup = new { width = "792", height = 612, top = 36, right = 54, bottom = 72, left = 84 } },
            new { version, pageSetup = new { width = 792, height = 612, top = 36, right = 54, bottom = 72, left = 800 } },
            new { version, pageSetup = LetterLandscape, paragraphs = initial.GetProperty("paragraphs") },
            new { version, pageSetup = LetterLandscape, restore = "proof" },
            new { version, pageSetup = LetterLandscape, edit = new { kind = "insert" } },
        ];
        foreach (var command in invalid)
        {
            using var rejected = await PostAsync(owner, path, initial, command);
            Assert.Equal(HttpStatusCode.BadRequest, rejected.StatusCode);
        }

        const string readerName = "word-page-setup-reader";
        var head = await fixture.Service.GetDocumentMetadataAsync(id, OwnerActor);
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(id,
            head.LifecycleGeneration, head.AuthorityGeneration, OwnerActor, new(readerName, readerName, readerName), DocumentAccess.Read));
        using var reader = await fixture.SignInAsync(readerName, canCreate: false);
        var readerView = await reader.GetFromJsonAsync<JsonElement>(path);
        Assert.False(readerView.GetProperty("canEditPageSetup").GetBoolean());
        using var forbidden = await PostAsync(reader, path, readerView, new { version = Version(readerView), pageSetup = LetterLandscape });
        Assert.Equal(HttpStatusCode.Forbidden, forbidden.StatusCode);
        Assert.Equal(version, Version(await owner.GetFromJsonAsync<JsonElement>(path)));
    }

    private static string Version(JsonElement view) => view.GetProperty("version").GetString()!;

    private static string History(JsonElement view) => view.GetProperty("history").GetString()!;

    private static object Restore(JsonElement current, JsonElement target) =>
        new { version = Version(current), history = History(current), restore = History(target) };

    private static Task<byte[]> DownloadAsync(HttpClient client, string path, JsonElement view) =>
        client.GetByteArrayAsync($"{path}/download?version={Version(view)}");

    private static async Task<JsonElement> SaveAsync(HttpClient client, string path, JsonElement view, object body)
    {
        using var response = await PostAsync(client, path, view, body);
        var result = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.True(response.StatusCode == HttpStatusCode.OK, result.GetRawText());
        return result;
    }

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, string path, JsonElement view, object body)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(body) };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, view.GetProperty("csrfToken").GetString());
        return await client.SendAsync(request);
    }
}
