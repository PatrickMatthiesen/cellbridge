using System.Net;
using System.Net.Http.Json;
using System.Text;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Editors.AspNetCore;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Builder;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserNotesEndpointTests
{
    private static readonly CellBridgeActor Owner = new(new("notes-owner", "notes-owner", "Notes Owner"), CanCreate: true);

    [Fact]
    public async Task MapsAuthorizedPageAndReadOnlyHistoryUnderHostRouteGroup()
    {
        await using var fixture = await StartAsync();
        var head = (await fixture.Service.CreateAsync("/Welcome.MD", "# Café\r\n"u8.ToArray(), Owner))!;
        using var owner = await fixture.SignInAsync(Owner.Identity.Subject);
        using var reader = await fixture.SignInAsync("notes-reader", canCreate: false);
        using var outsider = await fixture.SignInAsync("notes-outsider");
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(head.ResourceId,
            head.LifecycleGeneration, head.AuthorityGeneration, Owner, new("notes-reader", "notes-reader", "Reader"),
            DocumentAccess.Read));

        var page = $"/workspace/notes/{head.ResourceId:D}";
        var api = Api(head.ResourceId);
        using var html = await reader.GetAsync(page + "?returnUrl=%2Fworkspace%2Flibrary");
        Assert.Equal(HttpStatusCode.OK, html.StatusCode);
        Assert.Contains("default-src 'none'", Assert.Single(html.Headers.GetValues("Content-Security-Policy")));
        var markup = await html.Content.ReadAsStringAsync();
        Assert.Contains($"data-notes-api=\"{api}\"", markup);
        Assert.Contains("/workspace/_cellbridge/notes/", markup);
        Assert.Contains("data-notes-change-feed=\"false\"", markup);
        Assert.Contains("href=\"/workspace/library\"", markup);

        using var response = await reader.GetAsync(api);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.True(response.Headers.CacheControl!.NoStore);
        var visible = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.Equal("markdown", visible.GetProperty("format").GetString());
        Assert.Equal("# Café\r\n", visible.GetProperty("text").GetString());
        Assert.False(visible.GetProperty("canWrite").GetBoolean());
        Assert.Equal(JsonValueKind.Null, visible.GetProperty("csrfToken").ValueKind);

        var editable = await owner.GetFromJsonAsync<JsonElement>(api);
        Assert.True(editable.GetProperty("canWrite").GetBoolean());
        Assert.False(string.IsNullOrEmpty(editable.GetProperty("csrfToken").GetString()));
        var history = await reader.GetFromJsonAsync<JsonElement>(api + "/versions");
        var revision = Assert.Single(history.GetProperty("items").EnumerateArray()).GetProperty("revision").GetString();
        var past = await reader.GetFromJsonAsync<JsonElement>($"{api}/versions/{revision}");
        Assert.Equal(visible.GetProperty("text").GetString(), past.GetProperty("text").GetString());
        Assert.False(past.GetProperty("canWrite").GetBoolean());

        foreach (var path in new[] { page, api, api + "/versions", $"{api}/versions/{revision}" })
        {
            using var denied = await outsider.GetAsync(path);
            Assert.Equal(HttpStatusCode.Forbidden, denied.StatusCode);
        }
        using var deniedSave = await SendAsync(reader, api, Command(editable, "New text"), null);
        Assert.Equal(HttpStatusCode.Forbidden, deniedSave.StatusCode);
        using var deniedRestore = await SendAsync(reader, $"{api}/versions/{revision}/restore", Command(editable, null), null);
        Assert.Equal(HttpStatusCode.Forbidden, deniedRestore.StatusCode);
    }

    [Fact]
    public async Task RejectsMissingTokensWrongTypesAndInvalidOrOversizedUtf8()
    {
        await using var fixture = await StartAsync();
        var head = (await fixture.Service.CreateAsync("/Plain.txt", "Plain text"u8.ToArray(), Owner))!;
        var incompatible = (await fixture.Service.CreateAsync("/Plain.bin", [], Owner))!;
        await Assert.ThrowsAsync<InvalidDataException>(async () =>
            await fixture.Service.CreateAsync("/Invalid.txt", [0xff], Owner));
        var oversized = (await fixture.Service.CreateAsync("/Large.md", Encoding.UTF8.GetBytes(new string('a', 256 * 1024 + 1)), Owner))!;
        using var owner = await fixture.SignInAsync(Owner.Identity.Subject);
        var api = Api(head.ResourceId);
        var note = await owner.GetFromJsonAsync<JsonElement>(api);
        Assert.Equal("text", note.GetProperty("format").GetString());
        var csrf = note.GetProperty("csrfToken").GetString();

        using var missingToken = await SendAsync(owner, api, Command(note, "attempt"), null);
        Assert.Equal(HttpStatusCode.BadRequest, missingToken.StatusCode);
        using var raw = await owner.PostAsync(api, new StringContent("attempt", Encoding.UTF8, "text/plain"));
        Assert.Equal(HttpStatusCode.UnsupportedMediaType, raw.StatusCode);
        using var put = await owner.PutAsJsonAsync(api, Command(note, "attempt"));
        Assert.Equal(HttpStatusCode.MethodNotAllowed, put.StatusCode);
        using var oversizedChange = await SendAsync(owner, api, Command(note, new string('é', 128 * 1024 + 1)), csrf);
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, oversizedChange.StatusCode);
        using var invalidCommand = new HttpRequestMessage(HttpMethod.Post, api)
        {
            Content = new ByteArrayContent([0x7b, 0xff, 0x7d]),
        };
        invalidCommand.Content.Headers.ContentType = new("application/json");
        invalidCommand.Headers.Add("X-CellBridge-CSRF", csrf);
        using var invalidChange = await owner.SendAsync(invalidCommand);
        Assert.Equal(HttpStatusCode.UnprocessableEntity, invalidChange.StatusCode);

        await AssertGetStatus(Api(incompatible.ResourceId), HttpStatusCode.UnsupportedMediaType);
        await AssertGetStatus(Api(Guid.NewGuid()), HttpStatusCode.NotFound);
        using var nul = await SendAsync(owner, api, Command(note, "embedded\0zero"), csrf);
        Assert.Equal(HttpStatusCode.UnprocessableEntity, nul.StatusCode);
        await AssertGetStatus(Api(oversized.ResourceId), HttpStatusCode.RequestEntityTooLarge);
        var unchanged = await owner.GetFromJsonAsync<JsonElement>(api);
        Assert.Equal(note.GetProperty("revision").GetString(), unchanged.GetProperty("revision").GetString());

        async Task AssertGetStatus(string path, HttpStatusCode expected)
        {
            using var response = await owner.GetAsync(path);
            Assert.Equal(expected, response.StatusCode);
        }
    }

    [Theory]
    [InlineData("md", "")]
    [InlineData("txt", "Already saved")]
    public async Task BrowserSavesReplaysAndRestoresWithoutOverwritingAnotherWriter(string extension, string original)
    {
        await using var fixture = await StartAsync();
        var head = (await fixture.Service.CreateAsync($"/shared/Plan.{extension}", Encoding.UTF8.GetBytes(original), Owner))!;
        using var owner = await fixture.SignInAsync(Owner.Identity.Subject);
        var api = Api(head.ResourceId);
        var start = await owner.GetFromJsonAsync<JsonElement>(api);
        var csrf = start.GetProperty("csrfToken").GetString();
        var first = Command(start, "# Café\r\n- [x] One\r\n");
        using var write = await SendAsync(owner, api, first, csrf);
        Assert.Equal(HttpStatusCode.OK, write.StatusCode);
        using var retry = await SendAsync(owner, api, first, csrf);
        Assert.Equal(HttpStatusCode.OK, retry.StatusCode);
        Assert.Equal(await write.Content.ReadAsStringAsync(), await retry.Content.ReadAsStringAsync());
        var saved = await owner.GetFromJsonAsync<JsonElement>(api);
        Assert.Equal("# Café\r\n- [x] One\r\n", saved.GetProperty("text").GetString());
        Assert.Equal("2", saved.GetProperty("revision").GetString());

        using var stale = await SendAsync(owner, api, Command(start, "overwritten"), csrf);
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        var locks = new SharedDocumentLocks(fixture.Service);
        Assert.True((await locks.ApplyAsync(head.ResourceId, HostLockOperation.Acquire, "editor", Owner)).Success);
        using var blocked = await SendAsync(owner, api, Command(saved, "locked"), csrf);
        Assert.Equal(HttpStatusCode.Locked, blocked.StatusCode);
        Assert.True((await locks.ApplyAsync(head.ResourceId, HostLockOperation.Release, "editor", Owner)).Success);
        using var second = await SendAsync(owner, api, Command(saved, "next"), csrf);
        Assert.Equal(HttpStatusCode.OK, second.StatusCode);
        var restorePath = $"{api}/versions/1/restore";
        using var staleRestore = await SendAsync(owner, restorePath, Command(saved, null), csrf);
        Assert.Equal(HttpStatusCode.Conflict, staleRestore.StatusCode);
        var latest = await owner.GetFromJsonAsync<JsonElement>(api);
        Assert.Equal("next", latest.GetProperty("text").GetString());
        var restore = Command(latest, null);
        using var restored = await SendAsync(owner, restorePath, restore, csrf);
        Assert.Equal(HttpStatusCode.OK, restored.StatusCode);
        using var repeated = await SendAsync(owner, restorePath, restore, csrf);
        Assert.Equal(HttpStatusCode.OK, repeated.StatusCode);
        var final = await owner.GetFromJsonAsync<JsonElement>($"/api/notes/{head.ResourceId:D}");
        Assert.Equal(original, final.GetProperty("text").GetString());
        Assert.Equal("4", final.GetProperty("revision").GetString());
        var history = await owner.GetFromJsonAsync<JsonElement>(api + "/versions");
        Assert.Equal(4, history.GetProperty("items").GetArrayLength());
        var previous = await owner.GetFromJsonAsync<JsonElement>(api + "/versions/3");
        Assert.Equal("next", previous.GetProperty("text").GetString());
    }

    [Theory]
    [InlineData("md", "markdown")]
    [InlineData("txt", "text")]
    public async Task LibraryCreatesEmptyNotesWithOpenAndDownloadActions(string type, string format)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        var workspace = new DocumentWorkspace(fixture.Service);
        var result = await workspace.CreateAsync("Our plan", type, Owner, default);
        Assert.Equal(201, result.StatusCode);
        var id = result.Document!.ResourceId;
        using var owner = await fixture.SignInAsync(Owner.Identity.Subject);
        var library = await owner.GetStringAsync("/library");
        Assert.Contains($"href=\"/notes/{id}\"", library);
        Assert.Contains("Open note", library);
        Assert.Contains($"download=\"Our plan.{type}\"", library);
        var page = await owner.GetStringAsync($"/notes/{id}");
        Assert.Contains($"data-notes-api=\"/api/notes/{id}\"", page);
        Assert.Contains("data-notes-change-feed=\"true\"", page);
        var feed = $"/api/documents/{id}/changes";
        var baseline = await owner.GetFromJsonAsync<JsonElement>(feed);
        var note = await owner.GetFromJsonAsync<JsonElement>($"/api/notes/{id}");
        Assert.Equal(format, note.GetProperty("format").GetString());
        Assert.Equal("", note.GetProperty("text").GetString());
        using var save = await SendAsync(owner, $"/api/notes/{id}", Command(note, "Meeting notes"),
            note.GetProperty("csrfToken").GetString());
        Assert.Equal(HttpStatusCode.OK, save.StatusCode);
        var cursor = Uri.EscapeDataString(baseline.GetProperty("cursor").GetString()!);
        var next = await owner.GetFromJsonAsync<JsonElement>(feed + "?cursor=" + cursor);
        var change = Assert.Single(next.GetProperty("changes").EnumerateArray());
        Assert.Equal("saved", change.GetProperty("kind").GetString());
        Assert.Equal("2", change.GetProperty("revision").GetString());
    }

    private static Task<BrowserEditorFixture> StartAsync() => BrowserEditorFixture.StartAsync(
        configureEndpoints: app => app.MapGroup("/workspace").MapCellBridgeNotes("/workspace/library"));

    private static string Api(Guid id) => $"/workspace/api/notes/{id:D}";

    private static object Command(JsonElement note, string? text) => new
    {
        operationId = Guid.NewGuid().ToString("N"),
        revision = note.GetProperty("revision").GetString(),
        lifecycleGeneration = note.GetProperty("lifecycleGeneration").GetString(),
        text,
    };

    private static async Task<HttpResponseMessage> SendAsync(HttpClient client, string path, object command, string? csrf)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(command) };
        if (csrf is not null) request.Headers.Add("X-CellBridge-CSRF", csrf);
        return await client.SendAsync(request);
    }
}
