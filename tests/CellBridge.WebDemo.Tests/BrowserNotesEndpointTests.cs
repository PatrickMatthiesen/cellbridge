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
        var invalid = (await fixture.Service.CreateAsync("/Invalid.txt", [0xff], Owner))!;
        var oversized = (await fixture.Service.CreateAsync("/Large.md", new byte[256 * 1024 + 1], Owner))!;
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
        await AssertGetStatus(Api(invalid.ResourceId), HttpStatusCode.UnprocessableEntity);
        await AssertGetStatus(Api(oversized.ResourceId), HttpStatusCode.RequestEntityTooLarge);
        var unchanged = await owner.GetFromJsonAsync<JsonElement>(api);
        Assert.Equal(note.GetProperty("revision").GetString(), unchanged.GetProperty("revision").GetString());

        async Task AssertGetStatus(string path, HttpStatusCode expected)
        {
            using var response = await owner.GetAsync(path);
            Assert.Equal(expected, response.StatusCode);
        }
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
