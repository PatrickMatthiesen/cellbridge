using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserDraftRecoveryTests
{
    private const string Owner = "draft-owner";
    private static readonly CellBridgeActor OwnerActor = new(new(Owner, Owner, Owner), CanCreate: true);

    [Theory]
    [InlineData("word", "docx")]
    [InlineData("workbooks", "xlsx")]
    [InlineData("slides", "pptx")]
    [InlineData("notes", "md")]
    [InlineData("notes", "txt")]
    public async Task KeySurvivesSignInAndEarlierRevisionsCannotUnlockDrafts(string editor, string type)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"Draft.{type}", type);
        var path = $"/api/{editor}/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var scope = Field(initial, "draftScope");
        var requestToken = Field(initial, "csrfToken");
        using var issued = await PostAsync(owner, path + "/draft-key", new { scope }, requestToken);
        var envelope = await ReadAsync(issued);
        var key = Field(envelope, "key");
        var sealedKey = Field(envelope, "envelope");
        Assert.Equal(43, key.Length);
        Assert.DoesNotContain(key, sealedKey);
        Assert.Equal(Field(initial, editor == "notes" ? "revision" : "version"), Field(envelope, "version"));
        var expiry = DateTimeOffset.FromUnixTimeMilliseconds(envelope.GetProperty("expiresAt").GetInt64());
        Assert.InRange(expiry, DateTimeOffset.UtcNow.AddHours(23), DateTimeOffset.UtcNow.AddHours(24));

        using var anonymous = fixture.CreateClient();
        using var signedOut = await PostAsync(anonymous, path + "/draft-key", new { scope, envelope = sealedKey }, requestToken);
        Assert.Equal(HttpStatusCode.Found, signedOut.StatusCode);
        using var signedBackIn = await fixture.SignInAsync(Owner);
        var current = await signedBackIn.GetFromJsonAsync<JsonElement>(path);
        Assert.Equal(scope, Field(current, "draftScope"));
        using var reopened = await PostAsync(signedBackIn, path + "/draft-key", new { scope, envelope = sealedKey }, Field(current, "csrfToken"));
        Assert.Equal(key, Field(await ReadAsync(reopened), "key"));

        using var noCsrf = await PostAsync(owner, path + "/draft-key", new { scope, envelope = sealedKey }, null);
        Assert.Equal(HttpStatusCode.BadRequest, noCsrf.StatusCode);
        var preview = await owner.GetFromJsonAsync<JsonElement>(path + "/versions/1");
        Assert.False(preview.TryGetProperty("draftScope", out _));
        using var previewKey = await PostAsync(owner, path + "/versions/1/draft-key", new { scope, envelope = sealedKey }, requestToken);
        Assert.Equal(HttpStatusCode.NotFound, previewKey.StatusCode);
    }

    [Theory]
    [InlineData("workbooks", "xlsx")]
    [InlineData("notes", "txt")]
    public async Task DraftKeyChecksSubjectHostResourceRevocationDeletionAndExpiry(string editorPath, string type)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        const string editorSubject = "draft-editor";
        using var editor = await fixture.SignInAsync(editorSubject, canCreate: false);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"Draft.{type}", type);
        var path = $"/api/{editorPath}/{id:D}";
        await GrantAsync(DocumentAccess.Read | DocumentAccess.Write);
        var editorView = await editor.GetFromJsonAsync<JsonElement>(path);
        var editorScope = Field(editorView, "draftScope");
        var editorCsrf = Field(editorView, "csrfToken");
        using var issued = await PostAsync(editor, path + "/draft-key", new { scope = editorScope }, editorCsrf);
        var sealedKey = Field(await ReadAsync(issued), "envelope");

        var ownerView = await owner.GetFromJsonAsync<JsonElement>(path);
        var ownerScope = Field(ownerView, "draftScope");
        var ownerCsrf = Field(ownerView, "csrfToken");
        Assert.NotEqual(ownerScope, editorScope);
        using var wrongSubject = await PostAsync(owner, path + "/draft-key", new { scope = editorScope, envelope = sealedKey }, ownerCsrf);
        Assert.Equal(HttpStatusCode.Conflict, wrongSubject.StatusCode);
        using var foreignEnvelope = await PostAsync(owner, path + "/draft-key", new { scope = ownerScope, envelope = sealedKey }, ownerCsrf);
        Assert.Equal(HttpStatusCode.Gone, foreignEnvelope.StatusCode);
        using var wrongHost = await PostAsync(editor, path + "/draft-key", new { scope = editorScope, envelope = sealedKey }, editorCsrf, "other.localhost");
        Assert.Equal(HttpStatusCode.Conflict, wrongHost.StatusCode);

        var expired = fixture.Services.GetRequiredService<IDataProtectionProvider>()
            .CreateProtector("CellBridge.BrowserDraft.Key.v1", editorSubject, editorScope).ToTimeLimitedDataProtector()
            .Protect("expired-test-key", DateTimeOffset.UtcNow.AddMinutes(-1));
        using var expiredKey = await PostAsync(editor, path + "/draft-key", new { scope = editorScope, envelope = expired }, editorCsrf);
        Assert.Equal(HttpStatusCode.Gone, expiredKey.StatusCode);
        await GrantAsync(DocumentAccess.Read);
        using var revoked = await PostAsync(editor, path + "/draft-key", new { scope = editorScope, envelope = sealedKey }, editorCsrf);
        Assert.Equal(HttpStatusCode.Forbidden, revoked.StatusCode);
        Assert.False((await editor.GetFromJsonAsync<JsonElement>(path)).TryGetProperty("draftScope", out _));
        await GrantAsync(DocumentAccess.None);
        using var removed = await PostAsync(editor, path + "/draft-key", new { scope = editorScope, envelope = sealedKey }, editorCsrf);
        Assert.Equal(HttpStatusCode.Forbidden, removed.StatusCode);

        var head = await fixture.Service.GetDocumentMetadataAsync(id, OwnerActor);
        Assert.Equal(DocumentDeletionStatus.Deleted,
            await fixture.Service.DeleteDocumentAsync(id, head.LifecycleGeneration, head.StateVersion, OwnerActor));
        using var deleted = await PostAsync(owner, path + "/draft-key", new { scope = ownerScope }, ownerCsrf);
        Assert.Equal(HttpStatusCode.NotFound, deleted.StatusCode);
        var (replacementId, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"Replacement.{type}", type);
        Assert.NotEqual(id, replacementId);
        using var replaced = await PostAsync(owner, $"/api/{editorPath}/{replacementId:D}/draft-key", new { scope = ownerScope }, ownerCsrf);
        Assert.Equal(HttpStatusCode.Conflict, replaced.StatusCode);

        async Task GrantAsync(DocumentAccess access)
        {
            var current = await fixture.Service.GetDocumentMetadataAsync(id, OwnerActor);
            Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(id,
                current.LifecycleGeneration, current.AuthorityGeneration, OwnerActor, new(editorSubject, editorSubject, "Editor"), access));
        }
    }

    [Fact]
    public async Task UnsealingAStaleDraftDoesNotLetTheOrdinarySaveOverwriteTheHead()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Draft.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var first = await owner.GetFromJsonAsync<JsonElement>(path);
        var scope = Field(first, "draftScope");
        var csrf = Field(first, "csrfToken");
        var version = Field(first, "version");
        using var issued = await PostAsync(owner, path + "/draft-key", new { scope }, csrf);
        var envelope = Field(await ReadAsync(issued), "envelope");
        using var save = await PostAsync(owner, path, Change("Newer"), csrf);
        var newer = await ReadAsync(save);
        using var unsealed = await PostAsync(owner, path + "/draft-key", new { scope, envelope }, csrf);
        Assert.Equal(Field(newer, "version"), Field(await ReadAsync(unsealed), "version"));
        using var stale = await PostAsync(owner, path, Change("Recovered"), csrf);
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        Assert.Equal(Field(newer, "version"), Field(await owner.GetFromJsonAsync<JsonElement>(path), "version"));

        object Change(string value) => new { version, changes = new[] { new { sheet = "Sheet1", address = "A1", value } } };
    }

    private static string Field(JsonElement element, string name) => element.GetProperty(name).GetString()!;

    private static async Task<JsonElement> ReadAsync(HttpResponseMessage response)
    {
        var body = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.True(response.IsSuccessStatusCode, body.GetRawText());
        Assert.True(response.Headers.CacheControl?.NoStore);
        return body;
    }

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, string path, object payload, string? csrf, string? host = null)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(payload) };
        if (csrf is not null) request.Headers.Add(AuthenticationServices.AntiforgeryHeader, csrf);
        if (host is not null) request.Headers.Host = host;
        return await client.SendAsync(request);
    }
}
