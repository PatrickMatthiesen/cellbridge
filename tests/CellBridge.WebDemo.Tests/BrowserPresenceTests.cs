using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Time.Testing;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserPresenceTests
{
    private const string OwnerSubject = "presence-owner-id";
    private const string PeerSubject = "presence-peer-id";
    private const string OwnerName = "Document Owner";
    private const string PeerName = "Editing Peer";
    private const DocumentAccess ReadWrite = DocumentAccess.Read | DocumentAccess.Write;

    [Theory]
    [InlineData("docx", "word")]
    [InlineData("xlsx", "workbooks")]
    [InlineData("pptx", "slides")]
    public async Task PeersSeeEachOtherAndTheNextHeartbeatReportsASave(string type, string route)
    {
        var clock = new FakeTimeProvider();
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton<TimeProvider>(clock));
        using var owner = await fixture.SignInAsync(OwnerSubject, displayName: OwnerName);
        using var peer = await fixture.SignInAsync(PeerSubject, canCreate: false, displayName: PeerName);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"Presence.{type}", type);
        await SetAccessAsync(fixture.Service, id, ReadWrite);
        var path = $"/api/{route}/{id:D}";
        var ownerView = await ReadViewAsync(owner, path);
        var peerView = await ReadViewAsync(peer, path);
        Assert.True(ownerView.CanWrite);
        Assert.True(peerView.CanWrite);
        Assert.Equal(ownerView.Version, peerView.Version);
        Assert.NotEqual(ownerView.PresenceScope, peerView.PresenceScope);
        var ownerTab = Guid.NewGuid();
        var peerTab = Guid.NewGuid();
        var initialBytes = await owner.GetByteArrayAsync(download);

        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true);
        await AssertPresenceAsync(peer, path, peerView, peerTab, peerView.Version, canWrite: true, OwnerName);
        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true, PeerName);
        Assert.Equal(initialBytes, await owner.GetByteArrayAsync(download));

        const string text = "Peer saved this text";
        using var saved = await PostAsync(peer, path, Edit(type, peerView.Version, text), peerView.CsrfToken);
        Assert.Equal(HttpStatusCode.OK, saved.StatusCode);
        var saveBody = await saved.Content.ReadFromJsonAsync<JsonElement>();
        var accepted = ReadView(saveBody);
        Assert.True(accepted.CanWrite);
        Assert.Contains(text, saveBody.GetRawText());
        Assert.NotEqual(ownerView.Version, accepted.Version);
        Assert.Equal(peerView.PresenceScope, accepted.PresenceScope);
        var savedBytes = await owner.GetByteArrayAsync(download);
        Assert.False(initialBytes.AsSpan().SequenceEqual(savedBytes));

        await AssertPresenceAsync(owner, path, ownerView, ownerTab, accepted.Version, canWrite: true, PeerName);
        await AssertPresenceAsync(peer, path, accepted, peerTab, accepted.Version, canWrite: true, OwnerName);
        Assert.Equal(savedBytes, await owner.GetByteArrayAsync(download));
    }

    [Theory]
    [InlineData("docx", "word")]
    [InlineData("xlsx", "workbooks")]
    [InlineData("pptx", "slides")]
    public async Task FirstHeartbeatReportsWriteAccessGrantedAfterOpening(string type, string route)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(OwnerSubject, displayName: OwnerName);
        using var peer = await fixture.SignInAsync(PeerSubject, canCreate: false, displayName: PeerName);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"Upgrade.{type}", type);
        await SetAccessAsync(fixture.Service, id, DocumentAccess.Read);
        var path = $"/api/{route}/{id:D}";
        var initial = await ReadViewAsync(peer, path);
        Assert.False(initial.CanWrite);

        await SetAccessAsync(fixture.Service, id, ReadWrite);
        await AssertPresenceAsync(peer, path, initial, Guid.NewGuid(), initial.Version, canWrite: true);
        var refreshed = await ReadViewAsync(peer, path);
        Assert.True(refreshed.CanWrite);
        Assert.Equal(initial.Version, refreshed.Version);
        Assert.Equal(initial.PresenceScope, refreshed.PresenceScope);
    }

    [Fact]
    public async Task WordViewReportsWriteAccessForAProtectedDocument()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(OwnerSubject, displayName: OwnerName);
        using var bytes = new MemoryStream();
        bytes.Write(OfficeDocumentTemplates.CreateWordDocument());
        bytes.Position = 0;
        using (var document = WordprocessingDocument.Open(bytes, isEditable: true))
        {
            document.MainDocumentPart!.DocumentSettingsPart!.Settings!.AddChild(new DocumentProtection
            {
                Edit = DocumentProtectionValues.ReadOnly,
                Enforcement = true,
            });
        }
        var head = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync("/shared/Protected.docx", bytes.ToArray(),
            new(OwnerIdentity, CanCreate: true)));
        var path = $"/api/word/{head.ResourceId:D}";
        var body = await owner.GetFromJsonAsync<JsonElement>(path);
        var view = ReadView(body);
        Assert.True(view.CanWrite);
        Assert.False(body.GetProperty("canEdit").GetBoolean());
        Assert.False(body.GetProperty("canReview").GetBoolean());
        await AssertPresenceAsync(owner, path, view, Guid.NewGuid(), view.Version, canWrite: true);

        var revisions = await owner.GetFromJsonAsync<JsonElement>(path + "/revisions");
        Assert.False(revisions.TryGetProperty("canWrite", out _));
    }

    [Fact]
    public async Task DuplicateTabsListOnePeerAndLeaveOnlyRemovesTheSendingTab()
    {
        var clock = new FakeTimeProvider();
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton<TimeProvider>(clock));
        using var owner = await fixture.SignInAsync(OwnerSubject, displayName: OwnerName);
        using var peer = await fixture.SignInAsync(PeerSubject, canCreate: false, displayName: PeerName);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Tabs.docx", "docx");
        await SetAccessAsync(fixture.Service, id, ReadWrite);
        var path = $"/api/word/{id:D}";
        var ownerView = await ReadViewAsync(owner, path);
        var peerView = await ReadViewAsync(peer, path);
        var sharedTabId = Guid.NewGuid();
        var secondPeerTab = Guid.NewGuid();

        await AssertPresenceAsync(owner, path, ownerView, sharedTabId, ownerView.Version, canWrite: true);
        await AssertPresenceAsync(peer, path, peerView, sharedTabId, peerView.Version, canWrite: true, OwnerName);
        await AssertPresenceAsync(peer, path, peerView, secondPeerTab, peerView.Version, canWrite: true, OwnerName);
        await AssertPresenceAsync(owner, path, ownerView, sharedTabId, ownerView.Version, canWrite: true, PeerName);

        for (var attempt = 0; attempt < 2; attempt++)
        {
            using var leave = await SendPresenceAsync(peer, path, peerView.PresenceScope, sharedTabId,
                peerView.CsrfToken, leave: true);
            await AssertPresenceResponseAsync(leave, peerView.Version, canWrite: true, OwnerName);
        }
        await AssertPresenceAsync(owner, path, ownerView, sharedTabId, ownerView.Version, canWrite: true, PeerName);

        using var lastLeave = await SendPresenceAsync(peer, path, peerView.PresenceScope, secondPeerTab,
            peerView.CsrfToken, leave: true);
        await AssertPresenceResponseAsync(lastLeave, peerView.Version, canWrite: true, OwnerName);
        await AssertPresenceAsync(owner, path, ownerView, sharedTabId, ownerView.Version, canWrite: true);
    }

    [Fact]
    public async Task AnIdlePeerExpiresAtTwentySeconds()
    {
        var clock = new FakeTimeProvider();
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton<TimeProvider>(clock));
        using var owner = await fixture.SignInAsync(OwnerSubject, displayName: OwnerName);
        using var peer = await fixture.SignInAsync(PeerSubject, canCreate: false, displayName: PeerName);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Expiry.xlsx", "xlsx");
        await SetAccessAsync(fixture.Service, id, DocumentAccess.Read);
        var path = $"/api/workbooks/{id:D}";
        var ownerView = await ReadViewAsync(owner, path);
        var peerView = await ReadViewAsync(peer, path);
        var ownerTab = Guid.NewGuid();
        var peerTab = Guid.NewGuid();

        await AssertPresenceAsync(peer, path, peerView, peerTab, peerView.Version, canWrite: false);
        clock.Advance(TimeSpan.FromMilliseconds(19_999));
        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true, PeerName);
        clock.Advance(TimeSpan.FromMilliseconds(1));
        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true);
        await AssertPresenceAsync(peer, path, peerView, peerTab, peerView.Version, canWrite: false, OwnerName);
    }

    [Fact]
    public async Task ExpiredCredentialsRemovePresenceBeforeTheIdleTimeoutAndPreventRenewal()
    {
        var clock = new FakeTimeProvider();
        var authLifetime = TimeSpan.FromSeconds(5);
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton<TimeProvider>(clock));
        using var owner = await fixture.SignInAsync(OwnerSubject, displayName: OwnerName);
        using var peer = await fixture.SignInAsync(PeerSubject, canCreate: false, displayName: PeerName,
            expiresAt: clock.GetUtcNow() + authLifetime);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "AuthExpiry.docx", "docx");
        await SetAccessAsync(fixture.Service, id, DocumentAccess.Read);
        var path = $"/api/word/{id:D}";
        var ownerView = await ReadViewAsync(owner, path);
        var peerView = await ReadViewAsync(peer, path);
        var ownerTab = Guid.NewGuid();
        var peerTab = Guid.NewGuid();

        await AssertPresenceAsync(peer, path, peerView, peerTab, peerView.Version, canWrite: false);
        var lastMillisecond = TimeSpan.FromMilliseconds(1);
        clock.Advance(authLifetime - lastMillisecond);
        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true, PeerName);

        clock.Advance(lastMillisecond);
        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true);
        using var renewal = await SendPresenceAsync(peer, path, peerView.PresenceScope, peerTab, peerView.CsrfToken);
        Assert.Equal(HttpStatusCode.Forbidden, renewal.StatusCode);
        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true);
    }

    [Theory]
    [InlineData("docx", "word")]
    [InlineData("xlsx", "workbooks")]
    [InlineData("pptx", "slides")]
    public async Task HeartbeatRequiresAuthenticationCsrfAndCurrentReadAccess(string type, string route)
    {
        var clock = new FakeTimeProvider();
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton<TimeProvider>(clock));
        using var owner = await fixture.SignInAsync(OwnerSubject, displayName: OwnerName);
        using var peer = await fixture.SignInAsync(PeerSubject, displayName: PeerName);
        using var anonymous = fixture.CreateClient();
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"Access.{type}", type);
        var path = $"/api/{route}/{id:D}";
        var ownerView = await ReadViewAsync(owner, path);
        var ownerTab = Guid.NewGuid();
        var peerTab = Guid.NewGuid();

        using var challenge = await SendPresenceAsync(anonymous, path, ownerView.PresenceScope, ownerTab, ownerView.CsrfToken);
        Assert.Equal(HttpStatusCode.Redirect, challenge.StatusCode);
        var libraryToken = await BrowserEditorFixture.ReadLibraryCsrfTokenAsync(peer);
        using var noGrant = await SendPresenceAsync(peer, path, ownerView.PresenceScope, peerTab, libraryToken);
        Assert.Equal(HttpStatusCode.Forbidden, noGrant.StatusCode);

        await SetAccessAsync(fixture.Service, id, ReadWrite);
        var peerView = await ReadViewAsync(peer, path);
        using var missingCsrf = await SendPresenceAsync(peer, path, peerView.PresenceScope, peerTab, csrfToken: null);
        Assert.Equal(HttpStatusCode.BadRequest, missingCsrf.StatusCode);
        using var foreignCsrf = await SendPresenceAsync(peer, path, peerView.PresenceScope, peerTab, ownerView.CsrfToken);
        Assert.Equal(HttpStatusCode.BadRequest, foreignCsrf.StatusCode);
        using var foreignScope = await SendPresenceAsync(peer, path, ownerView.PresenceScope, peerTab, peerView.CsrfToken);
        Assert.Equal(HttpStatusCode.Conflict, foreignScope.StatusCode);
        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true);
        await AssertPresenceAsync(peer, path, peerView, peerTab, peerView.Version, canWrite: true, OwnerName);
        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true, PeerName);

        await SetAccessAsync(fixture.Service, id, DocumentAccess.Read);
        await AssertPresenceAsync(peer, path, peerView, peerTab, peerView.Version, canWrite: false, OwnerName);
        await SetAccessAsync(fixture.Service, id, DocumentAccess.None);
        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true);
        using var revoked = await SendPresenceAsync(peer, path, peerView.PresenceScope, peerTab, peerView.CsrfToken);
        Assert.Equal(HttpStatusCode.Forbidden, revoked.StatusCode);
    }

    [Fact]
    public async Task ScopesAndPeersAreIsolatedBetweenResources()
    {
        var clock = new FakeTimeProvider();
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton<TimeProvider>(clock));
        using var owner = await fixture.SignInAsync(OwnerSubject, displayName: OwnerName);
        using var peer = await fixture.SignInAsync(PeerSubject, canCreate: false, displayName: PeerName);
        var (firstId, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "First.pptx", "pptx");
        var bytes = await owner.GetByteArrayAsync(download);
        var second = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync("/shared/Second.pptx", bytes,
            new(OwnerIdentity, CanCreate: true)));
        await SetAccessAsync(fixture.Service, firstId, DocumentAccess.Read);
        await SetAccessAsync(fixture.Service, second.ResourceId, DocumentAccess.Read);
        var firstPath = $"/api/slides/{firstId:D}";
        var secondPath = $"/api/slides/{second.ResourceId:D}";
        var firstOwnerView = await ReadViewAsync(owner, firstPath);
        var firstPeerView = await ReadViewAsync(peer, firstPath);
        var secondOwnerView = await ReadViewAsync(owner, secondPath);
        var secondPeerView = await ReadViewAsync(peer, secondPath);
        Assert.NotEqual(firstPeerView.PresenceScope, secondPeerView.PresenceScope);
        var ownerTab = Guid.NewGuid();
        var peerTab = Guid.NewGuid();

        await AssertPresenceAsync(peer, firstPath, firstPeerView, peerTab, firstPeerView.Version, canWrite: false);
        await AssertPresenceAsync(owner, firstPath, firstOwnerView, ownerTab, firstOwnerView.Version, canWrite: true, PeerName);
        using var wrongResource = await SendPresenceAsync(peer, secondPath, firstPeerView.PresenceScope, peerTab, secondPeerView.CsrfToken);
        Assert.Equal(HttpStatusCode.Conflict, wrongResource.StatusCode);
        await AssertPresenceAsync(owner, secondPath, secondOwnerView, ownerTab, secondOwnerView.Version, canWrite: true);
        await AssertPresenceAsync(peer, secondPath, secondPeerView, peerTab, secondPeerView.Version, canWrite: false, OwnerName);
    }

    [Fact]
    public async Task NewGenerationRejectsTheOldScopeAndStartsWithoutOldPeers()
    {
        var clock = new FakeTimeProvider();
        var id = Guid.NewGuid();
        var bytes = OfficeDocumentTemplates.CreateWordDocument();
        var documents = await SeedGenerationAsync(id, bytes, 1);
        await using var fixture = await BrowserEditorFixture.StartAsync(services =>
        {
            services.AddSingleton<TimeProvider>(clock);
            services.AddTransient(_ => documents);
        });
        using var owner = await fixture.SignInAsync(OwnerSubject, displayName: OwnerName);
        using var peer = await fixture.SignInAsync(PeerSubject, canCreate: false, displayName: PeerName);
        var path = $"/api/word/{id:D}";
        var oldOwnerView = await ReadViewAsync(owner, path);
        var oldPeerView = await ReadViewAsync(peer, path);
        var ownerTab = Guid.NewGuid();
        var peerTab = Guid.NewGuid();
        await AssertPresenceAsync(peer, path, oldPeerView, peerTab, oldPeerView.Version, canWrite: false);
        await AssertPresenceAsync(owner, path, oldOwnerView, ownerTab, oldOwnerView.Version, canWrite: true, PeerName);

        // Change the backing store while retaining the host and resource ID to isolate the generation check.
        documents = await SeedGenerationAsync(id, bytes, 2);
        var newOwnerView = await ReadViewAsync(owner, path);
        var newPeerView = await ReadViewAsync(peer, path);
        Assert.NotEqual(oldOwnerView.PresenceScope, newOwnerView.PresenceScope);
        Assert.NotEqual(oldPeerView.PresenceScope, newPeerView.PresenceScope);
        using var stale = await SendPresenceAsync(peer, path, oldPeerView.PresenceScope, peerTab, newPeerView.CsrfToken);
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        await AssertPresenceAsync(owner, path, newOwnerView, ownerTab, newOwnerView.Version, canWrite: true);
        await AssertPresenceAsync(peer, path, newPeerView, peerTab, newPeerView.Version, canWrite: false, OwnerName);
    }

    private static SubjectIdentity OwnerIdentity => new(OwnerSubject, OwnerSubject, OwnerName);
    private static SubjectIdentity PeerIdentity => new(PeerSubject, PeerSubject, PeerName);

    private static async Task<CellBridgeDocumentService> SeedGenerationAsync(Guid id, byte[] bytes, long generation)
    {
        var content = new InMemoryContentStore();
        var documents = new CellBridgeDocumentService(new(new InMemoryDocumentRepository(content), content));
        var document = await IndexedDocumentPublicationBuilder.CreateAsync(id, "/shared/Generation.docx", bytes,
            DocumentSecurity.Create(OwnerIdentity), content, documents.Provider.Limits, lifecycleGeneration: generation);
        Assert.True((await documents.Provider.Documents.CreateAsync(document)).Created);
        await SetAccessAsync(documents, id, DocumentAccess.Read);
        return documents;
    }

    private static async Task SetAccessAsync(CellBridgeDocumentService documents, Guid id, DocumentAccess access)
    {
        var control = Assert.IsType<DocumentControlRead>(await documents.Provider.Documents.ReadControlAsync(id));
        var head = control.Head;
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await documents.SetRecipientGrantAsync(id,
            head.LifecycleGeneration, head.AuthorityGeneration, new(OwnerIdentity), PeerIdentity, access));
    }

    private static async Task<EditorView> ReadViewAsync(HttpClient client, string path) =>
        ReadView(await client.GetFromJsonAsync<JsonElement>(path));

    private static EditorView ReadView(JsonElement json)
    {
        var version = json.GetProperty("version").GetString();
        var scope = json.GetProperty("presenceScope").GetString();
        var csrfToken = json.GetProperty("csrfToken").GetString();
        Assert.False(string.IsNullOrWhiteSpace(version));
        Assert.False(string.IsNullOrWhiteSpace(scope));
        Assert.False(string.IsNullOrWhiteSpace(csrfToken));
        Assert.NotEqual(json.GetProperty("mergeScope").GetString(), scope);
        return new(version, scope, csrfToken, json.GetProperty("canWrite").GetBoolean());
    }

    private static async Task AssertPresenceAsync(HttpClient client, string path, EditorView view, Guid tabId,
        string version, bool canWrite, params string[] peers)
    {
        using var response = await SendPresenceAsync(client, path, view.PresenceScope, tabId, view.CsrfToken);
        await AssertPresenceResponseAsync(response, version, canWrite, peers);
    }

    private static async Task AssertPresenceResponseAsync(HttpResponseMessage response, string version,
        bool canWrite, params string[] peers)
    {
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.True(response.Headers.CacheControl?.NoStore);
        var body = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.Equal(new[] { "canWrite", "collaborators", "version" },
            body.EnumerateObject().Select(property => property.Name).Order(StringComparer.Ordinal));
        Assert.Equal(version, body.GetProperty("version").GetString());
        Assert.Equal(canWrite, body.GetProperty("canWrite").GetBoolean());
        var actualPeers = body.GetProperty("collaborators").EnumerateArray().Select(peer =>
        {
            var name = Assert.Single(peer.EnumerateObject());
            Assert.Equal("name", name.Name);
            return name.Value.GetString();
        });
        Assert.Equal(peers.Order(StringComparer.Ordinal), actualPeers.Order(StringComparer.Ordinal));
    }

    private static Task<HttpResponseMessage> SendPresenceAsync(HttpClient client, string path, string presenceScope,
        Guid tabId, string? csrfToken, bool leave = false)
    {
        object body = leave ? new { presenceScope, tabId, leave } : new { presenceScope, tabId };
        return PostAsync(client, path + "/presence", body, csrfToken);
    }

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, string path, object body, string? csrfToken)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(body) };
        if (csrfToken is not null) request.Headers.Add(AuthenticationServices.AntiforgeryHeader, csrfToken);
        return await client.SendAsync(request);
    }

    private static object Edit(string type, string version, string text) => type switch
    {
        "docx" => new { version, paragraphs = new[] { new
        {
            source = 0, style = "normal", align = "left", runs = new[] { new { text } },
        } } },
        "xlsx" => new { version, changes = new[] { new { sheet = "Sheet1", address = "A1", value = text } } },
        "pptx" => new { version, changes = new[] { new { slide = 0, shape = -1, paragraph = 0, text } } },
        _ => throw new ArgumentOutOfRangeException(nameof(type)),
    };

    private sealed record EditorView(string Version, string PresenceScope, string CsrfToken, bool CanWrite);
}
