using System.Net;
using System.Net.Http.Json;
using System.Net.WebSockets;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Client;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.AspNetCore.Hosting.Server;
using Microsoft.AspNetCore.TestHost;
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
    public async Task ProgrammaticEditLeaseDoesNotAppearInBrowserPresence(string type, string route)
    {
        TestServer? testServer = null;
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton<TimeProvider>(provider =>
        {
            testServer = Assert.IsType<TestServer>(provider.GetRequiredService<IServer>());
            return TimeProvider.System;
        }), enableOfficeRealTime: false);
        using var owner = fixture.CreateClient();
        var cookie = await SignInForLiveAsync(owner, OwnerSubject, OwnerName);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"Programmatic.{type}", type);
        await SetAccessAsync(fixture.Service, id, ReadWrite);
        var documentUri = new Uri(owner.BaseAddress!, download.Split('?')[0]);
        await using var writer = await CellBridgeDocumentSession.OpenAsync(fixture.CreateTransport(new(PeerIdentity)), documentUri,
            new() { Mode = CellBridgeDocumentSessionMode.EagerWriter, EnableRealTime = false, AutomaticallyRenewParticipation = false });

        var control = Assert.IsType<DocumentControlRead>(await fixture.Service.Provider.Documents.ReadControlAsync(id));
        var editor = Assert.Single(control.Editors);
        Assert.Equal(writer.ClientId, editor.ClientId);
        Assert.Equal(PeerIdentity, editor.Owner);
        Assert.True(editor.AsEditor);
        Assert.True(editor.ExpiresUtc > control.UtcNow);

        var path = $"/api/{route}/{id:D}";
        var view = await ReadViewAsync(owner, path);
        var tabId = Guid.NewGuid();
        await AssertPresenceAsync(owner, path, view, tabId, view.Version, canWrite: true);
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        using var socket = await ConnectLiveAsync(Assert.IsType<TestServer>(testServer), path, cookie, timeout.Token);
        await SendLiveAsync(socket, new { view.PresenceScope, tabId }, timeout.Token);
        await ReadLiveSnapshotAsync(socket, view.Version, timeout.Token);
    }

    [Theory]
    [InlineData("docx", "word")]
    [InlineData("xlsx", "workbooks")]
    [InlineData("pptx", "slides")]
    public async Task HeartbeatProjectsLocationsOnlyForTheCurrentVersion(string type, string route)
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
        var location = Location(type);
        using var positioned = await SendPresenceAsync(peer, path, peerView.PresenceScope, peerTab,
            peerView.CsrfToken, version: peerView.Version, location: location);
        var positionBody = await AssertPresenceResponseAsync(positioned, peerView.Version, canWrite: true, OwnerName);
        Assert.True(positionBody.GetProperty("live").GetBoolean());
        var visiblePeer = Assert.Single(await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version,
            canWrite: true, PeerName));
        Assert.True(JsonElement.DeepEquals(JsonSerializer.SerializeToElement(location), visiblePeer.GetProperty("location")));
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

        var afterSave = Assert.Single(await AssertPresenceAsync(owner, path, ownerView, ownerTab, accepted.Version,
            canWrite: true, PeerName));
        Assert.Equal(visiblePeer.GetProperty("id").GetString(), afterSave.GetProperty("id").GetString());
        Assert.False(afterSave.TryGetProperty("location", out _));
        using var stalePosition = await SendPresenceAsync(peer, path, accepted.PresenceScope, peerTab,
            accepted.CsrfToken, version: peerView.Version, location: location);
        await AssertPresenceResponseAsync(stalePosition, accepted.Version, canWrite: true, OwnerName);
        var afterStalePosition = Assert.Single(await AssertPresenceAsync(owner, path, ownerView, ownerTab, accepted.Version,
            canWrite: true, PeerName));
        Assert.False(afterStalePosition.TryGetProperty("location", out _));
        using var invalidPosition = await SendPresenceAsync(peer, path, accepted.PresenceScope, peerTab,
            accepted.CsrfToken, version: accepted.Version, location: InvalidLocation(type));
        Assert.Equal(HttpStatusCode.BadRequest, invalidPosition.StatusCode);
        var afterInvalidPosition = Assert.Single(await AssertPresenceAsync(owner, path, ownerView, ownerTab, accepted.Version,
            canWrite: true, PeerName));
        Assert.False(afterInvalidPosition.TryGetProperty("location", out _));
        await AssertPresenceAsync(peer, path, accepted, peerTab, accepted.Version, canWrite: true, OwnerName);
        Assert.Equal(savedBytes, await owner.GetByteArrayAsync(download));
    }

    [Fact]
    public async Task LivePresenceChecksOriginAccessAndRegistrationAndPushesPeerChanges()
    {
        var clock = new FakeTimeProvider();
        TestServer? testServer = null;
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton<TimeProvider>(provider =>
        {
            testServer = Assert.IsType<TestServer>(provider.GetRequiredService<IServer>());
            return clock;
        }));
        using var owner = fixture.CreateClient();
        using var peer = fixture.CreateClient();
        var ownerCookie = await SignInForLiveAsync(owner, OwnerSubject, OwnerName);
        var peerCookie = await SignInForLiveAsync(peer, PeerSubject, PeerName);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Live.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var ownerView = await ReadViewAsync(owner, path);
        var ownerTab = Guid.NewGuid();
        var peerTab = Guid.NewGuid();
        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true);

        var server = Assert.IsType<TestServer>(testServer);
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        var ct = timeout.Token;
        await Assert.ThrowsAsync<InvalidOperationException>(() => ConnectLiveAsync(server, path, "", ct));
        await Assert.ThrowsAsync<InvalidOperationException>(() => ConnectLiveAsync(server, path, ownerCookie, ct,
            origin: "https://elsewhere.test"));

        await SetAccessAsync(fixture.Service, id, DocumentAccess.Read);
        var peerView = await ReadViewAsync(peer, path);
        var revokedTab = Guid.NewGuid();
        await AssertPresenceAsync(peer, path, peerView, revokedTab, peerView.Version, canWrite: false, OwnerName);
        using (var pending = await ConnectLiveAsync(server, path, peerCookie, ct))
        {
            await SetAccessAsync(fixture.Service, id, DocumentAccess.None);
            await SendLiveAsync(pending, new { peerView.PresenceScope, tabId = revokedTab }, ct);
            var rejected = await pending.ReceiveAsync(new byte[64].AsMemory(), ct);
            Assert.Equal(WebSocketMessageType.Close, rejected.MessageType);
            Assert.Equal(WebSocketCloseStatus.PolicyViolation, pending.CloseStatus);
        }
        var denied = await Assert.ThrowsAsync<InvalidOperationException>(() => ConnectLiveAsync(server, path, peerCookie, ct));
        Assert.Contains("403", denied.Message);

        // The owner's first snapshot also removes the revoked peer before access is granted again.
        using var ownerSocket = await ConnectLiveAsync(server, path, ownerCookie, ct);
        await SendLiveAsync(ownerSocket, new { ownerView.PresenceScope, tabId = ownerTab }, ct);
        await ReadLiveSnapshotAsync(ownerSocket, ownerView.Version, ct);

        await SetAccessAsync(fixture.Service, id, DocumentAccess.Read);
        peerView = await ReadViewAsync(peer, path);
        using (var missingCsrf = await SendPresenceAsync(peer, path, peerView.PresenceScope, peerTab, csrfToken: null))
            Assert.Equal(HttpStatusCode.BadRequest, missingCsrf.StatusCode);
        await AssertLiveJoinRejectedAsync(server, path, peerCookie, peerView.PresenceScope, peerTab, ct);
        await AssertLiveJoinRejectedAsync(server, path, peerCookie, ownerView.PresenceScope, ownerTab, ct);

        await AssertPresenceAsync(peer, path, peerView, peerTab, peerView.Version, canWrite: false, OwnerName);
        using var peerSocket = await ConnectLiveAsync(server, path, peerCookie, ct);
        await SendLiveAsync(peerSocket, new { peerView.PresenceScope, tabId = peerTab }, ct);
        await ReadLiveSnapshotAsync(peerSocket, peerView.Version, ct, OwnerName);
        var joined = Assert.Single(await ReadLiveSnapshotAsync(ownerSocket, ownerView.Version, ct, PeerName));

        var location = Location("xlsx");
        await SendLiveAsync(peerSocket, new { peerView.Version, location }, ct);
        var moved = Assert.Single(await ReadLiveSnapshotAsync(ownerSocket, ownerView.Version, ct, PeerName, location));
        Assert.Equal(joined.GetProperty("id").GetString(), moved.GetProperty("id").GetString());
        // A slow HTTP renewal may carry the cursor from before the live connection opened.
        using var delayed = await SendPresenceAsync(peer, path, peerView.PresenceScope, peerTab, peerView.CsrfToken,
            version: peerView.Version, location: new { sheet = 0, row = 0, column = 0 });
        await AssertPresenceResponseAsync(delayed, peerView.Version, canWrite: false, OwnerName);
        var polled = Assert.Single(await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version,
            canWrite: true, PeerName));
        Assert.True(JsonElement.DeepEquals(moved, polled));

        await SendLiveAsync(peerSocket, new { peerView.Version, location = (object?)null }, ct);
        await ReadLiveSnapshotAsync(ownerSocket, ownerView.Version, ct, PeerName);
        using var leave = await SendPresenceAsync(peer, path, peerView.PresenceScope, peerTab, peerView.CsrfToken, leave: true);
        await AssertPresenceResponseAsync(leave, peerView.Version, canWrite: false, OwnerName);
        await ReadLiveSnapshotAsync(ownerSocket, ownerView.Version, ct);

        // After a fresh join, revoking read access must terminate an already open stream
        // and remove its cursor even if neither browser sends another heartbeat.
        await AssertPresenceAsync(peer, path, peerView, peerTab, peerView.Version, canWrite: false, OwnerName);
        using var rejoined = await ConnectLiveAsync(server, path, peerCookie, ct);
        await SendLiveAsync(rejoined, new { peerView.PresenceScope, tabId = peerTab }, ct);
        await ReadLiveSnapshotAsync(rejoined, peerView.Version, ct, OwnerName);
        await SendLiveAsync(rejoined, new { peerView.Version, location }, ct);
        await ReadLiveSnapshotAsync(ownerSocket, ownerView.Version, ct, PeerName, location);
        await SetAccessAsync(fixture.Service, id, DocumentAccess.None);
        await ReadLiveSnapshotAsync(ownerSocket, ownerView.Version, ct);
        var closed = await rejoined.ReceiveAsync(new byte[4096].AsMemory(), ct);
        Assert.Equal(WebSocketMessageType.Close, closed.MessageType);
        Assert.Equal(WebSocketCloseStatus.PolicyViolation, rejoined.CloseStatus);
    }

    [Fact]
    public async Task LiveChecksReportGrantsVersionsAndHeartbeatsWithoutPollingForLeaseRenewal()
    {
        var clock = new FakeTimeProvider();
        var content = new InMemoryContentStore();
        var repository = new MetadataReadRepository(new InMemoryDocumentRepository(content));
        var documents = new CellBridgeDocumentService(new(repository, content));
        TestServer? testServer = null;
        await using var fixture = await BrowserEditorFixture.StartAsync(services =>
        {
            services.AddSingleton<TimeProvider>(provider =>
            {
                testServer = Assert.IsType<TestServer>(provider.GetRequiredService<IServer>());
                return clock;
            });
            services.AddTransient(_ => documents);
        });
        using var owner = await fixture.SignInAsync(OwnerSubject, displayName: OwnerName);
        using var peer = fixture.CreateClient();
        var cookie = await SignInForLiveAsync(peer, PeerSubject, PeerName);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Lease.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        await SetAccessAsync(documents, id, DocumentAccess.Read);
        var view = await ReadViewAsync(peer, path);
        var ownerView = await ReadViewAsync(owner, path);
        var tabId = Guid.NewGuid();
        var renew = new { view.PresenceScope, tabId, renew = true };
        await AssertPresenceAsync(peer, path, view, tabId, view.Version, canWrite: false);
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(18));
        var ct = timeout.Token;
        using var socket = await ConnectLiveAsync(Assert.IsType<TestServer>(testServer), path, cookie, ct);
        await SendLiveAsync(socket, new { view.PresenceScope, tabId }, ct);
        var first = await ReadMessageAsync();
        Assert.False(first.GetProperty("canWrite").GetBoolean());
        Assert.Equal(view.Version, first.GetProperty("version").GetString());
        var reads = repository.MetadataReads;
        clock.Advance(TimeSpan.FromSeconds(12));
        using var wrong = await PostAsync(owner, path + "/presence", renew, ownerView.CsrfToken);
        Assert.Equal(HttpStatusCode.Conflict, wrong.StatusCode);
        using var missingToken = await PostAsync(peer, path + "/presence", renew, null);
        Assert.Equal(HttpStatusCode.BadRequest, missingToken.StatusCode);
        using var renewed = await PostAsync(peer, path + "/presence", renew, view.CsrfToken);
        Assert.Equal(HttpStatusCode.NoContent, renewed.StatusCode);
        Assert.Equal(reads, repository.MetadataReads);
        clock.Advance(TimeSpan.FromSeconds(9));
        var pulse = await ReadMessageAsync();
        AssertProperties(pulse, "heartbeat");
        Assert.True(pulse.GetProperty("heartbeat").GetBoolean());
        Assert.Equal(reads + 1, repository.MetadataReads);

        await SetAccessAsync(documents, id, ReadWrite);
        await SendLiveAsync(socket, new { view.Version, location = Location("xlsx") }, ct);
        var upgraded = await ReadMessageAsync();
        Assert.True(upgraded.GetProperty("canWrite").GetBoolean());
        Assert.Equal(view.Version, upgraded.GetProperty("version").GetString());

        using var save = await PostAsync(owner, path, Edit("xlsx", ownerView.Version, "New value"), ownerView.CsrfToken);
        save.EnsureSuccessStatusCode();
        var saved = ReadView(await save.Content.ReadFromJsonAsync<JsonElement>());
        await SendLiveAsync(socket, new { view.Version, location = (object?)null }, ct);
        var changed = await ReadMessageAsync();
        Assert.Equal(saved.Version, changed.GetProperty("version").GetString());

        clock.Advance(TimeSpan.FromSeconds(11));
        using var stale = await PostAsync(peer, path + "/presence", renew, view.CsrfToken);
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);

        async Task<JsonElement> ReadMessageAsync()
        {
            var bytes = new byte[4096];
            var result = await socket.ReceiveAsync(bytes.AsMemory(), ct);
            Assert.Equal(WebSocketMessageType.Text, result.MessageType);
            Assert.True(result.EndOfMessage);
            return JsonSerializer.Deserialize<JsonElement>(bytes.AsSpan(0, result.Count));
        }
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
        var visiblePeer = Assert.Single(await AssertPresenceAsync(owner, path, ownerView, sharedTabId, ownerView.Version,
            canWrite: true, PeerName));
        var personId = visiblePeer.GetProperty("id").GetString()!;
        Assert.DoesNotContain(PeerSubject, personId);
        Assert.DoesNotContain(peerView.PresenceScope, personId);
        Assert.DoesNotContain(sharedTabId.ToString("D"), personId, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain(secondPeerTab.ToString("D"), personId, StringComparison.OrdinalIgnoreCase);

        var position = new { table = 1, row = 2, column = 0 };
        using var moved = await SendPresenceAsync(peer, path, peerView.PresenceScope, sharedTabId,
            peerView.CsrfToken, version: peerView.Version, location: position);
        await AssertPresenceResponseAsync(moved, peerView.Version, canWrite: true, OwnerName);
        await AssertPresenceAsync(peer, path, peerView, secondPeerTab, peerView.Version, canWrite: true, OwnerName);
        var active = Assert.Single(await AssertPresenceAsync(owner, path, ownerView, sharedTabId, ownerView.Version,
            canWrite: true, PeerName));
        Assert.True(JsonElement.DeepEquals(JsonSerializer.SerializeToElement(position), active.GetProperty("location")));

        for (var attempt = 0; attempt < 2; attempt++)
        {
            using var leave = await SendPresenceAsync(peer, path, peerView.PresenceScope, sharedTabId,
                peerView.CsrfToken, leave: true);
            await AssertPresenceResponseAsync(leave, peerView.Version, canWrite: true, OwnerName);
        }
        var remainingPeer = Assert.Single(await AssertPresenceAsync(owner, path, ownerView, sharedTabId, ownerView.Version,
            canWrite: true, PeerName));
        Assert.Equal(personId, remainingPeer.GetProperty("id").GetString());
        Assert.False(remainingPeer.TryGetProperty("location", out _));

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
        var firstPeer = Assert.Single(await AssertPresenceAsync(owner, firstPath, firstOwnerView, ownerTab,
            firstOwnerView.Version, canWrite: true, PeerName));
        using var wrongResource = await SendPresenceAsync(peer, secondPath, firstPeerView.PresenceScope, peerTab, secondPeerView.CsrfToken);
        Assert.Equal(HttpStatusCode.Conflict, wrongResource.StatusCode);
        await AssertPresenceAsync(owner, secondPath, secondOwnerView, ownerTab, secondOwnerView.Version, canWrite: true);
        await AssertPresenceAsync(peer, secondPath, secondPeerView, peerTab, secondPeerView.Version, canWrite: false, OwnerName);
        var secondPeer = Assert.Single(await AssertPresenceAsync(owner, secondPath, secondOwnerView, ownerTab,
            secondOwnerView.Version, canWrite: true, PeerName));
        Assert.NotEqual(firstPeer.GetProperty("id").GetString(), secondPeer.GetProperty("id").GetString());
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

    [Fact]
    public async Task HeartbeatKeepsTabsThatJoinedAfterItsGrantSnapshotAndRemovesRevokedTabs()
    {
        var clock = new FakeTimeProvider();
        var content = new InMemoryContentStore();
        var repository = new MetadataReadRepository(new InMemoryDocumentRepository(content));
        var documents = new CellBridgeDocumentService(new(repository, content));
        await using var fixture = await BrowserEditorFixture.StartAsync(services =>
        {
            services.AddSingleton<TimeProvider>(clock);
            services.AddTransient(_ => documents);
        });
        using var owner = await fixture.SignInAsync(OwnerSubject, displayName: OwnerName);
        using var peer = await fixture.SignInAsync(PeerSubject, canCreate: false, displayName: PeerName);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "LateJoin.docx", "docx");
        var path = $"/api/word/{id:D}";
        var ownerView = await ReadViewAsync(owner, path);
        var ownerTab = Guid.NewGuid();
        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true);

        // The next owner heartbeat gets the old head after both newly authorized tabs have joined.
        var readsAfterJoin = 0;
        repository.AfterNextRead(async () =>
        {
            await SetAccessAsync(documents, id, DocumentAccess.Read);
            var peerView = await ReadViewAsync(peer, path);
            await AssertPresenceAsync(peer, path, peerView, Guid.NewGuid(), peerView.Version, canWrite: false, OwnerName);
            await AssertPresenceAsync(peer, path, peerView, Guid.NewGuid(), peerView.Version, canWrite: false, OwnerName);
            readsAfterJoin = repository.MetadataReads;
        });
        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true, PeerName);
        Assert.Equal(readsAfterJoin + 1, repository.MetadataReads);

        var before = repository.MetadataReads;
        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true, PeerName);
        Assert.Equal(before + 1, repository.MetadataReads);

        await SetAccessAsync(documents, id, DocumentAccess.None);
        before = repository.MetadataReads;
        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true);
        Assert.Equal(before + 2, repository.MetadataReads);

        await SetAccessAsync(documents, id, DocumentAccess.Read);
        await AssertPresenceAsync(owner, path, ownerView, ownerTab, ownerView.Version, canWrite: true);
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

    private static async Task<JsonElement[]> AssertPresenceAsync(HttpClient client, string path, EditorView view, Guid tabId,
        string version, bool canWrite, params string[] peers)
    {
        using var response = await SendPresenceAsync(client, path, view.PresenceScope, tabId, view.CsrfToken);
        var body = await AssertPresenceResponseAsync(response, version, canWrite, peers);
        return body.GetProperty("collaborators").EnumerateArray().ToArray();
    }

    private static async Task<JsonElement> AssertPresenceResponseAsync(HttpResponseMessage response, string version,
        bool canWrite, params string[] peers)
    {
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.True(response.Headers.CacheControl?.NoStore);
        var body = await response.Content.ReadFromJsonAsync<JsonElement>();
        AssertProperties(body, "canWrite", "collaborators", "live", "version");
        Assert.Equal(version, body.GetProperty("version").GetString());
        Assert.Equal(canWrite, body.GetProperty("canWrite").GetBoolean());
        _ = body.GetProperty("live").GetBoolean();
        var actualPeers = ReadCollaborators(body);
        Assert.Equal(peers.Order(StringComparer.Ordinal), actualPeers.Select(peer => peer.GetProperty("name").GetString())
            .Order(StringComparer.Ordinal));
        return body;
    }

    private static JsonElement[] ReadCollaborators(JsonElement body)
    {
        var collaborators = body.GetProperty("collaborators").EnumerateArray().ToArray();
        foreach (var peer in collaborators)
        {
            Assert.False(string.IsNullOrWhiteSpace(peer.GetProperty("id").GetString()));
            Assert.False(string.IsNullOrWhiteSpace(peer.GetProperty("name").GetString()));
            if (peer.TryGetProperty("location", out var location))
            {
                AssertProperties(peer, "id", "location", "name");
                Assert.Equal(JsonValueKind.Object, location.ValueKind);
            }
            else
            {
                AssertProperties(peer, "id", "name");
            }
        }
        return collaborators;
    }

    private static void AssertProperties(JsonElement element, params string[] properties) =>
        Assert.Equal(properties, element.EnumerateObject().Select(property => property.Name).Order(StringComparer.Ordinal));

    private static Task<HttpResponseMessage> SendPresenceAsync(HttpClient client, string path, string presenceScope,
        Guid tabId, string? csrfToken, bool leave = false, string? version = null, object? location = null)
    {
        object body = leave ? new { presenceScope, tabId, leave }
            : version is null ? new { presenceScope, tabId } : new { presenceScope, tabId, version, location };
        return PostAsync(client, path + "/presence", body, csrfToken);
    }

    private static async Task<string> SignInForLiveAsync(HttpClient client, string subject, string name)
    {
        using var response = await client.GetAsync($"/test-sign-in/{subject}?canCreate=true&displayName={Uri.EscapeDataString(name)}");
        response.EnsureSuccessStatusCode();
        return Assert.Single(response.Headers.GetValues("Set-Cookie")).Split(';', 2)[0];
    }

    private static Task<WebSocket> ConnectLiveAsync(TestServer server, string path, string cookie, CancellationToken ct,
        string origin = "https://localhost")
    {
        var client = server.CreateWebSocketClient();
        client.ConfigureRequest = request =>
        {
            request.Headers.Origin = origin;
            request.Headers.Cookie = cookie;
        };
        return client.ConnectAsync(new Uri($"wss://localhost{path}/presence/live"), ct);
    }

    private static Task SendLiveAsync(WebSocket socket, object command, CancellationToken ct) =>
        socket.SendAsync(new ArraySegment<byte>(JsonSerializer.SerializeToUtf8Bytes(command, JsonSerializerOptions.Web)),
            WebSocketMessageType.Text, endOfMessage: true, ct);

    private static async Task AssertLiveJoinRejectedAsync(TestServer server, string path, string cookie,
        string presenceScope, Guid tabId, CancellationToken ct)
    {
        using var rejected = await ConnectLiveAsync(server, path, cookie, ct);
        await SendLiveAsync(rejected, new { presenceScope, tabId }, ct);
        var closed = await rejected.ReceiveAsync(new byte[64].AsMemory(), ct);
        Assert.Equal(WebSocketMessageType.Close, closed.MessageType);
        Assert.Equal(WebSocketCloseStatus.PolicyViolation, rejected.CloseStatus);
    }

    private static async Task<JsonElement[]> ReadLiveSnapshotAsync(WebSocket socket, string version, CancellationToken ct,
        string? peerName = null, object? location = null)
    {
        var expectedLocation = JsonSerializer.SerializeToElement(location);
        var buffer = new byte[4096];
        while (true)
        {
            ct.ThrowIfCancellationRequested();
            using var message = new MemoryStream();
            ValueWebSocketReceiveResult result;
            do
            {
                result = await socket.ReceiveAsync(buffer.AsMemory(), ct);
                Assert.Equal(WebSocketMessageType.Text, result.MessageType);
                message.Write(buffer, 0, result.Count);
            } while (!result.EndOfMessage);

            using var document = JsonDocument.Parse(message.ToArray());
            var body = document.RootElement;
            if (body.TryGetProperty("heartbeat", out var heartbeat))
            {
                Assert.True(heartbeat.GetBoolean());
                continue;
            }
            AssertProperties(body, "canWrite", "collaborators", "version");
            _ = body.GetProperty("canWrite").GetBoolean();
            Assert.Equal(version, body.GetProperty("version").GetString());
            var collaborators = ReadCollaborators(body);
            if (peerName is null && collaborators.Length == 0) return collaborators;
            if (collaborators is not [var collaborator] || collaborator.GetProperty("name").GetString() != peerName)
                continue;
            if (collaborator.TryGetProperty("location", out var actualLocation)
                ? JsonElement.DeepEquals(expectedLocation, actualLocation) : location is null)
                return [collaborator.Clone()];
        }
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

    private static object Location(string type) => type switch
    {
        "docx" => new { anchor = 0, head = 0 },
        "xlsx" => new { sheet = 0, row = 2, column = 3, endRow = 4, endColumn = 5 },
        "pptx" => new { slide = 0 },
        _ => throw new ArgumentOutOfRangeException(nameof(type)),
    };

    private static object InvalidLocation(string type) => type switch
    {
        "docx" => new { anchor = -1, head = 0 },
        "xlsx" => new { sheet = 0, row = 1_048_576, column = 0 },
        "pptx" => new { slide = 0, shape = 0, row = 0 },
        _ => throw new ArgumentOutOfRangeException(nameof(type)),
    };

    private sealed record EditorView(string Version, string PresenceScope, string CsrfToken, bool CanWrite);
}
