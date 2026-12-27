using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.FssHttp.Tests;

public sealed class DocumentChangesEndpointTests
{
    [Fact]
    public async Task OptInEndpointReturnsOnlyCommittedSummariesAndOpaqueCursor()
    {
        await using var fixture = await Fixture.Start();
        using var anonymous = fixture.Server.CreateClient();
        using var client = TestActor.CreateClient(fixture.Server, "writer");
        var path = Path(fixture.Head.ResourceId);
        using var unauthorized = await anonymous.GetAsync(path);
        Assert.Equal(HttpStatusCode.Unauthorized, unauthorized.StatusCode);

        await fixture.Save("before baseline");
        var baseline = await Read(client, path);
        Assert.Equal(new[] { "changes", "cursor", "hasMore", "resetRequired" }, baseline.EnumerateObject().Select(property => property.Name));
        Assert.Empty(baseline.GetProperty("changes").EnumerateArray());
        Assert.False(baseline.GetProperty("hasMore").GetBoolean());
        Assert.False(baseline.GetProperty("resetRequired").GetBoolean());
        var cursor = baseline.GetProperty("cursor").GetString()!;
        Assert.DoesNotContain("writer", cursor);
        Assert.DoesNotContain(fixture.Head.ResourceId.ToString(), cursor);

        var saved = await fixture.Save("after baseline");
        var page = await Read(client, path + "?limit=1&cursor=" + cursor);
        var change = Assert.Single(page.GetProperty("changes").EnumerateArray());
        Assert.Equal(new[] { "kind", "revision", "createdUtc" }, change.EnumerateObject().Select(property => property.Name));
        Assert.Equal("saved", change.GetProperty("kind").GetString());
        Assert.Equal("3", change.GetProperty("revision").GetString());
        Assert.Equal(saved.Revision.CreatedUtc, change.GetProperty("createdUtc").GetDateTime());
        Assert.EndsWith("Z", change.GetProperty("createdUtc").GetString());
        Assert.False(page.GetProperty("hasMore").GetBoolean());
    }

    [Fact]
    public async Task RevokedReaderGetsSameResponseAsMissingDocument()
    {
        await using var fixture = await Fixture.Start();
        using var client = TestActor.CreateClient(fixture.Server, "reader");
        var path = Path(fixture.Head.ResourceId);
        await fixture.GrantReader();
        var baseline = await Read(client, path);
        var cursor = baseline.GetProperty("cursor").GetString();
        await fixture.Service.RenameDocumentAsync(fixture.Head.ResourceId, "private-name.docx", TestActor.Value);
        var invalidated = await Read(client, path + "?cursor=" + cursor);
        var change = Assert.Single(invalidated.GetProperty("changes").EnumerateArray());
        Assert.Equal("invalidated", change.GetProperty("kind").GetString());
        Assert.Equal(JsonValueKind.Null, change.GetProperty("revision").ValueKind);
        Assert.Equal(JsonValueKind.Null, change.GetProperty("createdUtc").ValueKind);
        Assert.DoesNotContain("private-name", invalidated.GetRawText());

        await TestStorage.SetPermissionsAsync(fixture.Service.Provider, fixture.Head.ResourceId, fixture.Head.Security);
        await fixture.Save("private after revoke");
        using var revoked = await client.GetAsync(path + "?cursor=" + invalidated.GetProperty("cursor").GetString());
        using var missing = await client.GetAsync(Path(Guid.NewGuid()));
        Assert.Equal(HttpStatusCode.NotFound, revoked.StatusCode);
        Assert.Equal(missing.StatusCode, revoked.StatusCode);
        Assert.Equal(await missing.Content.ReadAsStringAsync(), await revoked.Content.ReadAsStringAsync());
        Assert.True(revoked.Headers.CacheControl?.NoStore);
        Assert.True(missing.Headers.CacheControl?.NoStore);
    }

    [Fact]
    public async Task CursorsRejectAnotherActorResourceAudienceAndExpiredPayload()
    {
        await using var fixture = await Fixture.Start();
        using var writer = TestActor.CreateClient(fixture.Server, "writer");
        using var reader = TestActor.CreateClient(fixture.Server, "reader");
        await fixture.GrantReader();
        var other = (await fixture.Service.CreateAsync("/other.docx", MinimalDocx.Create(), TestActor.Value))!;
        var path = Path(fixture.Head.ResourceId);
        var baseline = await Read(writer, path);
        var query = "?cursor=" + baseline.GetProperty("cursor").GetString();
        await AssertBadRequest(reader, path + query);
        await AssertBadRequest(writer, Path(other.ResourceId) + query);
        await AssertBadRequest(writer, "/other-feed" + path + query);
        await AssertBadRequest(writer, path + query + "a");
        await AssertBadRequest(writer, path + "?cursor=");
        await AssertBadRequest(writer, path + "?limit=101");
        await AssertBadRequest(writer, path + "?limit=1&limit=2");

        var serverBaseline = await fixture.Service.ReadDocumentChangesAsync(fixture.Head.ResourceId, TestActor.Value);
        var expired = fixture.Protect(serverBaseline.Checkpoint!, DateTimeOffset.UtcNow.AddMinutes(-1));
        await AssertBadRequest(writer, path + "?cursor=" + expired);
    }

    [Fact]
    public async Task StaleLifecycleAndPrunedHistoryReturnResetWithoutCursor()
    {
        await using var fixture = await Fixture.Start(new() { RetainLatestRevisions = 1 });
        using var client = TestActor.CreateClient(fixture.Server, "writer");
        var path = Path(fixture.Head.ResourceId);
        var baseline = await Read(client, path);
        await fixture.SaveProtocol("remaining after initial");
        await fixture.SaveProtocol("prunes the first unread revision");
        AssertReset(await Read(client, path + "?cursor=" + baseline.GetProperty("cursor").GetString()));

        var current = await fixture.Service.ReadDocumentChangesAsync(fixture.Head.ResourceId, TestActor.Value);
        var stale = current.Checkpoint! with { LifecycleGeneration = current.Checkpoint.LifecycleGeneration + 1 };
        AssertReset(await Read(client, path + "?cursor=" + fixture.Protect(stale, DateTimeOffset.UtcNow.AddMinutes(1))));
    }

    [Fact]
    public async Task MappingIsOptionalAndUsesProtocolSubjectAdmission()
    {
        await using var withoutMapping = await Fixture.Start(map: false);
        using var unmapped = TestActor.CreateClient(withoutMapping.Server, "writer");
        using var missing = await unmapped.GetAsync(Path(withoutMapping.Head.ResourceId));
        Assert.Equal(HttpStatusCode.NotFound, missing.StatusCode);

        await using var fixture = await Fixture.Start();
        using var client = TestActor.CreateClient(fixture.Server, "writer");
        var admission = fixture.Services.GetRequiredService<ProtocolRequestAdmission>();
        using var lease = (await admission.AcquireAsync(TestActor.Value.Identity.Subject)).Lease;
        Assert.NotNull(lease);
        using var throttled = await client.GetAsync(Path(fixture.Head.ResourceId));
        Assert.Equal(HttpStatusCode.TooManyRequests, throttled.StatusCode);
        Assert.Equal(TimeSpan.FromSeconds(1), throttled.Headers.RetryAfter?.Delta);
        Assert.True(throttled.Headers.CacheControl?.NoStore);
    }

    private static void AssertReset(JsonElement page)
    {
        Assert.True(page.GetProperty("resetRequired").GetBoolean());
        Assert.False(page.GetProperty("hasMore").GetBoolean());
        Assert.Equal(JsonValueKind.Null, page.GetProperty("cursor").ValueKind);
        Assert.Empty(page.GetProperty("changes").EnumerateArray());
    }

    private static string Path(Guid id) => $"/api/documents/{id:D}/changes";

    private static async Task<JsonElement> Read(HttpClient client, string path)
    {
        using var response = await client.GetAsync(path);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.True(response.Headers.CacheControl?.NoStore);
        return await response.Content.ReadFromJsonAsync<JsonElement>();
    }

    private static async Task AssertBadRequest(HttpClient client, string path)
    {
        using var response = await client.GetAsync(path);
        Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        Assert.True(response.Headers.CacheControl?.NoStore);
    }

    private sealed class Fixture(WebApplication app, DocumentHead head) : IAsyncDisposable
    {
        public IServiceProvider Services => app.Services;
        public CellBridgeDocumentService Service => Services.GetRequiredService<CellBridgeDocumentService>();
        public TestServer Server => app.GetTestServer();
        public DocumentHead Head => head;

        public static async Task<Fixture> Start(StorageLimits? limits = null, bool map = true)
        {
            var builder = WebApplication.CreateBuilder();
            builder.WebHost.UseTestServer();
            TestActor.Register(builder.Services);
            builder.Services.AddDataProtection().UseEphemeralDataProtectionProvider();
            builder.Services.AddCellBridge(TestStorage.Memory(limits), requireDurability: false, configure: options =>
            {
                options.EnableOfficeRealTime = false;
                options.MaxConcurrentRequestsPerSubject = 1;
                options.MaxQueuedRequestsPerSubject = 0;
            });
            var app = builder.Build();
            app.UseAuthentication();
            app.UseAuthorization();
            if (map)
            {
                app.MapCellBridgeDocumentChanges();
                app.MapGroup("/other-feed").MapCellBridgeDocumentChanges("other-feed");
            }
            var service = app.Services.GetRequiredService<CellBridgeDocumentService>();
            var head = (await service.CreateAsync("/changes.docx", MinimalDocx.Create(), TestActor.Value))!;
            await app.StartAsync();
            return new(app, head);
        }

        public async Task<WholeFileSaveResult> Save(string text)
        {
            var locks = new SharedDocumentLocks(Service);
            Assert.True((await locks.ApplyAsync(head.ResourceId, HostLockOperation.Acquire, "save", TestActor.Value)).Success);
            await using var stream = new MemoryStream(MinimalDocx.Create(text));
            var saved = await Service.SaveWholeFileAsync(head.ResourceId, stream, text, TestActor.Value, "save");
            Assert.True((await locks.ApplyAsync(head.ResourceId, HostLockOperation.Release, "save", TestActor.Value)).Success);
            return saved;
        }

        public Task GrantReader() => TestStorage.SetPermissionsAsync(Service.Provider, head.ResourceId,
            head.Security with { Grants = head.Security.Grants.Add("tests:reader", DocumentAccess.Read) });

        public async Task SaveProtocol(string text)
        {
            var query = new FsshttpbCellRequest { SubRequests = { new(RequestTypes.QueryChanges) { RequestId = 1,
                Data = new QueryChangesSubRequestData { IncludeStorageManifest = true, IncludeCellChanges = true } } } };
            var response = (await Service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, query,
                new Dictionary<string, string>(), TestActor.Value)).Response;
            var index = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(response.SubResponses).Data).StorageIndexExtendedGuid;
            var graph = PartitionGraphSnapshot.Create(response.DataElementPackage!.DataElements, index);
            var save = SyntheticWorkload.Save(graph, MinimalDocx.Create(text), "changed-full", 0, Random.Shared);
            var saved = await Service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, save,
                new Dictionary<string, string>(), TestActor.Value);
            Assert.False(Assert.Single(saved.Response.SubResponses).Status);
        }

        public string Protect(DocumentChangeCheckpoint checkpoint, DateTimeOffset expiration) =>
            DocumentChangesEndpoint.CreateCursorProtector(Services.GetRequiredService<IDataProtectionProvider>(), "documents", "",
                TestActor.Value.Identity.Subject, head.ResourceId).Protect(JsonSerializer.Serialize(checkpoint), expiration);

        public ValueTask DisposeAsync() => app.DisposeAsync();
    }
}
