using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.Lists;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
    [Fact]
    public async Task Archive_routes_require_both_versions_and_restore_invalidates_record_cursors()
    {
        await using var host = await Host.Create();
        host.Engine.Definition = host.Engine.Definition with { LifecycleVersion = 1 };
        using var first = await host.Post("/records/query", """{"query":{"limit":1}}""");
        var cursor = (await first.Content.ReadFromJsonAsync<ListQueryResponse>())!.NextCursor;
        var next = JsonSerializer.Serialize(new { query = new { limit = 1 }, cursor });
        const string archive = """{"expectedSchemaVersion":1,"expectedLifecycleVersion":1}""";
        const string restore = """{"expectedSchemaVersion":1,"expectedLifecycleVersion":2}""";

        using var missing = await host.Post("/archive", """{"expectedSchemaVersion":1}""");
        Assert.Equal(HttpStatusCode.BadRequest, missing.StatusCode);
        Assert.Null(host.Engine.LastLifecycleRequest);
        using var rejectedQuery = await host.Post("/archive?unexpected=true", archive);
        Assert.Equal(HttpStatusCode.BadRequest, rejectedQuery.StatusCode);
        Assert.Null(host.Engine.LastLifecycleRequest);

        using var archived = await host.Post("/archive", archive);
        Assert.Equal(HttpStatusCode.OK, archived.StatusCode);
        Assert.True(archived.Headers.CacheControl!.NoStore);
        var summary = (await archived.Content.ReadFromJsonAsync<ArchivedList>())!;
        Assert.Equal((host.Engine.Definition.Id, 1L, 2L), (summary.Id, summary.SchemaVersion, summary.LifecycleVersion));
        Assert.Equal(new ListLifecycleRequest(1, 1), host.Engine.LastLifecycleRequest);
        using var hidden = await host.Post("/records/query", next);
        Assert.Equal(HttpStatusCode.NotFound, hidden.StatusCode);
        using var export = await host.Client.GetAsync(host.Path + "/export.csv");
        Assert.Equal(HttpStatusCode.NotFound, export.StatusCode);

        var page = await host.Client.GetFromJsonAsync<ArchivedListPage>(host.ListsPath + "/archived?pageSize=2&continuation=next");
        Assert.Equal(summary, Assert.Single(page!.Lists));
        Assert.Equal((2, "next"), host.Engine.LastArchivePage);
        foreach (var query in new[] { "pageSize=257", "pageSize=1&pageSize=2", "unexpected=true" })
        {
            using var invalid = await host.Client.GetAsync(host.ListsPath + "/archived?" + query);
            Assert.Equal(HttpStatusCode.BadRequest, invalid.StatusCode);
        }

        using var stale = await host.Post("/restore", archive);
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        using var restored = await host.Post("/restore", restore);
        Assert.Equal(HttpStatusCode.OK, restored.StatusCode);
        using var restoredDefinition = JsonDocument.Parse(await restored.Content.ReadAsStringAsync());
        Assert.Equal(3, restoredDefinition.RootElement.GetProperty("lifecycleVersion").GetInt64());
        using var oldCursor = await host.Post("/records/query", next);
        Assert.Equal(HttpStatusCode.BadRequest, oldCursor.StatusCode);

        host.Engine.QueryWait = _ =>
        {
            host.Engine.Definition = host.Engine.Definition with { LifecycleVersion = 5 };
            return Task.CompletedTask;
        };
        using var concurrent = await host.Post("/records/query", """{"query":{"limit":1}}""");
        Assert.Equal(HttpStatusCode.Conflict, concurrent.StatusCode);
    }

    [Fact]
    public async Task Archive_routes_use_existing_authentication_and_write_protection()
    {
        await using var host = await Host.Create();
        const string request = """{"expectedSchemaVersion":1,"expectedLifecycleVersion":1}""";
        host.Client.DefaultRequestHeaders.Add("Cookie", "session=human");
        foreach (var path in new[] { "/archive", "/restore" })
        {
            using var response = await host.Post(path, request);
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        }
        Assert.Null(host.Engine.LastLifecycleRequest);
        host.Client.DefaultRequestHeaders.Remove("X-Test-Actor");
        using var page = await host.Client.GetAsync(host.ListsPath + "/archived");
        Assert.Equal(HttpStatusCode.Unauthorized, page.StatusCode);
        Assert.Null(host.Engine.LastArchivePage);
    }

    private sealed partial class FakeEngine : IListArchive
    {
        public ArchivedList? ArchiveSummary { get; private set; }
        public ListLifecycleRequest? LastLifecycleRequest { get; private set; }
        public (int PageSize, string? Continuation)? LastArchivePage { get; private set; }

        public Task<ArchivedListPage> GetArchivedListsPageAsync(ListActor actor, Guid workspaceId,
            string? continuation = null, int candidateLimit = 256, CancellationToken ct = default)
        {
            LastArchivePage = (candidateLimit, continuation);
            return Task.FromResult(new ArchivedListPage(ArchiveSummary is { } summary ? [summary] : [], null));
        }

        public Task<ArchivedList> ArchiveListAsync(ListActor actor, Guid workspaceId, Guid listId,
            ListLifecycleRequest request, CancellationToken ct = default)
        {
            ApplyLifecycleRequest(request, archive: true);
            ArchiveSummary = new(listId, Definition.Name, Definition.SchemaVersion, Definition.LifecycleVersion,
                DateTimeOffset.UtcNow);
            return Task.FromResult(ArchiveSummary);
        }

        public Task<ListDefinition> RestoreListAsync(ListActor actor, Guid workspaceId, Guid listId,
            ListLifecycleRequest request, CancellationToken ct = default)
        {
            ApplyLifecycleRequest(request, archive: false);
            ArchiveSummary = null;
            return Task.FromResult(Definition);
        }

        private void ApplyLifecycleRequest(ListLifecycleRequest request, bool archive)
        {
            LastLifecycleRequest = request;
            if (request.ExpectedSchemaVersion != Definition.SchemaVersion ||
                request.ExpectedLifecycleVersion != Definition.LifecycleVersion ||
                archive != (ArchiveSummary is null))
                throw new ListException(ListFailure.Conflict, "The list schema or archive state changed.");
            Definition = Definition with { LifecycleVersion = Definition.LifecycleVersion + 1 };
        }
    }
}
