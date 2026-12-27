using System.Net;
using System.Net.Http.Json;
using CellBridge.Lists;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
    [Fact]
    public async Task Resource_link_route_uses_authenticated_scope_and_accepts_only_bounded_source_pairs()
    {
        var resolver = new EmptyResolver();
        await using var host = await Host.Create(configure: options =>
        {
            options.Limits = new() { MaxReferenceResolutions = 1 };
            options.ActorResolver = context => context.User.FindFirst("sub") is { } claim
                ? new(claim.Value, "tenant:1") : null;
        }, configureServices: services => services.AddScoped<IListResourceLinkResolver>(_ => resolver));
        var lookup = new ReferenceLookup(host.Engine.Record.Id, Guid.NewGuid());
        var request = new ResolveReferencesRequest([lookup]);
        var path = host.Path + "/resource-links/resolve";
        using var arbitraryId = await host.Client.PostAsJsonAsync(path, new
        {
            lookups = new[] { new { lookup.RecordId, lookup.FieldId, ResourceId = Guid.NewGuid() } }
        });
        Assert.Equal(HttpStatusCode.BadRequest, arbitraryId.StatusCode);
        using var tooMany = await host.Client.PostAsJsonAsync(path, new ResolveReferencesRequest([lookup, lookup]));
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, tooMany.StatusCode);
        using var query = await host.Client.PostAsJsonAsync(path + "?tenantId=foreign", request);
        Assert.Equal(HttpStatusCode.BadRequest, query.StatusCode);
        Assert.Null(host.Engine.LastResourceLinkScope);

        using var response = await host.Client.PostAsJsonAsync(path, request);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.True(response.Headers.CacheControl!.NoStore);
        Assert.Equal(new ListResourceLinkScope(new("issuer:reader", "tenant:1"), host.Engine.Workspace, host.Engine.Definition.Id),
            host.Engine.LastResourceLinkScope);
        Assert.Same(resolver, host.Engine.LastResourceLinkResolver);
        Assert.Equal(new ListResourceLinkResolution(lookup.RecordId, lookup.FieldId, null),
            Assert.Single((await response.Content.ReadFromJsonAsync<ListResourceLinkResolution[]>())!));

        host.Client.DefaultRequestHeaders.Authorization = null;
        using var csrf = await host.Client.PostAsJsonAsync(path, request);
        Assert.Equal(HttpStatusCode.BadRequest, csrf.StatusCode);
        host.Client.DefaultRequestHeaders.Remove("X-Test-Actor");
        using var anonymous = await host.Client.PostAsJsonAsync(path, request);
        Assert.Equal(HttpStatusCode.Unauthorized, anonymous.StatusCode);
    }

    private sealed class EmptyResolver : IListResourceLinkResolver
    {
        public ValueTask<IReadOnlyList<ListResourceLinkLabel>> ResolveAsync(ListResourceLinkScope scope,
            IReadOnlyList<ListResourceLinkTarget> targets, CancellationToken ct = default) =>
            ValueTask.FromResult<IReadOnlyList<ListResourceLinkLabel>>([]);
    }

    private sealed partial class FakeEngine : IListResourceLinks
    {
        public ListResourceLinkScope? LastResourceLinkScope { get; private set; }
        public IListResourceLinkResolver? LastResourceLinkResolver { get; private set; }

        public Task<IReadOnlyList<ListResourceLinkResolution>> ResolveResourceLinksAsync(ListActor actor, Guid workspaceId,
            Guid listId, IReadOnlyList<ReferenceLookup> lookups, IListResourceLinkResolver? resolver, CancellationToken ct = default)
        {
            LastResourceLinkScope = new(actor, workspaceId, listId);
            LastResourceLinkResolver = resolver;
            return Task.FromResult<IReadOnlyList<ListResourceLinkResolution>>(
                lookups.Select(lookup => new ListResourceLinkResolution(lookup.RecordId, lookup.FieldId, null)).ToArray());
        }
    }
}
