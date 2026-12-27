using System.Net;
using System.Text.Json;
using CellBridge.Lists;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
    [Fact]
    public async Task Changes_are_opt_in_and_the_cursor_is_bound_to_the_authenticated_scope()
    {
        await using var disabled = await Host.Create();
        Assert.Equal(HttpStatusCode.NotFound, (await disabled.Client.GetAsync(disabled.Path + "/changes")).StatusCode);
        Assert.Equal(0, disabled.Engine.ChangeReads);
        string? tenant = "tenant";
        await using var host = await Host.Create(o =>
        {
            o.EnableChangeFeed = true;
            o.ActorResolver = c => new(c.User.FindFirst("sub")!.Value, tenant);
        }, pathBase: "/workspace-app");
        var path = host.Path + "/changes";
        using var baseline = await host.Client.GetAsync(path);
        Assert.Equal(HttpStatusCode.OK, baseline.StatusCode);
        Assert.True(baseline.Headers.CacheControl!.NoStore);
        Assert.True(baseline.Headers.CacheControl.Private);
        var body = await baseline.Content.ReadAsStringAsync();
        Assert.DoesNotContain("issuer:reader", body);
        Assert.DoesNotContain("server-only", body);
        Assert.DoesNotContain("position", body);
        var cursor = JsonDocument.Parse(body).RootElement.GetProperty("cursor").GetString();
        var query = "?cursor=" + cursor + "&limit=1";
        using var page = await host.Client.GetAsync(path + query);
        Assert.Equal(HttpStatusCode.OK, page.StatusCode);
        Assert.Equal(1, host.Engine.LastChangeLimit);
        var change = JsonDocument.Parse(await page.Content.ReadAsStringAsync()).RootElement.GetProperty("changes")[0];
        Assert.Equal("record.update", change.GetProperty("kind").GetString());
        Assert.Equal("9007199254740993", change.GetProperty("revision").GetString());
        foreach (var suffix in new[] { "?cursor=", "?cursor=bad", "?cursor=" + cursor + "x", "?limit=0",
            "?limit=101", "?limit=1&limit=1", "?after=0", query + "&cursor=" + cursor })
            await Invalid(path + suffix);
        await Invalid(host.ListsPath + "/" + Guid.NewGuid() + "/changes" + query);
        await Invalid(path.Replace(host.Engine.Workspace.ToString(), Guid.NewGuid().ToString()) + query);
        tenant = null;
        await Invalid(path + query);
        tenant = "tenant";
        host.Client.DefaultRequestHeaders.Remove("X-Test-Actor");
        Assert.Equal(HttpStatusCode.Unauthorized, (await host.Client.GetAsync(path)).StatusCode);
        host.Client.DefaultRequestHeaders.Add("X-Test-Actor", "issuer:someone-else");
        await Invalid(path + query);
        Assert.Equal(2, host.Engine.ChangeReads);
        host.Client.DefaultRequestHeaders.Remove("X-Test-Actor");
        host.Client.DefaultRequestHeaders.Add("X-Test-Actor", "issuer:reader");
        host.Engine.ChangesRevoked = true;
        Assert.Equal(HttpStatusCode.NotFound, (await host.Client.GetAsync(path + query)).StatusCode);
        Assert.Equal(3, host.Engine.ChangeReads);

        async Task Invalid(string target) =>
            Assert.Equal(HttpStatusCode.BadRequest, (await host.Client.GetAsync(target)).StatusCode);
    }

    private sealed partial class FakeEngine : IListChangeFeed
    {
        internal int ChangeReads { get; private set; }
        internal int? LastChangeLimit { get; private set; }
        internal bool ChangesRevoked { get; set; }
        public Task<ListChangePage> ReadListChangesAsync(ListActor actor, Guid workspaceId, Guid listId,
            ListChangeCheckpoint? checkpoint = null, int? limit = null, CancellationToken ct = default)
        {
            ChangeReads++;
            LastChangeLimit = limit;
            if (ChangesRevoked) throw new ListException(ListFailure.Forbidden, "Private access was revoked.");
            var start = new ListChangeCheckpoint(workspaceId, listId, "server-only", 128);
            if (checkpoint is null) return Task.FromResult(new ListChangePage([], start, false, false));
            Assert.Equal(start, checkpoint);
            return Task.FromResult(new ListChangePage(
                [new ListChange("record.update", Record.Id, 9007199254740993, DateTimeOffset.UtcNow)],
                start with { Position = 129 }, false, false));
        }
    }
}
