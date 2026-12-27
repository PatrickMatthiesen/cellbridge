namespace CellBridge.Lists.Tests;

public sealed class CachedBatchAuthorizationTests
{
    private static readonly DateTimeOffset Start = new(2026, 1, 2, 3, 4, 5, TimeSpan.Zero);
    private static readonly TimeSpan WaitLimit = TimeSpan.FromSeconds(10);

    [Fact]
    public async Task Mixed_batch_reuses_hits_and_evaluates_distinct_misses_in_one_call()
    {
        var hot = Request();
        var allowed = hot with { Subject = "other" };
        var denied = hot with { Action = ListAuthorizationAction.Write };
        var wrongDomain = hot with { PolicyDomain = "other" };
        var missingSubject = hot with { Subject = "" };
        var provider = new BatchProvider((requests, _) =>
            ValueTask.FromResult<IReadOnlyList<ListAuthorizationDecision>>(
                requests.Select(request => new ListAuthorizationDecision(request == allowed)).ToArray()));
        var cache = new CachedListAuthorizationProvider(provider, new());
        Assert.True((await cache.AuthorizeAsync(hot)).Allowed);

        var requests = new[] { denied, hot, allowed, denied with { }, wrongDomain, missingSubject, allowed with { } };
        var expected = new[] { false, true, true, false, false, false, true };
        Assert.Equal(expected, (await cache.AuthorizeBatchAsync(requests)).Select(decision => decision.Allowed));
        Assert.Equal(expected, (await cache.AuthorizeBatchAsync(requests)).Select(decision => decision.Allowed));
        Assert.True((await cache.AuthorizeAsync(allowed)).Allowed);
        Assert.False((await cache.AuthorizeAsync(denied)).Allowed);
        Assert.Equal(new[] { denied, allowed }, Assert.Single(provider.Batches));
        Assert.Equal(1, provider.PointCalls);
    }

    [Fact]
    public async Task Batch_larger_than_capacity_reuses_the_hit_and_evaluates_all_misses_together()
    {
        var hot = Request();
        var firstMiss = Request();
        var secondMiss = Request();
        var provider = new BatchProvider();
        var cache = new CachedListAuthorizationProvider(provider, new() { Capacity = 1 });
        Assert.True((await cache.AuthorizeAsync(hot)).Allowed);

        var decisions = await cache.AuthorizeBatchAsync([firstMiss, secondMiss, hot, firstMiss]);
        Assert.All(decisions, decision => Assert.True(decision.Allowed));
        Assert.Equal(new[] { firstMiss, secondMiss }, Assert.Single(provider.Batches));
        Assert.Equal(1, provider.PointCalls);

        await cache.AuthorizeBatchAsync([secondMiss]);
        Assert.Single(provider.Batches);
        await cache.AuthorizeBatchAsync([firstMiss]);
        Assert.Equal(2, provider.Batches.Count);
    }

    [Fact]
    public async Task Batch_keys_distinguish_tenants_workspaces_and_workspace_scope()
    {
        var request = Request();
        var requests = new[]
        {
            request, request with { TenantId = null }, request with { TenantId = "" },
            request with { WorkspaceId = Guid.NewGuid() }, request with { ListId = null }
        };
        var provider = new BatchProvider();
        var cache = new CachedListAuthorizationProvider(provider, new());

        await cache.AuthorizeBatchAsync(requests);

        Assert.Equal(requests, Assert.Single(provider.Batches));
        Assert.Equal(0, provider.PointCalls);
    }

    [Fact]
    public async Task Batch_respects_authority_deadlines_and_rechecks_invalid_metadata()
    {
        var clock = new ManualTimeProvider();
        var shortLived = Request();
        var futureDated = Request();
        var recentDeny = Request();
        var firstBatch = true;
        var provider = new BatchProvider((requests, _) =>
        {
            IReadOnlyList<ListAuthorizationDecision> result = requests.Select(request => !firstBatch
                ? new ListAuthorizationDecision(request == futureDated)
                : request == shortLived ? new(true, Start, Start.AddSeconds(3))
                : request == futureDated ? new(true, Start.AddSeconds(1))
                : new(false)).ToArray();
            firstBatch = false;
            return ValueTask.FromResult(result);
        });
        var cache = new CachedListAuthorizationProvider(provider, new() { DecisionTtl = TimeSpan.FromSeconds(10) }, clock);
        var requests = new[] { shortLived, futureDated, recentDeny };

        Assert.Equal(new[] { true, false, false },
            (await cache.AuthorizeBatchAsync(requests)).Select(decision => decision.Allowed));
        clock.Advance(TimeSpan.FromSeconds(3));
        Assert.Equal(new[] { false, true, false },
            (await cache.AuthorizeBatchAsync(requests)).Select(decision => decision.Allowed));
        Assert.Equal(requests, provider.Batches[0]);
        Assert.Equal(new[] { shortLived, futureDated }, provider.Batches[1]);
        Assert.Equal(2, provider.Batches.Count);
    }

    [Fact]
    public async Task Batch_evaluation_time_consumes_the_local_ttl_for_hits_and_misses()
    {
        var clock = new ManualTimeProvider();
        var firstBatch = true;
        var provider = new BatchProvider((requests, _) =>
        {
            if (firstBatch) clock.Advance(TimeSpan.FromSeconds(10));
            firstBatch = false;
            return AllowAll(requests);
        });
        var cache = new CachedListAuthorizationProvider(provider, new() { DecisionTtl = TimeSpan.FromSeconds(10) }, clock);
        var hot = Request();
        var requests = new[] { Request(), hot, Request() };
        Assert.True((await cache.AuthorizeAsync(hot)).Allowed);

        Assert.All(await cache.AuthorizeBatchAsync(requests), decision => Assert.False(decision.Allowed));
        Assert.All(await cache.AuthorizeBatchAsync(requests), decision => Assert.True(decision.Allowed));
        Assert.Equal(new[] { requests[0], requests[2] }, provider.Batches[0]);
        Assert.Equal(requests, provider.Batches[1]);
        Assert.Equal(2, provider.Batches.Count);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public async Task Invalidation_during_batch_rechecks_only_affected_keys(int retries)
    {
        var hit = Request();
        var miss = Request();
        var unaffected = Request() with { Subject = "another-subject" };
        var started = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var provider = new BatchProvider(async (requests, token) =>
        {
            if (requests.Contains(unaffected))
            {
                started.SetResult();
                await release.Task.WaitAsync(token);
                return requests.Select(_ => new ListAuthorizationDecision(true)).ToArray();
            }
            return requests.Select(_ => new ListAuthorizationDecision(false)).ToArray();
        });
        var cache = new CachedListAuthorizationProvider(provider, new() { MaximumInvalidationRetries = retries });
        Assert.True((await cache.AuthorizeAsync(hit)).Allowed);
        var pending = cache.AuthorizeBatchAsync([hit, miss, unaffected, miss]).AsTask();

        await started.Task.WaitAsync(WaitLimit);
        cache.InvalidateSubject(hit.Subject);
        release.SetResult();

        Assert.Equal(new[] { false, false, true, false },
            (await pending.WaitAsync(WaitLimit)).Select(decision => decision.Allowed));
        Assert.Equal(retries + 1, provider.Batches.Count);
        Assert.Equal(new[] { miss, unaffected }, provider.Batches[0]);
        if (retries > 0) Assert.Equal(new[] { hit, miss }, provider.Batches[1]);
        Assert.Equal(1, provider.PointCalls);
    }

    [Theory]
    [InlineData("null")]
    [InlineData("short")]
    [InlineData("long")]
    [InlineData("null element")]
    [InlineData("exception")]
    public async Task Malformed_batch_fails_closed_without_caching_misses(string failure)
    {
        var hit = Request();
        var first = Request();
        var second = Request();
        var firstBatch = true;
        var provider = new BatchProvider((requests, _) =>
        {
            if (!firstBatch) return AllowAll(requests);
            firstBatch = false;
            IReadOnlyList<ListAuthorizationDecision> result = failure switch
            {
                "null" => null!,
                "short" => [new(true)],
                "long" => [new(true), new(true), new(true)],
                "null element" => [new(true), null!],
                _ => throw new InvalidOperationException()
            };
            return ValueTask.FromResult(result);
        });
        var cache = new CachedListAuthorizationProvider(provider, new());
        Assert.True((await cache.AuthorizeAsync(hit)).Allowed);

        Assert.Equal(new[] { false, true, false, false },
            (await cache.AuthorizeBatchAsync([first, hit, second, first])).Select(decision => decision.Allowed));
        Assert.All(await cache.AuthorizeBatchAsync([first, second]), decision => Assert.True(decision.Allowed));
        Assert.Collection(provider.Batches, requests => Assert.Equal(new[] { first, second }, requests),
            requests => Assert.Equal(new[] { first, second }, requests));
        Assert.Equal(1, provider.PointCalls);
    }

    [Fact]
    public async Task Batch_joins_pending_point_call_while_evaluating_other_misses()
    {
        var shared = Request();
        var other = Request();
        var pointStarted = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var batchStarted = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var provider = new BatchProvider((requests, _) =>
        {
            batchStarted.SetResult();
            return AllowAll(requests);
        }, async (_, token) =>
        {
            pointStarted.SetResult();
            await release.Task.WaitAsync(token);
            return new(false);
        });
        var cache = new CachedListAuthorizationProvider(provider, new() { MaximumInvalidationRetries = 0 });

        var point = cache.AuthorizeAsync(shared).AsTask();
        await pointStarted.Task.WaitAsync(WaitLimit);
        var batch = cache.AuthorizeBatchAsync([shared, other, shared]).AsTask();
        await batchStarted.Task.WaitAsync(WaitLimit);
        release.SetResult();

        Assert.False((await point.WaitAsync(WaitLimit)).Allowed);
        Assert.Equal(new[] { false, true, false },
            (await batch.WaitAsync(WaitLimit)).Select(decision => decision.Allowed));
        Assert.Equal(new[] { other }, Assert.Single(provider.Batches));
        Assert.Equal(1, provider.PointCalls);
    }

    [Fact]
    public async Task Cancelled_batch_passes_the_token_and_releases_a_joined_point_call()
    {
        using var cancellation = new CancellationTokenSource();
        var request = Request();
        var started = new TaskCompletionSource<CancellationToken>(TaskCreationOptions.RunContinuationsAsynchronously);
        var provider = new BatchProvider(async (_, token) =>
        {
            started.SetResult(token);
            await Task.Delay(Timeout.InfiniteTimeSpan, token);
            return [new(false)];
        });
        var cache = new CachedListAuthorizationProvider(provider, new() { MaximumInvalidationRetries = 0 });

        var batch = cache.AuthorizeBatchAsync([request], cancellation.Token).AsTask();
        Assert.Equal(cancellation.Token, await started.Task.WaitAsync(WaitLimit));
        var point = cache.AuthorizeAsync(request).AsTask();
        cancellation.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => batch.WaitAsync(WaitLimit));
        Assert.True((await point.WaitAsync(WaitLimit)).Allowed);
        Assert.Equal(1, provider.PointCalls);
    }

    private static ListAuthorizationRequest Request() =>
        new("domain", "subject", "tenant", Guid.Empty, Guid.NewGuid(), ListAuthorizationAction.Read);

    private static ValueTask<IReadOnlyList<ListAuthorizationDecision>> AllowAll(IReadOnlyList<ListAuthorizationRequest> requests) =>
        ValueTask.FromResult<IReadOnlyList<ListAuthorizationDecision>>(
            Enumerable.Repeat(new ListAuthorizationDecision(true), requests.Count).ToArray());

    private sealed class BatchProvider(
        Func<IReadOnlyList<ListAuthorizationRequest>, CancellationToken, ValueTask<IReadOnlyList<ListAuthorizationDecision>>>? batch = null,
        Func<ListAuthorizationRequest, CancellationToken, ValueTask<ListAuthorizationDecision>>? point = null)
        : IListBatchAuthorizationProvider
    {
        public string PolicyDomain => "domain";
        public List<ListAuthorizationRequest[]> Batches { get; } = [];
        public int PointCalls { get; private set; }

        public ValueTask<ListAuthorizationDecision> AuthorizeAsync(ListAuthorizationRequest request, CancellationToken ct = default)
        {
            PointCalls++;
            return point is null ? ValueTask.FromResult(new ListAuthorizationDecision(true)) : point(request, ct);
        }

        public ValueTask<IReadOnlyList<ListAuthorizationDecision>> AuthorizeBatchAsync(
            IReadOnlyList<ListAuthorizationRequest> requests, CancellationToken ct = default)
        {
            Batches.Add(requests.ToArray());
            return batch is null ? AllowAll(requests) : batch(requests, ct);
        }
    }

    private sealed class ManualTimeProvider : TimeProvider
    {
        private TimeSpan _elapsed;
        public override DateTimeOffset GetUtcNow() => Start + _elapsed;
        public override long GetTimestamp() => _elapsed.Ticks;
        public override long TimestampFrequency => TimeSpan.TicksPerSecond;
        public void Advance(TimeSpan by) => _elapsed += by;
    }
}
