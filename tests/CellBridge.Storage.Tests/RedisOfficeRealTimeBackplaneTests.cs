using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Aspire.Hosting;
using Aspire.Hosting.ApplicationModel;
using Aspire.Hosting.Testing;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.TestInfrastructure;
using StackExchange.Redis;

namespace CellBridge.Storage.Tests;

public sealed class RedisWakeHintTests
{
    [Fact]
    public void ParsesCanonicalChannelBytesWithoutPerHintAllocations()
    {
        var channel = RedisChannel.Literal("test:room:abcdefabcdefabcd0123456789abcdef:9223372036854775807:meta:wake");
        var prefix = "test:room:"u8;
        var expected = new OfficeRealTimeRoomKey(Guid.Parse("abcdefabcdefabcd0123456789abcdef"), long.MaxValue);
        Assert.True(RedisOfficeRealTimeBackplane.TryParseWakeRoom((byte[]?)channel, prefix, out var actual));
        Assert.Equal(expected, actual);

        var before = GC.GetAllocatedBytesForCurrentThread();
        var accepted = 0;
        for (var index = 0; index < 2048; index++)
            if (RedisOfficeRealTimeBackplane.TryParseWakeRoom((byte[]?)channel, prefix, out var room) && room == expected)
                accepted++;
        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.Equal(2048, accepted);
        Assert.InRange(allocated, 0, 1024);
    }

    [Theory]
    [InlineData("")]
    [InlineData("0")]
    [InlineData("+1")]
    [InlineData("01")]
    [InlineData("-1")]
    [InlineData("1 ")]
    [InlineData("1\0")]
    [InlineData("1:2")]
    [InlineData("9223372036854775808")]
    public void RejectsNoncanonicalOrOutOfRangeGenerations(string generation)
    {
        var channel = Encoding.UTF8.GetBytes($"test:room:abcdefabcdefabcd0123456789abcdef:{generation}:meta:wake");
        Assert.False(RedisOfficeRealTimeBackplane.TryParseWakeRoom(channel, "test:room:"u8, out _));
    }
}

// These test the trusted coordination adapter directly. They do not qualify
// ticket issuance or document authorization; the Kestrel tests exercise those.
public sealed class RedisOfficeRealTimeBackplaneTests(RedisOfficeRealTimeBackplaneTests.SharedBackendFixture backend,
    Xunit.Abstractions.ITestOutputHelper output)
    : IClassFixture<RedisOfficeRealTimeBackplaneTests.SharedBackendFixture>
{
    public sealed class SharedBackendFixture : IAsyncLifetime
    {
        private IDistributedApplicationTestingBuilder? builder;
        private DistributedApplication? application;
        internal string RedisConnection { get; private set; } = null!;

        public async Task InitializeAsync()
        {
            using var timeout = new CancellationTokenSource(TimeSpan.FromMinutes(2));
            builder = await PostgreSqlEnvironment.CreateBuilderAsync(timeout.Token);
            try
            {
                builder.Resources.Clear();
                builder.AddContainer("rtc-coordination", "redis", "7.4-alpine")
                    .WithArgs("--save", "", "--appendonly", "no", "--maxmemory-policy", "noeviction")
                    .WithEndpoint(targetPort: 6379, name: "tcp", scheme: "tcp");
                application = await builder.BuildAsync(timeout.Token);
                await application.StartAsync(timeout.Token);
                await application.ResourceNotifications.WaitForResourceAsync("rtc-coordination", KnownResourceStates.Running, timeout.Token);
                var endpoint = application.GetEndpoint("rtc-coordination", "tcp");
                RedisConnection = $"{endpoint.Host}:{endpoint.Port}";
            }
            catch
            {
                await DisposeAsync();
                throw;
            }
        }

        public async Task DisposeAsync()
        {
            var app = application;
            var appBuilder = builder;
            application = null;
            builder = null;
            try { if (app is not null) await app.DisposeAsync(); }
            finally { if (appBuilder is not null) await appBuilder.DisposeAsync(); }
        }
    }

    [Fact]
    public async Task Cached_mutation_survives_script_flush_without_duplicate_publication()
    {
        await using var f = await Fixture.Start(backend);
        var member = Member(new(Guid.NewGuid(), 1), "writer");
        string epoch = (await f.Broker.ConnectAsync(member, default)).Epoch!;
        var server = f.Database.Multiplexer.GetServer(f.Database.Multiplexer.GetEndPoints()[0]);
        async Task<long> EvalShaCalls()
        {
            var stats = (await server.InfoAsync("commandstats")).Single();
            var value = stats.FirstOrDefault(pair => pair.Key == "cmdstat_evalsha").Value;
            return value is null ? 0 : long.Parse(value.Split(',')[0].Split('=')[1]);
        }
        Task<OfficeRealTimeBackplaneMutationResult> Write(string id) =>
            f.Broker.MutateAsync(member, epoch, id, "presence", ClientKey(member), "presenceUpdated", "{}", default);

        Assert.Equal(1, (await Write("one")).Sequence);
        var calls = await EvalShaCalls();
        Assert.Equal(2, (await Write("two")).Sequence);
        Assert.True(await EvalShaCalls() > calls);
        await server.ScriptFlushAsync();
        Assert.Equal(3, (await Write("three")).Sequence);
        var events = await f.Broker.ReadEventsAsync(member.Room, epoch, 0, 32, 256 * 1024, default);
        Assert.Equal(["one", "two", "three"], events.Events.Select(item => item.EventId));
        Assert.Equal(0, f.Broker.Generation);
    }

    [Fact]
    public async Task Server_publication_uses_current_epoch_and_ordered_log_and_wakes_the_room()
    {
        await using var f = await Fixture.Start(backend);
        var room = new OfficeRealTimeRoomKey(Guid.NewGuid(), 1);
        var member = Member(room, "writer");
        string epoch = (await f.Broker.ConnectAsync(member, default)).Epoch!;
        var arrived = new TaskCompletionSource<OfficeRealTimeRoomKey>(TaskCreationOptions.RunContinuationsAsynchronously);
        f.Broker.RoomChanged += changed => arrived.TrySetResult(changed);
        Assert.Equal(1, (await f.Broker.MutateAsync(member, epoch, "first", "presence", ClientKey(member),
            "presenceUpdated", "{}", default)).Sequence);
        Assert.Equal(room, await arrived.Task.WaitAsync(TimeSpan.FromSeconds(3)));
        arrived = new(TaskCreationOptions.RunContinuationsAsynchronously);

        var file = new OfficeFilePublication(room.ResourceId, room.LifecycleGeneration, uint.MaxValue, ulong.MaxValue,
            Guid.NewGuid());
        var rejected = await f.Broker.MutateAsync(member, epoch, file.Id.ToString("N"), "publication", ClientKey(member),
            "updateNotification", JsonSerializer.Serialize(file), default);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Denied, rejected.Status);
        var published = await f.Broker.PublishServerNotificationAsync(OfficeRealTimeServerNotification.ForFilePublication(file), default);

        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, published.Status);
        Assert.Equal(epoch, published.Epoch);
        Assert.Equal(2, published.Sequence);
        Assert.Equal(room, await arrived.Task.WaitAsync(TimeSpan.FromSeconds(3)));
        var events = await f.Broker.ReadEventsAsync(room, epoch, 0, 32, 256 * 1024, default);
        Assert.Equal(new[] { "presence", "publication" }, events.Events.Select(item => item.Kind));
        var publication = events.Events[1];
        Assert.Equal(file.Id.ToString("N"), publication.EventId);
        Assert.Equal("updateNotification", publication.Method);
        Assert.Null(publication.Sender);
        Assert.Equal(file, JsonSerializer.Deserialize<OfficeFilePublication>(publication.PayloadJson));
        var raw = await f.Database.ListGetByIndexAsync(f.RoomPrefix(room) + ":events", 1);
        using var encoded = JsonDocument.Parse((string)raw!);
        Assert.False(encoded.RootElement.TryGetProperty("sender", out _));
    }

    [Fact]
    public async Task Publication_requires_a_live_member_in_the_matching_lifecycle()
    {
        await using var f = await Fixture.Start(backend);
        var room = new OfficeRealTimeRoomKey(Guid.NewGuid(), long.MaxValue - 1);
        var file = new OfficeFilePublication(room.ResourceId, room.LifecycleGeneration, 2, 3, Guid.NewGuid());
        string prefix = f.RoomPrefix(room);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Missing, (await f.Broker.PublishServerNotificationAsync(
            OfficeRealTimeServerNotification.ForFilePublication(file), default)).Status);
        Assert.False(await f.Database.KeyExistsAsync(prefix + ":meta"));
        Assert.False(await f.Database.KeyExistsAsync(prefix + ":events"));

        var member = Member(room, "reader");
        string epoch = (await f.Broker.ConnectAsync(member, default)).Epoch!;
        var otherLifecycle = file with { LifecycleGeneration = long.MaxValue };
        Assert.Equal(OfficeRealTimeBackplaneStatus.Missing, (await f.Broker.PublishServerNotificationAsync(
            OfficeRealTimeServerNotification.ForFilePublication(otherLifecycle), default)).Status);
        Assert.False(await f.Database.KeyExistsAsync(f.RoomPrefix(new(room.ResourceId, long.MaxValue)) + ":meta"));
        Assert.Equal(1, (await f.Broker.PublishServerNotificationAsync(
            OfficeRealTimeServerNotification.ForFilePublication(file), default)).Sequence);
        var read = await f.Broker.ReadEventsAsync(room, epoch, 0, 32, 256 * 1024, default);
        Assert.Equal(file, JsonSerializer.Deserialize<OfficeFilePublication>(Assert.Single(read.Events).PayloadJson));

        await f.Database.SortedSetAddAsync(prefix + ":expiry", member.ConnectionId, 0);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Missing, (await f.Broker.PublishServerNotificationAsync(
            OfficeRealTimeServerNotification.ForFilePublication(file with { Id = Guid.NewGuid() }), default)).Status);
        Assert.Equal(1, await f.Database.ListLengthAsync(prefix + ":events"));
    }

    [Fact]
    public async Task Heartbeat_refreshes_only_the_matching_connection_and_incarnation()
    {
        await using var f = await Fixture.Start(backend);
        var member = Member(new(Guid.NewGuid(), 1), "writer");
        var peer = Member(member.Room, "peer");
        await f.Broker.ConnectAsync(member, default);
        await f.Broker.ConnectAsync(peer, default);
        var before = Assert.Single((await f.Broker.ObserveMembersAsync(member.Room, [peer.ConnectionId], default)).Members);
        var result = await f.Broker.HeartbeatAsync([member, peer with { ConnectionId = member.ConnectionId }], default);
        Assert.Equal(member.Incarnation, Assert.Single(result.CurrentIncarnations));
        var after = Assert.Single((await f.Broker.ObserveMembersAsync(member.Room, [peer.ConnectionId], default)).Members);
        Assert.Equal(before.LeaseExpiresUnixMilliseconds, after.LeaseExpiresUnixMilliseconds);
    }

    [Fact]
    public async Task Ticket_renewal_preserves_membership_presence_and_watermark_and_fences_stale_updates()
    {
        await using var f = await Fixture.Start(backend);
        var member = Member(new(Guid.NewGuid(), 1), "writer");
        string epoch = (await f.Broker.ConnectAsync(member, default)).Epoch!;
        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok,
            (await f.Broker.MutateAsync(member, epoch, "before-renewal", "presence", ClientKey(member),
                "presenceUpdated", "{}", default)).Status);
        var before = (await f.Broker.ReadSnapshotAsync(member.Room, default)).Snapshot!;
        var renewed = member with { Ticket = member.Ticket with { ExpiresUtc = member.Ticket.ExpiresUtc.AddMinutes(1) } };

        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok,
            (await f.Broker.RenewTicketAsync(member, renewed, default)).Status);
        var after = (await f.Broker.ReadSnapshotAsync(member.Room, default)).Snapshot!;
        Assert.Equal(before.Epoch, after.Epoch);
        Assert.Equal(before.Watermark, after.Watermark);
        Assert.Equal(before.Presence, after.Presence);
        var stored = Assert.Single(after.Members);
        Assert.Equal(member.Incarnation, stored.Incarnation);
        Assert.Equal(member.ConnectionId, stored.ConnectionId);
        Assert.Equal(renewed.Ticket.ExpiresUtc, stored.Ticket.ExpiresUtc);
        Assert.Equal(Assert.Single(before.Members).LeaseExpiresUnixMilliseconds, stored.LeaseExpiresUnixMilliseconds);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Denied,
            (await f.Broker.RenewTicketAsync(member, renewed, default)).Status);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Denied,
            (await f.Broker.RenewTicketAsync(renewed,
                renewed with { Ticket = renewed.Ticket with { ClientId = Guid.NewGuid() } }, default)).Status);

        await f.Broker.RemoveAsync(renewed, ClientKey(renewed), "removed", default);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Missing,
            (await f.Broker.RenewTicketAsync(renewed,
                renewed with { Ticket = renewed.Ticket with { ExpiresUtc = renewed.Ticket.ExpiresUtc.AddMinutes(1) } }, default)).Status);
    }

    [Fact]
    public async Task Event_byte_counts_match_the_stored_unicode_and_escaped_json()
    {
        await using var f = await Fixture.Start(backend);
        var member = Member(new(Guid.NewGuid(), 1), "writer");
        string epoch = (await f.Broker.ConnectAsync(member, default)).Epoch!;
        string[] payloads =
        [
            $$"""{"text":"{{new string('漢', 14_000)}}"}""",
            $$"""{"text":"{{new string('ش', 14_000)}}"}""",
            $$"""{"text":"{{string.Concat(Enumerable.Repeat("😀", 7_000))}}"}""",
            "{\"text\":\"quoted \\\"text\\\" and backslash \\\\ and newline\\n\"}"
        ];
        foreach (int index in Enumerable.Range(0, payloads.Length))
            Assert.Equal(OfficeRealTimeBackplaneStatus.Ok,
                (await f.Broker.MutateAsync(member, epoch, "encoding-" + index, "presence", ClientKey(member),
                    "presenceUpdated", payloads[index], default)).Status);

        var stored = await f.Database.ListRangeAsync(f.RoomPrefix(member.Room) + ":events");
        var read = await f.Broker.ReadEventsAsync(member.Room, epoch, 0, 32, 256 * 1024, default);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, read.Status);
        Assert.Equal(payloads.Length, read.Events.Count);
        for (int index = 0; index < read.Events.Count; index++)
        {
            Assert.Equal(payloads[index], read.Events[index].PayloadJson);
            Assert.Equal(Encoding.UTF8.GetByteCount(stored[index].ToString()), read.Events[index].EncodedBytes);
            Assert.InRange(read.Events[index].EncodedBytes, 1, 80 * 1024);
        }
        Assert.True(System.Text.Json.JsonSerializer.SerializeToUtf8Bytes(read.Events[0]).Length > 80 * 1024);
        Assert.True(read.Events.Sum(item => item.EncodedBytes) < 256 * 1024);
    }

    [Fact]
    public async Task Joining_a_populated_room_returns_the_admission_watermark_without_transferring_presence()
    {
        await using var f = await Fixture.Start(backend);
        var room = new OfficeRealTimeRoomKey(Guid.NewGuid(), 1);
        var members = Enumerable.Range(0, 8).Select(i => Member(room, "member-" + i)).ToArray();
        string payload = $$"""{"text":"{{new string('x', 48 * 1024)}}"}""";
        foreach (var member in members)
        {
            var joined = await f.Broker.ConnectAsync(member, default);
            Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, joined.Status);
            var update = await f.Broker.MutateAsync(member, joined.Epoch!, member.ConnectionId, "presence",
                ClientKey(member), "presenceUpdated", payload, default);
            Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, update.Status);
        }

        var server = f.Database.Multiplexer.GetServer(f.Database.Multiplexer.GetEndPoints()[0]);
        async Task<long> OutputBytes()
        {
            var stats = (await server.InfoAsync("stats")).Single();
            return long.Parse(stats.Single(pair => pair.Key == "total_net_output_bytes").Value);
        }

        // The isolated Redis server also counts the INFO response and connection maintenance.
        long before = await OutputBytes();
        var admitted = await f.Broker.ConnectAsync(Member(room, "joining"), default);
        long transferred = await OutputBytes() - before;
        output.WriteLine($"Redis output during admission including INFO overhead: {transferred} bytes");
        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, admitted.Status);
        Assert.InRange(transferred, 1, 64 * 1024);
        var snapshot = (await f.Broker.ReadSnapshotAsync(room, default)).Snapshot!;
        Assert.Equal(snapshot.Epoch, admitted.Epoch);
        Assert.Equal(members.Length, admitted.Watermark);
        Assert.Equal(snapshot.Watermark, admitted.Watermark);
        Assert.Equal(members.Length, snapshot.Presence.Count);
        Assert.All(snapshot.Presence, entry => Assert.Equal(payload, entry.Payload));
    }

    [Fact]
    public async Task Large_room_admission_and_replacement_fence_stale_cleanup()
    {
        await using var f = await Fixture.Start(backend);
        var room = new OfficeRealTimeRoomKey(Guid.NewGuid(), 1);
        var members = Enumerable.Range(0, 135).Select(i => Member(room, "subject-" + i)).ToArray();
        foreach (var member in members)
            Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, (await f.Broker.ConnectAsync(member, default)).Status);
        var roomHeartbeat = await f.Broker.HeartbeatAsync(members, default);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, roomHeartbeat.Status);
        Assert.True(roomHeartbeat.CurrentIncarnations.SetEquals(members.Select(member => member.Incarnation)));
        var original = members[0];
        var epoch = (await f.Broker.ObserveMembersAsync(room, [original.ConnectionId], default)).Epoch!;
        var presence = await f.Broker.MutateAsync(original, epoch, "presence", "presence", ClientKey(original),
            "presenceUpdated", "{}", default);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, presence.Status);
        var imposter = Member(room, "other") with { Ticket = original.Ticket with { Actor = new(new("other", "other", "other")) } };
        Assert.Equal(OfficeRealTimeBackplaneStatus.Denied, (await f.Broker.ConnectAsync(imposter, default)).Status);
        var replacement = original with { Incarnation = Guid.NewGuid(), ConnectionId = Guid.NewGuid().ToString("N"), HostId = Guid.NewGuid() };
        var admitted = await f.Broker.ConnectAsync(replacement, default);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, admitted.Status);
        Assert.Equal(epoch, admitted.Epoch);
        Assert.Equal(presence.Sequence + 1, admitted.Watermark);
        var snapshot = (await f.Broker.ReadSnapshotAsync(room, default)).Snapshot!;
        Assert.Equal(admitted.Watermark, snapshot.Watermark);
        Assert.Empty(snapshot.Presence);
        Assert.Equal(members.Length, snapshot.Members.Count);
        Assert.DoesNotContain(snapshot.Members, member => member.Incarnation == original.Incarnation);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Missing,
            (await f.Broker.RemoveAsync(original, ClientKey(original), "late-disconnect", default)).Status);
        var heartbeat = await f.Broker.HeartbeatAsync([original, replacement], default);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, heartbeat.Status);
        Assert.DoesNotContain(original.Incarnation, heartbeat.CurrentIncarnations);
        Assert.Contains(replacement.Incarnation, heartbeat.CurrentIncarnations);
    }

    [Fact]
    public async Task Large_room_snapshots_and_expiration_cover_multiple_redis_batches()
    {
        await using var f = await Fixture.Start(backend);
        var room = new OfficeRealTimeRoomKey(Guid.NewGuid(), 1);
        var members = Enumerable.Range(0, 140).Select(i => Member(room, "participant-" + i)).ToArray();
        string? epoch = null;
        foreach (var member in members)
        {
            var admitted = await f.Broker.ConnectAsync(member, default);
            Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, admitted.Status);
            epoch ??= admitted.Epoch;
            Assert.Equal(epoch, admitted.Epoch);
            var written = await f.Broker.MutateAsync(member, epoch!, member.ConnectionId, "presence", ClientKey(member),
                "presenceUpdated", "{}", default);
            Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, written.Status);
        }

        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, (await f.Broker.HeartbeatAsync(members, default)).Status);
        var snapshot = (await f.Broker.ReadSnapshotAsync(room, default)).Snapshot!;
        Assert.Equal(members.Select(member => ClientKey(member)).Order(), snapshot.Presence.Select(entry => entry.ClientKey).Order());

        var expired = members.Take(101).ToArray();
        await f.Database.SortedSetAddAsync(f.RoomPrefix(room) + ":expiry",
            expired.Select(member => new SortedSetEntry(member.ConnectionId, 0)).ToArray());
        Assert.Equal(OfficeRealTimeBackplaneStatus.Busy, (await f.Broker.ReapExpiredAsync(room, default)).Status);
        Assert.Equal(108, await f.Database.HashLengthAsync(f.RoomPrefix(room) + ":members"));
        var live = members.Skip(expired.Length).ToArray();
        var selected = await f.Broker.ObserveMembersAsync(room, [expired[^1].ConnectionId, live[^1].ConnectionId], default);
        Assert.Equal(live[^1].Incarnation, Assert.Single(selected.Members).Incarnation);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Busy, (await f.Broker.ReapExpiredAsync(room, default)).Status);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Busy, (await f.Broker.ReapExpiredAsync(room, default)).Status);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, (await f.Broker.ReapExpiredAsync(room, default)).Status);

        snapshot = (await f.Broker.ReadSnapshotAsync(room, default)).Snapshot!;
        Assert.Equal(live.Select(member => member.Incarnation).Order(), snapshot.Members.Select(member => member.Incarnation).Order());
        Assert.Equal(live.Select(member => ClientKey(member)).Order(), snapshot.Presence.Select(entry => entry.ClientKey).Order());
        Assert.Equal(members.Length + expired.Length, snapshot.Watermark);
    }

    [Fact]
    public async Task Subject_limit_spans_rooms_and_abandoned_memberships_cannot_be_renewed_after_expiry()
    {
        await using var f = await Fixture.Start(backend);
        var members = Enumerable.Range(0, 8).Select(_ => Member(new(Guid.NewGuid(), 1), "same-subject")).ToArray();
        foreach (var member in members)
            Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, (await f.Broker.ConnectAsync(member, default)).Status);
        var ninth = Member(new(Guid.NewGuid(), 1), "same-subject");
        Assert.Equal(OfficeRealTimeBackplaneStatus.Denied, (await f.Broker.ConnectAsync(ninth, default)).Status);

        // No host heartbeat runs in this adapter-only fixture. Simulate abandoned
        // host membership by allowing the real Redis-time lease to expire.
        await Task.Delay(TimeSpan.FromSeconds(11));
        var expired = await f.Broker.HeartbeatAsync([members[0]], default);
        Assert.Empty(expired.CurrentIncarnations);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, (await f.Broker.ConnectAsync(ninth, default)).Status);
    }

    [Fact]
    public async Task Rolling_log_stays_bounded_and_detects_a_lagging_cursor()
    {
        await using var f = await Fixture.Start(backend);
        var member = Member(new(Guid.NewGuid(), 1), "writer");
        var admitted = await f.Broker.ConnectAsync(member, default);
        string epoch = admitted.Epoch!;
        for (int i = 1; i <= 300; i++)
        {
            var result = await f.Broker.MutateAsync(member, epoch, "event-" + i, "notification", ClientKey(member),
                "updateNotification", "{\"channel\":3,\"payload\":\"{}\"}", default);
            Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, result.Status);
            Assert.Equal(i, result.Sequence);
            if (i % 50 == 0)
                Assert.Contains(member.Incarnation, (await f.Broker.HeartbeatAsync([member], default)).CurrentIncarnations);
        }
        var lagging = await f.Broker.ReadEventsAsync(member.Room, epoch, 0, 32, 256 * 1024, default);
        Assert.True(lagging.HasGap);
        var current = await f.Broker.ReadEventsAsync(member.Room, epoch, 299, 32, 256 * 1024, default);
        Assert.False(current.HasGap);
        Assert.Equal(300, Assert.Single(current.Events).Sequence);
        Assert.Equal(256, await f.Database.ListLengthAsync(f.RoomPrefix(member.Room) + ":events"));
        // A full log would need pruning for another valid append. An invalid
        // oversized record must be rejected before that pruning changes the log.
        string prefix = f.RoomPrefix(member.Room);
        var before = await f.Database.ListRangeAsync(prefix + ":events");
        var bytesBefore = await f.Database.HashGetAsync(prefix + ":meta", "bytes");
        var denied = await f.Broker.MutateAsync(member, epoch, "oversized", "notification", ClientKey(member),
            "updateNotification", new string('x', 80 * 1024), default);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Denied, denied.Status);
        Assert.Equal(before, await f.Database.ListRangeAsync(prefix + ":events"));
        Assert.Equal(bytesBefore, await f.Database.HashGetAsync(prefix + ":meta", "bytes"));
        Assert.Equal(300, (long)await f.Database.HashGetAsync(prefix + ":meta", "seq"));
    }

    [Fact]
    public async Task Cleanup_budget_preserves_epoch_and_membership_until_departure_can_be_appended()
    {
        await using var f = await Fixture.Start(backend);
        var member = Member(new(Guid.NewGuid(), 1), "writer");
        string epoch = (await f.Broker.ConnectAsync(member, default)).Epoch!;
        for (int i = 0; i < 40; i++)
            Assert.Equal(OfficeRealTimeBackplaneStatus.Ok,
                (await f.Broker.MutateAsync(member, epoch, "presence-" + i, "presence", ClientKey(member), "presenceUpdated", "{}", default)).Status);
        string prefix = f.RoomPrefix(member.Room);
        // Make the log old without slowing the test by thirty seconds. The keys
        // belong exclusively to this disposable adapter fixture.
        await f.Database.ScriptEvaluateAsync("local n=redis.call('LLEN',KEYS[1]); local bytes=0; for i=0,n-1 do local e=cjson.decode(redis.call('LINDEX',KEYS[1],i)); e.redisTimeMilliseconds=0; local raw=cjson.encode(e); redis.call('LSET',KEYS[1],i,raw); bytes=bytes+#raw end; redis.call('HSET',KEYS[2],'bytes',bytes)", [prefix + ":events", prefix + ":meta"]);
        var first = await f.Broker.RemoveAsync(member, ClientKey(member), "departure", default);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Busy, first.Status);
        Assert.Equal(8, await f.Database.ListLengthAsync(prefix + ":events"));
        Assert.Equal(epoch, (string?)await f.Database.HashGetAsync(prefix + ":meta", "epoch"));
        Assert.Equal(1, await f.Database.HashLengthAsync(prefix + ":members"));
        var second = await f.Broker.RemoveAsync(member, ClientKey(member), "departure", default);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, second.Status);
        var read = await f.Broker.ReadEventsAsync(member.Room, epoch, 40, 32, 256 * 1024, default);
        Assert.False(read.HasGap);
        Assert.Equal("departure", Assert.Single(read.Events).Kind);
    }

    [Fact]
    public async Task Rolling_log_accounts_for_serialized_bytes_before_reaching_the_event_count_limit()
    {
        await using var f = await Fixture.Start(backend);
        var member = Member(new(Guid.NewGuid(), 1), "writer");
        string epoch = (await f.Broker.ConnectAsync(member, default)).Epoch!;
        string payload = "{\"channel\":3,\"payload\":\"" + new string('x', 32 * 1024) + "\"}";
        for (int i = 0; i < 150; i++)
        {
            var result = await f.Broker.MutateAsync(member, epoch, "large-" + i, "notification", ClientKey(member),
                "updateNotification", payload, default);
            Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, result.Status);
            if (i % 25 == 0) await f.Broker.HeartbeatAsync([member], default);
        }
        string prefix = f.RoomPrefix(member.Room);
        var events = await f.Database.ListRangeAsync(prefix + ":events");
        Assert.True(events.Length < 150);
        long actualBytes = events.Sum(value => (long)Encoding.UTF8.GetByteCount(value.ToString()));
        Assert.InRange(actualBytes, 1, 4 * 1024 * 1024);
        Assert.Equal(actualBytes, (long)await f.Database.HashGetAsync(prefix + ":meta", "bytes"));
        Assert.True((await f.Broker.ReadEventsAsync(member.Room, epoch, 0, 32, 256 * 1024, default)).HasGap);
    }

    [Fact]
    public async Task Missing_room_metadata_requires_a_fresh_epoch_and_does_not_adopt_old_members()
    {
        await using var f = await Fixture.Start(backend);
        var member = Member(new(Guid.NewGuid(), 1), "writer");
        string epoch = (await f.Broker.ConnectAsync(member, default)).Epoch!;
        await f.Database.KeyDeleteAsync(f.RoomPrefix(member.Room) + ":meta");
        Assert.Equal(OfficeRealTimeBackplaneStatus.Missing,
            (await f.Broker.HeartbeatAsync([member], default)).Status);
        var replacement = Member(member.Room, "writer");
        Assert.Equal(OfficeRealTimeBackplaneStatus.Reset, (await f.Broker.ConnectAsync(replacement, default)).Status);
        var fresh = await f.Broker.ConnectAsync(replacement, default);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, fresh.Status);
        Assert.NotEqual(epoch, fresh.Epoch);
        Assert.Equal(0, fresh.Watermark);
        var snapshot = (await f.Broker.ReadSnapshotAsync(member.Room, default)).Snapshot!;
        Assert.Equal(fresh.Epoch, snapshot.Epoch);
        Assert.Equal(replacement.Incarnation, Assert.Single(snapshot.Members).Incarnation);
    }

    [Fact]
    public async Task Room_wake_hints_follow_committed_presence_and_departure_events()
    {
        await using var f = await Fixture.Start(backend);
        var room = new OfficeRealTimeRoomKey(Guid.NewGuid(), 1);
        var member = Member(room, "writer");
        var hints = new System.Collections.Concurrent.ConcurrentQueue<OfficeRealTimeRoomKey>();
        var arrived = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        f.Broker.RoomChanged += changed =>
        {
            hints.Enqueue(changed);
            arrived.TrySetResult();
        };

        string epoch = (await f.Broker.ConnectAsync(member, default)).Epoch!;
        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok,
            (await f.Broker.MutateAsync(member, epoch, "wake-presence", "presence", ClientKey(member), "presenceUpdated", "{}", default)).Status);
        await arrived.Task.WaitAsync(TimeSpan.FromSeconds(3));
        Assert.Equal(room, Assert.Single(hints));

        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok,
            (await f.Broker.RemoveAsync(member, ClientKey(member), "wake-departure", default)).Status);
        await EventuallyAsync(() => hints.Count == 2, TimeSpan.FromSeconds(3));
        Assert.All(hints, hint => Assert.Equal(room, hint));
        Assert.Equal(2, f.Broker.WakeHintsReceived);
        Assert.Equal(2L * (Encoding.UTF8.GetByteCount(f.RoomPrefix(room) + ":meta:wake") + 1), f.Broker.WakeHintBytesReceived);
    }

    [Fact]
    public async Task Lease_pruning_emits_advisory_wake_after_it_appends_a_departure()
    {
        await using var f = await Fixture.Start(backend);
        var room = new OfficeRealTimeRoomKey(Guid.NewGuid(), 1);
        var member = Member(room, "writer");
        var arrived = new TaskCompletionSource<OfficeRealTimeRoomKey>(TaskCreationOptions.RunContinuationsAsynchronously);
        f.Broker.RoomChanged += changed => arrived.TrySetResult(changed);
        string epoch = (await f.Broker.ConnectAsync(member, default)).Epoch!;
        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok,
            (await f.Broker.MutateAsync(member, epoch, "presence-before-expiry", "presence", ClientKey(member), "presenceUpdated", "{}", default)).Status);
        await arrived.Task.WaitAsync(TimeSpan.FromSeconds(3));
        arrived = new(TaskCreationOptions.RunContinuationsAsynchronously);
        await f.Database.SortedSetAddAsync(f.RoomPrefix(room) + ":expiry", member.ConnectionId, 0);
        var snapshot = await f.Broker.ReadSnapshotAsync(room, default);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok, snapshot.Status);
        Assert.Equal(room, await arrived.Task.WaitAsync(TimeSpan.FromSeconds(3)));
        var events = await f.Broker.ReadEventsAsync(room, epoch, 1, 32, 256 * 1024, default);
        Assert.Equal("departure", Assert.Single(events.Events).Kind);
    }

    [Fact]
    public async Task Wake_subscription_ignores_other_namespaces_and_noncanonical_channels()
    {
        await using var f = await Fixture.Start(backend);
        var received = new TaskCompletionSource<OfficeRealTimeRoomKey>(TaskCreationOptions.RunContinuationsAsynchronously);
        f.Broker.RoomChanged += room => received.TrySetResult(room);
        var invalidResource = Guid.Parse("abcdefab-cdef-abcd-efab-cdefabcdefab");
        string prefix = f.RoomPrefix(new(invalidResource, 1));
        string uppercase = prefix.Replace(invalidResource.ToString("N"), invalidResource.ToString("N").ToUpperInvariant(), StringComparison.Ordinal);
        await f.Database.PublishAsync(RedisChannel.Literal("cellbridge:rtc:{other}:room:00000000000000000000000000000000:1:meta:wake"), "1");
        await f.Database.PublishAsync(RedisChannel.Literal(prefix + ":meta:wake"), "bad");
        await f.Database.PublishAsync(RedisChannel.Literal(uppercase + ":meta:wake"), "1");
        await f.Database.PublishAsync(RedisChannel.Literal(prefix.Replace(invalidResource.ToString("N"), "not-a-guid", StringComparison.Ordinal) + ":meta:wake"), "1");
        await f.Database.PublishAsync(RedisChannel.Literal(prefix[..^1] + "01:meta:wake"), "1");

        await Task.Delay(250);
        Assert.False(received.Task.IsCompleted);
        var actual = new OfficeRealTimeRoomKey(Guid.NewGuid(), 1);
        var member = Member(actual, "writer");
        string epoch = (await f.Broker.ConnectAsync(member, default)).Epoch!;
        await f.Broker.MutateAsync(member, epoch, "valid-wake", "notification", ClientKey(member), "updateNotification", "{}", default);
        Assert.Equal(actual, await received.Task.WaitAsync(TimeSpan.FromSeconds(3)));
    }

    [Fact]
    public async Task Losing_only_the_pubsub_connection_advances_the_broker_generation()
    {
        await using var f = await Fixture.Start(backend);
        var baseline = f.Broker.Generation;
        await f.Database.ExecuteAsync("CLIENT", "KILL", "TYPE", "pubsub");
        await EventuallyAsync(() => f.Broker.Generation > baseline, TimeSpan.FromSeconds(5));
        // Recovery may be faster than this assertion. The generation change is
        // the fence that makes existing rooms reconnect even after recovery.
        Assert.True(f.Broker.Generation > baseline);
    }

    private static async Task EventuallyAsync(Func<bool> predicate, TimeSpan timeout)
    {
        using var cancellation = new CancellationTokenSource(timeout);
        while (!predicate()) await Task.Delay(25, cancellation.Token);
    }

    private static OfficeRealTimeBackplaneMember Member(OfficeRealTimeRoomKey room, string subject) =>
        new(room, Guid.NewGuid().ToString("N"), Guid.NewGuid(), Guid.NewGuid(),
            new(room.ResourceId, room.LifecycleGeneration, new(new(subject, subject, subject)), Guid.NewGuid(), DateTimeOffset.UtcNow.AddMinutes(20)));
    private static string ClientKey(OfficeRealTimeBackplaneMember member) => member.Ticket.ClientId.ToString("B").ToLowerInvariant();

    private sealed class Fixture(IConnectionMultiplexer connection, RedisOfficeRealTimeBackplane broker,
        string roomNamespace) : IAsyncDisposable
    {
        internal RedisOfficeRealTimeBackplane Broker => broker;
        internal IDatabase Database => connection.GetDatabase();
        internal string RoomPrefix(OfficeRealTimeRoomKey room)
        {
            string tag = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(roomNamespace)))[..24];
            return $"cellbridge:rtc:{{{tag}}}:room:{room.ResourceId:N}:{room.LifecycleGeneration}";
        }

        internal static async Task<Fixture> Start(SharedBackendFixture backend)
        {
            using var timeout = new CancellationTokenSource(TimeSpan.FromMinutes(2));
            IConnectionMultiplexer? connection = null;
            RedisOfficeRealTimeBackplane? broker = null;
            try
            {
                string configuration = backend.RedisConnection;
                connection = await ConnectionMultiplexer.ConnectAsync(configuration + ",allowAdmin=true");
                string roomNamespace = "adapter-tests-" + Guid.NewGuid().ToString("N");
                broker = new(new CellBridgeOptions { OfficeRealTimeRedisConnectionString = configuration, OfficeRealTimeRedisNamespace = roomNamespace });
                return new(connection, broker, roomNamespace);
            }
            catch
            {
                if (broker is not null) await broker.DisposeAsync();
                connection?.Dispose();
                throw;
            }
        }

        public async ValueTask DisposeAsync()
        {
            await broker.DisposeAsync();
            connection.Dispose();
        }
    }
}
