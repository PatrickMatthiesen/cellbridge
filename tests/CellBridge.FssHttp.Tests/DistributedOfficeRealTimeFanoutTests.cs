using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed partial class DistributedOfficeRealTimeSessionTests
{
    [Theory]
    [MemberData(nameof(ExcelRealTimePayloads.InvalidNotifications), MemberType = typeof(ExcelRealTimePayloads))]
    public async Task Distributed_native_envelopes_retain_json_and_identity_limits(int channel, string payload)
    {
        var clients = new FakeClients();
        await using var store = new DistributedOfficeRealTimeSessionStore(new AllowAllAuthorizer(),
            new FakeHubContext(clients), new FakeBackplane());
        var sender = await Connect(store, Guid.NewGuid(), "sender");
        await Connect(store, sender.Ticket.ResourceId, "peer");
        Assert.False(await store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            channel, payload, CancellationToken.None));
        await PollRoom(store, sender.Ticket.ResourceId);
        Assert.Empty(clients.Calls);
    }

    [Theory]
    [MemberData(nameof(ExcelRealTimePayloads.Notifications), MemberType = typeof(ExcelRealTimePayloads))]
    public async Task Native_excel_families_cross_distributed_core_and_classic_connections(int channel, string payload)
    {
        var broker = new FakeBackplane();
        var clients = new FakeClients();
        await using var store = new DistributedOfficeRealTimeSessionStore(new AllowAllAuthorizer(),
            new FakeHubContext(clients), broker);
        Guid resource = Guid.NewGuid();
        var core = await Connect(store, resource, "core");
        await Connect(store, Guid.NewGuid(), "other-document");
        var nativeTicket = new OfficeRealTimeTicket(resource, 1,
            new CellBridgeActor(new SubjectIdentity("native", "native", "Native")),
            Guid.NewGuid(), DateTimeOffset.UtcNow.AddMinutes(2));
        var nativeCalls = new List<(string Method, object?[] Arguments)>();
        var native = new OfficeRealTimeConnection("classic", CancellationToken.None,
            (method, arguments, _) => { nativeCalls.Add((method, arguments)); return Task.CompletedTask; }, () => { });
        Assert.True(await store.ConnectAsync(nativeTicket, native, CancellationToken.None));
        var otherGeneration = nativeTicket with { LifecycleGeneration = 2, ClientId = Guid.NewGuid() };
        var isolatedCalls = new List<string>();
        Assert.True(await store.ConnectAsync(otherGeneration, new OfficeRealTimeConnection("other-generation", CancellationToken.None,
            (method, _, _) => { isolatedCalls.Add(method); return Task.CompletedTask; }, () => { }), CancellationToken.None));

        Assert.True(await store.SendUpdateNotificationAsync(core.Ticket, core.Context.ConnectionId,
            channel, payload, CancellationToken.None));
        await PollRoom(store, resource);
        var nativeDelivery = Assert.Single(nativeCalls);
        Assert.Equal("updateNotification", nativeDelivery.Method);
        Assert.Equal(new object?[] { channel, payload }, nativeDelivery.Arguments);
        Assert.Empty(clients.Calls);
        Assert.Empty(isolatedCalls);
        nativeCalls.Clear();

        Assert.True(await store.SendUpdateNotificationAsync(nativeTicket, native.ConnectionId,
            channel, payload, CancellationToken.None));
        await PollRoom(store, resource);
        var coreDelivery = Assert.Single(clients.Calls);
        Assert.Equal(core.Context.ConnectionId, coreDelivery.ConnectionId);
        Assert.Equal("updateNotification", coreDelivery.Method);
        Assert.Equal(new object?[] { channel, payload }, coreDelivery.Arguments);
        Assert.Empty(nativeCalls);
        Assert.Empty(isolatedCalls);
        clients.Calls.Clear();

        Assert.False(await store.SendUpdateNotificationAsync(nativeTicket, native.ConnectionId,
            channel, ExcelRealTimePayloads.WithProperty(payload, "A", core.Ticket.ClientId), CancellationToken.None));
        Assert.False(await store.SendUpdateNotificationAsync(nativeTicket, native.ConnectionId,
            channel == 3 ? 8 : 3, payload, CancellationToken.None));
        Assert.False(await store.SendUpdateNotificationAsync(nativeTicket, native.ConnectionId,
            4, payload, CancellationToken.None));
        await PollRoom(store, resource);
        Assert.Empty(clients.Calls);
        Assert.Empty(nativeCalls);
    }

    [Theory]
    [InlineData(2)]
    [InlineData(5)]
    public async Task Colocated_recipients_share_fresh_authorization_in_groups_of_at_most_four(int recipientCount)
    {
        var broker = new FakeBackplane();
        var batches = new List<int>();
        var authorizer = new AllowAllAuthorizer
        {
            Batch = checks => { batches.Add(checks.Count); return Task.FromResult(checks.Select(_ => true).ToArray()); }
        };
        var clients = new FakeClients();
        await using var store = new DistributedOfficeRealTimeSessionStore(authorizer, new FakeHubContext(clients), broker);
        Guid resource = Guid.NewGuid();
        var sender = await Connect(store, resource, "writer");
        for (int index = 0; index < recipientCount; index++) await Connect(store, resource, "reader-" + index);
        batches.Clear();
        await broker.MutateAsync(sender.Member, broker.Epoch, "batch", "presence", ClientKey(sender.Ticket.ClientId), "presenceUpdated", "{}", default);

        await PollRoom(store, resource);

        Assert.Equal(recipientCount == 2 ? new[] { 3 } : new[] { 5, 2 }, batches);
        Assert.Equal(recipientCount, clients.Calls.Count);
        Assert.Equal((recipientCount + 3) / 4, broker.Observations);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Distributed_collaboration_save_reports_are_authorized_without_broadcasting(bool enabled)
    {
        var clients = new FakeClients();
        var broker = new FakeBackplane();
        var authorizer = new AllowAllAuthorizer
        {
            Check = (ticket, access) => access != DocumentAccess.Write || ticket.Actor.Identity.Subject == "writer"
        };
        await using var store = new DistributedOfficeRealTimeSessionStore(authorizer,
            new FakeHubContext(clients), broker, options: enabled ? new CellBridgeOptions() :
                new CellBridgeOptions { EnableOfficeCollaboration = false });
        var writer = await Connect(store, Guid.NewGuid(), "writer");
        var reader = await Connect(store, writer.Ticket.ResourceId, "reader");
        const string report = """{"Id":"{1CD3F263-C528-40EB-923A-12E70A96D984}","OnBehalfOfOcs":true}""";
        const string latency = """{"Id":"{1CD3F263-C528-40EB-923A-12E70A96D984}","TD":15}""";

        Assert.Equal(enabled, await store.SendUpdateNotificationAsync(writer.Ticket, writer.Context.ConnectionId, 4, report, default));
        Assert.False(await store.SendUpdateNotificationAsync(reader.Ticket, reader.Context.ConnectionId, 4, report, default));
        Assert.True(await store.SendUpdateNotificationAsync(reader.Ticket, reader.Context.ConnectionId, 4, latency, default));
        Assert.False(reader.Context.Aborted);
        await PollRoom(store, writer.Ticket.ResourceId);
        Assert.Empty(clients.Calls);
        Assert.Equal(0, (await broker.ReadSnapshotAsync(writer.Member.Room, default)).Snapshot!.Watermark);
    }

    [Fact]
    public async Task Large_distributed_room_delivers_to_mixed_members_and_cleans_up_every_revoked_incarnation()
    {
        var broker = new FakeBackplane();
        var firstHost = new FakeClients();
        var secondHost = new FakeClients();
        var revoked = new HashSet<string>();
        var batchSizes = new List<int>();
        bool Allowed(OfficeRealTimeTicket ticket, DocumentAccess access) =>
            !revoked.Contains(ticket.Actor.Identity.Subject) &&
            (access != DocumentAccess.Write || !ticket.Actor.Identity.Subject.StartsWith("reader-", StringComparison.Ordinal));
        var authorizer = new AllowAllAuthorizer
        {
            Check = Allowed,
            Batch = checks =>
            {
                batchSizes.Add(checks.Count);
                return Task.FromResult(checks.Select(check => Allowed(check.Ticket, check.RequiredAccess)).ToArray());
            }
        };
        await using var first = new DistributedOfficeRealTimeSessionStore(authorizer, new FakeHubContext(firstHost), broker);
        await using var second = new DistributedOfficeRealTimeSessionStore(authorizer, new FakeHubContext(secondHost), broker);
        var sender = await Connect(first, Guid.NewGuid(), "writer");
        var peers = new List<Connected>();
        for (int i = 0; i < 134; i++)
            peers.Add(await Connect(first, sender.Ticket.ResourceId, (i % 2 == 0 ? "reader-" : "writer-") + i));
        var remote = await Connect(second, sender.Ticket.ResourceId, "reader-remote");
        const string payload = """{"Version":2,"ClientType":0,"PresenceType":3,"SeqNum":2,"SessionId":"session"}""";
        Assert.True(await first.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId, 8, payload, default));
        await PollRoom(first, sender.Ticket.ResourceId);
        await PollRoom(second, sender.Ticket.ResourceId);
        Assert.Equal(peers.Select(peer => peer.Context.ConnectionId).Order(),
            firstHost.Calls.Select(call => call.ConnectionId).Order());
        Assert.Equal(remote.Context.ConnectionId, Assert.Single(secondHost.Calls).ConnectionId);
        Assert.All(firstHost.Calls.Concat(secondHost.Calls), call =>
            Assert.Equal(new object?[] { 8, payload }, call.Arguments));

        foreach (var peer in peers.Append(remote))
            await broker.MutateAsync(peer.Member, broker.Epoch, peer.Context.ConnectionId, "presence",
                ClientKey(peer.Ticket.ClientId), "presenceUpdated", "{}", default);
        var snapshot = await first.GetCompletePresenceStateAsync(sender.Ticket, sender.Context.ConnectionId, default);
        Assert.Equal(peers.Append(remote).Select(peer => ClientKey(peer.Ticket.ClientId)).Order(), snapshot.Keys.Order());
        Assert.Contains(IOfficeRealTimeAuthorizer.BatchSize + 1, batchSizes);
        Assert.All(batchSizes, size => Assert.InRange(size, 1, IOfficeRealTimeAuthorizer.BatchSize + 1));

        revoked.UnionWith(peers.Select(peer => peer.Ticket.Actor.Identity.Subject));
        snapshot = await first.GetCompletePresenceStateAsync(sender.Ticket, sender.Context.ConnectionId, default);
        Assert.Equal(ClientKey(remote.Ticket.ClientId), Assert.Single(snapshot.Keys));

        var flags = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
        var storeType = typeof(DistributedOfficeRealTimeSessionStore);
        var rooms = (System.Collections.IDictionary)storeType.GetField("_rooms", flags)!.GetValue(first)!;
        await (Task)storeType.GetMethod("AuthorizeRoomAsync", flags)!
            .Invoke(first, [rooms[sender.Member.Room], CancellationToken.None])!;
        Assert.All(peers, peer => Assert.True(peer.Context.Aborted));
        Assert.False(sender.Context.Aborted);
        Assert.False(remote.Context.Aborted);
        var drain = storeType.GetMethod("DrainCleanupAsync", flags)!;
        await (Task)drain.Invoke(first, [CancellationToken.None])!;
        Assert.Equal(peers.Count + 2 - 32, (await broker.ObserveMembersAsync(sender.Member.Room, default)).Members.Count);
        for (int start = 32; start < peers.Count; start += 32)
            await (Task)drain.Invoke(first, [CancellationToken.None])!;
        Assert.Equal(new[] { remote.Member.Incarnation, sender.Member.Incarnation }.Order(),
            (await broker.ObserveMembersAsync(sender.Member.Room, default)).Members.Select(member => member.Incarnation).Order());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Waiting_for_authorization_or_transport_refreshes_membership_before_the_next_group(bool waitForAuthorization)
    {
        var broker = new FakeBackplane();
        var entered = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var resume = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        Task PauseOnce() => entered.TrySetResult() ? resume.Task : Task.CompletedTask;
        var clients = new FakeClients { BeforeSend = waitForAuthorization ? null : PauseOnce };
        var authorizer = new AllowAllAuthorizer
        {
            Batch = async checks =>
            {
                if (waitForAuthorization) await PauseOnce();
                return checks.Select(_ => true).ToArray();
            }
        };
        await using var store = new DistributedOfficeRealTimeSessionStore(authorizer, new FakeHubContext(clients), broker);
        var sender = await Connect(store, Guid.NewGuid(), "writer");
        for (int i = 0; i < 4; i++) await Connect(store, sender.Ticket.ResourceId, "reader-" + i);
        var replaced = await Connect(store, sender.Ticket.ResourceId, "replaced");
        await broker.MutateAsync(sender.Member, broker.Epoch, "batch", "presence", ClientKey(sender.Ticket.ClientId), "presenceUpdated", "{}", default);

        var dispatch = PollRoom(store, sender.Ticket.ResourceId);
        try
        {
            await entered.Task.WaitAsync(TimeSpan.FromSeconds(2));
            await broker.RemoveAsync(replaced.Member, null, "replacement", default);
            await broker.ConnectAsync(replaced.Member with
            {
                HostId = Guid.NewGuid(), ConnectionId = Guid.NewGuid().ToString("N"), Incarnation = Guid.NewGuid()
            }, default);
        }
        finally { resume.TrySetResult(); }
        await dispatch;
        Assert.True(replaced.Context.Aborted);
        Assert.DoesNotContain(clients.Calls, call => call.ConnectionId == replaced.Context.ConnectionId);
        Assert.Equal(4, clients.Calls.Count);
        Assert.Equal(2, broker.Observations);
    }

    [Fact]
    public async Task Denied_recipient_does_not_suppress_authorized_recipient_in_same_batch()
    {
        var broker = new FakeBackplane();
        bool deny = false;
        var authorizer = new AllowAllAuthorizer
        {
            Batch = checks => Task.FromResult(checks.Select(check => !deny || check.Ticket.Actor.Identity.Subject != "denied").ToArray())
        };
        var clients = new FakeClients();
        await using var store = new DistributedOfficeRealTimeSessionStore(authorizer, new FakeHubContext(clients), broker);
        Guid resource = Guid.NewGuid();
        var sender = await Connect(store, resource, "writer");
        var denied = await Connect(store, resource, "denied");
        var allowed = await Connect(store, resource, "allowed");
        deny = true;
        await broker.MutateAsync(sender.Member, broker.Epoch, "deny", "presence", ClientKey(sender.Ticket.ClientId), "presenceUpdated", "{}", default);

        await PollRoom(store, resource);

        Assert.True(denied.Context.Aborted);
        Assert.False(allowed.Context.Aborted);
        Assert.Equal(allowed.Context.ConnectionId, Assert.Single(clients.Calls).ConnectionId);
    }

    [Fact]
    public async Task Every_send_starts_and_times_out_independently_before_ignoring_transport_finishes()
    {
        var broker = new FakeBackplane();
        int starts = 0;
        var bothStarted = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var clients = new FakeClients { BeforeSend = () => { if (Interlocked.Increment(ref starts) == 2) bothStarted.TrySetResult(); return release.Task; } };
        await using var store = new DistributedOfficeRealTimeSessionStore(new AllowAllAuthorizer(), new FakeHubContext(clients), broker);
        Guid resource = Guid.NewGuid();
        var sender = await Connect(store, resource, "writer");
        var first = await Connect(store, resource, "first");
        var second = await Connect(store, resource, "second");
        await broker.MutateAsync(sender.Member, broker.Epoch, "blocked", "presence", ClientKey(sender.Ticket.ClientId), "presenceUpdated", "{}", default);
        var dispatch = PollRoom(store, resource);
        try
        {
            await bothStarted.Task.WaitAsync(TimeSpan.FromSeconds(2));
            await Task.WhenAll(WaitForAbortAsync(first.Context), WaitForAbortAsync(second.Context)).WaitAsync(TimeSpan.FromSeconds(3));
            Assert.False(dispatch.IsCompleted);
        }
        finally { release.TrySetResult(); await dispatch.WaitAsync(TimeSpan.FromSeconds(3)); }
    }
}
