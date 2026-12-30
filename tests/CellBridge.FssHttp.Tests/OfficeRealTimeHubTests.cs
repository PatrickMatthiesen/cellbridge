using System.Security.Claims;
using System.Net.WebSockets;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Http.Features;
using Microsoft.AspNetCore.SignalR;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OfficeRealTimeHubTests
{
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public async Task Failed_classic_recipient_does_not_disconnect_sender_or_skip_healthy_peers(int failure)
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
        var nativeTicket = new OfficeRealTimeTicket(sender.Ticket.ResourceId, 1,
            new CellBridgeActor(new SubjectIdentity("phone", "phone", "Phone")), Guid.NewGuid(),
            f.Clock.GetUtcNow().AddMinutes(5));
        bool nativeAborted = false;
        Exception fault = failure switch
        {
            0 => new WebSocketException("The recipient socket closed."),
            1 => new IOException("The recipient transport failed."),
            _ => new ObjectDisposedException("recipient socket"),
        };
        var native = new OfficeRealTimeConnection("failed-classic", CancellationToken.None,
            (_, _, _) => Task.FromException(fault), () => nativeAborted = true);
        Assert.True(await f.Store.ConnectAsync(nativeTicket, native, CancellationToken.None));
        Assert.True(await f.Store.UpdatePresenceAsync(nativeTicket, native.ConnectionId, "{}", CancellationToken.None));
        var firstPeer = await f.Connect(sender.Ticket.ResourceId, 1, "first-peer");
        var secondPeer = await f.Connect(sender.Ticket.ResourceId, 1, "second-peer");
        f.Clients.Calls.Clear();
        string payload = $$"""{"A":"{{sender.Ticket.ClientId:B}}","text":"typed"}""";

        Assert.True(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            3, payload, CancellationToken.None));
        Assert.True(nativeAborted);
        Assert.False(sender.Context.Aborted);
        Assert.False(firstPeer.Context.Aborted);
        Assert.False(secondPeer.Context.Aborted);
        foreach (var peer in new[] { firstPeer, secondPeer })
            Assert.Contains(f.Clients.Calls, call => call.ConnectionId == peer.Context.ConnectionId &&
                call.Method == "updateNotification" && (string)call.Arguments[1]! == payload);
        var presence = await f.Store.GetCompletePresenceStateAsync(sender.Ticket,
            sender.Context.ConnectionId, CancellationToken.None);
        Assert.DoesNotContain(ClientKey(nativeTicket.ClientId), presence.Keys);
        Assert.True(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            3, payload, CancellationToken.None));
    }

    [Fact]
    public async Task Revoking_a_room_batches_departures_without_recursive_authorization()
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "writer");
        var peers = new List<Connected>();
        for (int i = 0; i < 31; i++)
        {
            var peer = await f.Connect(sender.Ticket.ResourceId, 1, "peer-" + i);
            peers.Add(peer);
            Assert.True(await f.Store.UpdatePresenceAsync(peer.Ticket, peer.Context.ConnectionId, "{}", default));
        }
        f.Clients.Calls.Clear();
        foreach (var peer in peers) f.Authorizer.DeniedSubjects.Add(peer.Ticket.Actor.Identity.Subject);
        f.Authorizer.BatchSizes.Clear();

        Assert.True(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId, 1, "", default));
        Assert.All(peers, peer => Assert.True(peer.Context.Aborted));
        var departure = Assert.Single(f.Clients.Calls);
        Assert.Equal("presenceUpdated", departure.Method);
        Assert.Equal(31, Assert.IsType<string[]>(departure.Arguments[1]).Distinct().Count());
        Assert.Equal(9, f.Authorizer.BatchSizes.Count);
        Assert.All(f.Authorizer.BatchSizes, size => Assert.InRange(size, 1, 5));
    }

    [Fact]
    public async Task Local_sends_start_four_at_a_time_and_recheck_after_an_async_group()
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "writer");
        for (int i = 0; i < 4; i++) await f.Connect(sender.Ticket.ResourceId, 1, "peer-" + i);
        var last = await f.Connect(sender.Ticket.ResourceId, 1, "last");
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        int started = 0;
        f.Clients.BeforeSend = (_, _, _, _) =>
        {
            Interlocked.Increment(ref started);
            return release.Task;
        };
        var relay = f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId, 1, "", default);
        try
        {
            Assert.Equal(4, Volatile.Read(ref started));
            f.Authorizer.DeniedSubjects.Add("last");
        }
        finally { release.TrySetResult(); }
        Assert.True(await relay);
        Assert.True(last.Context.Aborted);
        Assert.Equal(4, started);
    }

    [Fact]
    public async Task Ignoring_send_cancellation_does_not_hold_the_room_after_timeout()
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "writer");
        var peer = await f.Connect(sender.Ticket.ResourceId, 1, "stalled");
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        f.Clients.BeforeSend = (_, _, _, _) => release.Task;
        try
        {
            Assert.True(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
                1, "", default).WaitAsync(TimeSpan.FromSeconds(3)));
            Assert.True(peer.Context.Aborted);
            Assert.True(await f.Store.UpdatePresenceAsync(sender.Ticket, sender.Context.ConnectionId, "{}", default));
        }
        finally { release.TrySetResult(); }
    }

    [Fact]
    public async Task Timed_out_writes_keep_their_slots_until_the_transport_finishes()
    {
        Fixture f = new();
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var started = 0;
        f.Clients.BeforeSend = (_, _, _, _) =>
        {
            Interlocked.Increment(ref started);
            return release.Task;
        };
        var relays = new List<Task<bool>>();
        try
        {
            for (int room = 0; room < 4; room++)
            {
                var sender = await f.Connect(Guid.NewGuid(), 1, $"sender-{room}");
                for (int i = 0; i < 4; i++) await f.Connect(sender.Ticket.ResourceId, 1, $"reader-{room}-{i}");
                relays.Add(f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId, 1, "", default));
            }
            await Task.WhenAll(relays).WaitAsync(TimeSpan.FromSeconds(3));
            Assert.Equal(16, Volatile.Read(ref started));
            var other = await f.Connect(Guid.NewGuid(), 1, "other");
            await f.Connect(other.Ticket.ResourceId, 1, "healthy");
            var pending = f.Store.SendUpdateNotificationAsync(other.Ticket, other.Context.ConnectionId, 1, "", default);
            Assert.False(pending.IsCompleted);
            Assert.Equal(16, Volatile.Read(ref started));
            release.TrySetResult();
            Assert.True(await pending.WaitAsync(TimeSpan.FromSeconds(2)));
            Assert.Equal(17, Volatile.Read(ref started));
        }
        finally { release.TrySetResult(); }
    }

    [Fact]
    public async Task Canceling_the_sender_does_not_revoke_a_cooperative_recipient()
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "writer");
        var peer = await f.Connect(sender.Ticket.ResourceId, 1, "reader");
        using var cancel = new CancellationTokenSource();
        var started = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        f.Clients.BeforeSend = (_, _, _, token) =>
        {
            started.TrySetResult();
            return Task.Delay(Timeout.InfiniteTimeSpan, token);
        };
        var relay = f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId, 1, "", cancel.Token);
        await started.Task.WaitAsync(TimeSpan.FromSeconds(2));
        cancel.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => relay);
        Assert.False(peer.Context.Aborted);
    }

    [Fact]
    public async Task Idle_expiry_aborts_without_a_new_admission()
    {
        using var store = new OfficeRealTimeSessionStore(new FakeAuthorizer(), null!);
        var aborted = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var ticket = new OfficeRealTimeTicket(Guid.NewGuid(), 1, new(new("idle", "idle", "idle")),
            Guid.NewGuid(), DateTimeOffset.UtcNow.AddMilliseconds(500));
        var connection = new OfficeRealTimeConnection("idle", default, (_, _, _) => Task.CompletedTask,
            () => aborted.TrySetResult());
        Assert.True(await store.ConnectAsync(ticket, connection, default));
        await aborted.Task.WaitAsync(TimeSpan.FromSeconds(3));
    }

    [Fact]
    public async Task Empty_channel_one_signal_reaches_peers_and_retains_write_authorization()
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "phone");
        var peer = await f.Connect(sender.Ticket.ResourceId, 1, "desktop");

        Assert.True(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            1, "", CancellationToken.None));
        var delivery = Assert.Single(f.Clients.Calls);
        Assert.Equal(peer.Context.ConnectionId, delivery.ConnectionId);
        Assert.Equal("updateNotification", delivery.Method);
        Assert.Equal(1, delivery.Arguments[0]);
        Assert.Equal("", delivery.Arguments[1]);

        f.Clients.Calls.Clear();
        Assert.False(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            3, "", CancellationToken.None));
        f.Authorizer.DeniedWriteSubjects.Add("phone");
        Assert.False(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            1, "", CancellationToken.None));
        Assert.Empty(f.Clients.Calls);
    }

    [Fact]
    public async Task Classic_and_core_transports_share_authorized_presence_and_notifications()
    {
        Fixture f = new();
        Guid resource = Guid.NewGuid();
        Guid nativeClientId = Guid.NewGuid();
        string nativeConnectionId = "classic-" + Guid.NewGuid().ToString("N");
        var nativeTicket = new OfficeRealTimeTicket(resource, 1,
            new CellBridgeActor(new SubjectIdentity("native-user", "native-user", "Native")), nativeClientId,
            f.Clock.GetUtcNow().AddMinutes(5));
        var nativeMessages = new List<(string Method, object?[] Arguments)>();
        bool nativeAborted = false;
        var nativeConnection = new OfficeRealTimeConnection(nativeConnectionId, CancellationToken.None,
            (method, arguments, _) => { nativeMessages.Add((method, arguments)); return Task.CompletedTask; },
            () => nativeAborted = true);
        Assert.True(await f.Store.ConnectAsync(nativeTicket, nativeConnection, CancellationToken.None));
        var desktop = await f.Connect(resource, 1, "desktop-user");

        Assert.True(await f.Store.UpdatePresenceAsync(nativeTicket, nativeConnectionId, "{}", CancellationToken.None));
        var desktopPresence = Assert.Single(f.Clients.Calls, call => call.ConnectionId == desktop.Context.ConnectionId);
        Assert.Equal("presenceUpdated", desktopPresence.Method);
        var presence = await f.Store.GetCompletePresenceStateAsync(desktop.Ticket,
            desktop.Context.ConnectionId, CancellationToken.None);
        Assert.Equal("{}", presence[ClientKey(nativeClientId)]);

        f.Clients.Calls.Clear();
        string notification = $$"""{"A":"{{desktop.Ticket.ClientId:D}}","text":"change"}""";
        Assert.True(await f.Store.SendUpdateNotificationAsync(desktop.Ticket, desktop.Context.ConnectionId,
            3, notification, CancellationToken.None));
        var nativeDelivery = Assert.Single(nativeMessages, message => message.Method == "updateNotification");
        Assert.Equal(notification, nativeDelivery.Arguments[1]);

        f.Authorizer.DeniedWriteSubjects.Add("native-user");
        Assert.False(await f.Store.SendUpdateNotificationAsync(nativeTicket, nativeConnectionId,
            3, $$"""{"A":"{{nativeClientId:D}}","text":"denied"}""", CancellationToken.None));
        Assert.True(nativeAborted);
        Assert.DoesNotContain(f.Clients.Calls, call => call.ConnectionId == desktop.Context.ConnectionId &&
            call.Method == "updateNotification");
    }

    [Fact]
    public async Task Delivery_capture_correlates_sender_and_recipient_without_changing_repeated_notifications()
    {
        var directory = Path.Combine(Path.GetTempPath(), "cellbridge-rtc-capture-" + Guid.NewGuid().ToString("N"));
        try
        {
            var captures = new ProtocolCaptureStore(new CellBridgeOptions { CaptureDirectory = directory },
                Microsoft.Extensions.Logging.Abstractions.NullLogger<ProtocolCaptureStore>.Instance);
            Fixture f = new(captures);
            var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
            var peer = await f.Connect(sender.Ticket.ResourceId, 1, "peer");
            const string payload = "{\"etts\":[\"PersistedContentUpdate\"],\"osn\":\"Win32\",\"cr\":\"CC\"}";
            for (int i = 0; i < 2; i++)
                Assert.True(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
                    14, payload, CancellationToken.None));

            Assert.Equal(2, f.Clients.Calls.Count);
            Assert.All(f.Clients.Calls, call => Assert.Equal(peer.Context.ConnectionId, call.ConnectionId));
            var files = Directory.GetFiles(directory, "*.rtc.delivery.json");
            Assert.Equal(2, files.Length);
            var sequences = new List<long>();
            foreach (var file in files)
            {
                using var document = System.Text.Json.JsonDocument.Parse(await File.ReadAllTextAsync(file));
                var root = document.RootElement;
                Assert.Equal(sender.Ticket.ClientId, root.GetProperty("senderClientId").GetGuid());
                Assert.Equal(peer.Ticket.ClientId, root.GetProperty("recipientClientId").GetGuid());
                Assert.Equal(sender.Ticket.ResourceId, root.GetProperty("resourceId").GetGuid());
                Assert.Equal(sender.Context.ConnectionId, root.GetProperty("senderConnectionId").GetString());
                Assert.Equal(peer.Context.ConnectionId, root.GetProperty("recipientConnectionId").GetString());
                Assert.Equal(14, root.GetProperty("channel").GetInt32());
                Assert.Equal(Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(
                    System.Text.Encoding.UTF8.GetBytes(payload))), root.GetProperty("payloadSha256").GetString());
                Assert.False(root.TryGetProperty("payload", out _));
                sequences.Add(root.GetProperty("sequence").GetInt64());
            }
            Assert.Equal(new long[] { 1, 2 }, sequences.Order());
        }
        finally
        {
            if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Unavailable_recipient_is_removed_while_healthy_peers_receive_the_update(bool canceledSend)
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
        var stalled = await f.Connect(sender.Ticket.ResourceId, 1, "stalled");
        var healthy = await f.Connect(sender.Ticket.ResourceId, 1, "healthy");
        Assert.True(await f.Store.UpdatePresenceAsync(stalled.Ticket, stalled.Context.ConnectionId,
            "{}", CancellationToken.None));
        f.Clients.Calls.Clear();
        f.Clients.BeforeSend = (id, _, _, token) => id != stalled.Context.ConnectionId ? Task.CompletedTask
            : canceledSend ? Task.FromException(new OperationCanceledException())
                : Task.Delay(Timeout.InfiniteTimeSpan, token);
        string payload = $$"""{"A":"{{sender.Ticket.ClientId:B}}","text":"typed"}""";

        Assert.True(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            3, payload, CancellationToken.None).WaitAsync(TimeSpan.FromSeconds(4)));

        Assert.True(stalled.Context.Aborted);
        Assert.False(sender.Context.Aborted);
        Assert.False(healthy.Context.Aborted);
        Assert.Contains(f.Clients.Calls, call => call.ConnectionId == healthy.Context.ConnectionId &&
            call.Method == "updateNotification" && (string)call.Arguments[1]! == payload);
        Assert.DoesNotContain(f.Clients.Calls, call => call.ConnectionId == stalled.Context.ConnectionId);
        var presence = await f.Store.GetCompletePresenceStateAsync(healthy.Ticket,
            healthy.Context.ConnectionId, CancellationToken.None);
        Assert.DoesNotContain(ClientKey(stalled.Ticket.ClientId), presence.Keys);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Temporary_overload_preserves_connected_members_and_presence(bool snapshot)
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
        var peer = await f.Connect(sender.Ticket.ResourceId, 1, "peer");
        string payload = $$"""{"A":"{{sender.Ticket.ClientId:B}}"}""";
        Assert.True(await f.Store.UpdatePresenceAsync(sender.Ticket, sender.Context.ConnectionId,
            payload, CancellationToken.None));
        f.Authorizer.BeforeAuthorization = (_, _, _) => throw new OfficeRealTimeBusyException();
        if (snapshot)
            await Assert.ThrowsAsync<OfficeRealTimeBusyException>(() => f.Store.GetCompletePresenceStateAsync(
                peer.Ticket, peer.Context.ConnectionId, CancellationToken.None));
        else
            await Assert.ThrowsAsync<OfficeRealTimeBusyException>(() => f.Store.UpdatePresenceAsync(
                sender.Ticket, sender.Context.ConnectionId, payload, CancellationToken.None));
        Assert.False(sender.Context.Aborted);
        Assert.False(peer.Context.Aborted);
        f.Authorizer.BeforeAuthorization = null;
        var recovered = await f.Store.GetCompletePresenceStateAsync(peer.Ticket,
            peer.Context.ConnectionId, CancellationToken.None);
        Assert.Equal(payload, recovered[ClientKey(sender.Ticket.ClientId)]);
    }

    [Fact]
    public async Task Captured_native_excel_presence_with_empty_cid_uses_lowercase_ticket_key()
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
        var peer = await f.Connect(sender.Ticket.ResourceId, 1, "peer");
        string payload = $$"""
            {"Version":2,"ClientType":0,"PresenceType":0,"SelectedRange":[{"SheetName":"Sheet1","NamedObjectName":null,"FirstColumn":0,"FirstRow":0,"LastColumn":0,"LastRow":0}],"Object":[],"Cid":"","SupportsChat":null,"CollabMode":0,"OcsCapable":true}
            """;

        Assert.True(await f.Store.UpdatePresenceAsync(sender.Ticket, sender.Context.ConnectionId,
            payload, CancellationToken.None));

        var call = Assert.Single(f.Clients.Calls, x => x.ConnectionId == peer.Context.ConnectionId);
        Assert.Equal("presenceUpdated", call.Method);
        var sent = Assert.IsType<Dictionary<string, string>>(call.Arguments[0]);
        Assert.Equal(payload, Assert.Single(sent).Value);
        Assert.Equal(ClientKey(sender.Ticket.ClientId), Assert.Single(sent).Key);
        var snapshot = await f.Store.GetCompletePresenceStateAsync(peer.Ticket,
            peer.Context.ConnectionId, CancellationToken.None);
        Assert.Equal(payload, snapshot[ClientKey(sender.Ticket.ClientId)]);
    }

    [Fact]
    public async Task Native_excel_presence_accepts_a_nonempty_ticket_bound_cid()
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
        string payload = $$"""{"Cid":"{{sender.Ticket.ClientId:B}}"}""";

        Assert.True(await f.Store.UpdatePresenceAsync(sender.Ticket, sender.Context.ConnectionId,
            payload, CancellationToken.None));
    }

    [Fact]
    public async Task Presence_rejects_a_supplied_sender_that_does_not_match_the_ticket()
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
        var peer = await f.Connect(sender.Ticket.ResourceId, 1, "peer");

        foreach (string payload in new[] { "{\"A\":null}", "{\"A\":\"invalid\"}",
            $$"""{"A":"{{peer.Ticket.ClientId:B}}"}""", "{\"clientId\":null}",
            "{\"clientId\":\"invalid\"}", $$"""{"clientId":"{{peer.Ticket.ClientId:B}}"}""" })
            Assert.False(await f.Store.UpdatePresenceAsync(sender.Ticket, sender.Context.ConnectionId,
                payload, CancellationToken.None));

        Assert.False(await f.Store.UpdatePresenceAsync(sender.Ticket, sender.Context.ConnectionId,
            $$"""{"Cid":"{{peer.Ticket.ClientId:B}}"}""", CancellationToken.None));

        Assert.Empty(f.Clients.Calls);
        Assert.Empty(await f.Store.GetCompletePresenceStateAsync(peer.Ticket,
            peer.Context.ConnectionId, CancellationToken.None));
    }

    [Fact]
    public async Task Notification_reaches_authorized_peers_only_in_same_generation()
    {
        Fixture f = new();
        Guid resource = Guid.NewGuid();
        var sender = await f.Connect(resource, 1, "a");
        var peer = await f.Connect(resource, 1, "b");
        var otherGeneration = await f.Connect(resource, 2, "c");
        string payload = $$"""{"A":"{{sender.Ticket.ClientId:B}}","text":"typed"}""";

        Assert.True(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            3, payload, CancellationToken.None));

        Assert.Single(f.Clients.Calls, x => x.ConnectionId == peer.Context.ConnectionId);
        Assert.DoesNotContain(f.Clients.Calls, x => x.ConnectionId == otherGeneration.Context.ConnectionId);
        Assert.DoesNotContain(f.Clients.Calls, x => x.ConnectionId == sender.Context.ConnectionId);
    }

    [Theory]
    [MemberData(nameof(ExcelRealTimePayloads.Notifications), MemberType = typeof(ExcelRealTimePayloads))]
    public async Task Excel_native_families_relay_unchanged_only_to_authorized_document_generation(int channel, string payload)
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
        var peer = await f.Connect(sender.Ticket.ResourceId, 1, "peer");
        await f.Connect(sender.Ticket.ResourceId, 2, "other-generation");
        await f.Connect(Guid.NewGuid(), 1, "other-document");

        Assert.True(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            channel, payload, CancellationToken.None));
        var call = Assert.Single(f.Clients.Calls);
        Assert.Equal(peer.Context.ConnectionId, call.ConnectionId);
        Assert.Equal("updateNotification", call.Method);
        Assert.Equal(channel, call.Arguments[0]);
        Assert.Equal(payload, call.Arguments[1]);
        f.Clients.Calls.Clear();

        Assert.False(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            channel, ExcelRealTimePayloads.WithProperty(payload, "A", peer.Ticket.ClientId), CancellationToken.None));
        Assert.False(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            channel == 3 ? 8 : 3, payload, CancellationToken.None));
        Assert.False(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            4, payload, CancellationToken.None));
        Assert.Empty(f.Clients.Calls);

        f.Authorizer.DeniedWriteSubjects.Add("sender");
        Assert.False(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            channel, payload, CancellationToken.None));
        Assert.Empty(f.Clients.Calls);
    }

    [Theory]
    [MemberData(nameof(ExcelRealTimePayloads.InvalidNotifications), MemberType = typeof(ExcelRealTimePayloads))]
    public async Task Native_excel_envelopes_retain_json_and_identity_limits(int channel, string payload)
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
        await f.Connect(sender.Ticket.ResourceId, 1, "peer");
        Assert.False(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            channel, payload, CancellationToken.None));
        Assert.Empty(f.Clients.Calls);
    }

    [Fact]
    public async Task Collaboration_retains_legacy_sl2_and_rejects_an_unrecognized_envelope()
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
        await f.Connect(sender.Ticket.ResourceId, 1, "peer");
        const string legacy = "{\"SL2\":[]}";
        Assert.True(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            8, legacy, CancellationToken.None));
        Assert.Equal(legacy, Assert.Single(f.Clients.Calls).Arguments[1]);
        f.Clients.Calls.Clear();
        Assert.False(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            8, "{\"Version\":2,\"ClientType\":0,\"PresenceType\":99}", CancellationToken.None));
        Assert.Empty(f.Clients.Calls);
    }

    [Fact]
    public async Task Channel_three_rejects_unbound_or_malformed_excel_payloads()
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
        var peer = await f.Connect(sender.Ticket.ResourceId, 1, "peer");
        string otherId = Guid.NewGuid().ToString("D");
        string validGuid = Guid.NewGuid().ToString("D");
        string[] invalidPayloads =
        [
            $$"""{"A":"{{otherId}}"}""",
            $$"""{"Version":"2","ClientType":0,"PresenceType":2,"GeneratedXluid":"{{validGuid}}","CollabMode":0,"OcsCapable":true}""",
            $$"""{"Version":2,"ClientType":0,"PresenceType":"2","GeneratedXluid":"{{validGuid}}","CollabMode":0,"OcsCapable":true}""",
            $$"""{"Version":1,"ClientType":0,"PresenceType":2,"GeneratedXluid":"{{validGuid}}","CollabMode":0,"OcsCapable":true}""",
            $$"""{"Version":2,"ClientType":1,"PresenceType":2,"GeneratedXluid":"{{validGuid}}","CollabMode":0,"OcsCapable":true}""",
            $$"""{"Version":2,"ClientType":2,"PresenceType":2,"GeneratedXluid":"{{validGuid}}","CollabMode":0,"OcsCapable":true,"A":"{{otherId}}"}""",
            $$"""{"Version":2,"ClientType":0,"PresenceType":2,"GeneratedXluid":"00000000-0000-0000-0000-000000000000","CollabMode":0,"OcsCapable":true}""",
            $$"""{"Version":2,"ClientType":0,"PresenceType":5,"FullSaveId":"{{validGuid}}","clientId":"{{otherId}}"}""",
            $$"""{"Version":2,"ClientType":0,"PresenceType":4,"FullSaveId":"{{validGuid}}"}"""
        ];

        foreach (string payload in invalidPayloads)
            Assert.False(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
                3, payload, CancellationToken.None));

        Assert.Empty(f.Clients.Calls);
        Assert.NotEqual(sender.Ticket.ClientId, peer.Ticket.ClientId);
    }

    [Fact]
    public async Task Rejects_mismatched_sender_and_revoked_sender_or_receiver()
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
        var receiver = await f.Connect(sender.Ticket.ResourceId, 1, "receiver");
        string otherGuid = Guid.NewGuid().ToString("B");

        Assert.False(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            3, $$"""{"A":"{{otherGuid}}"}""", CancellationToken.None));

        f.Authorizer.DeniedSubjects.Add("sender");
        Assert.False(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            3, $$"""{"A":"{{sender.Ticket.ClientId:B}}"}""", CancellationToken.None));
        f.Authorizer.DeniedSubjects.Remove("sender");
        sender = await f.Connect(sender.Ticket.ResourceId, 1, "sender", sender.Ticket.ClientId);

        f.Authorizer.DeniedSubjects.Add("receiver");
        Assert.True(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            3, $$"""{"A":"{{sender.Ticket.ClientId:B}}"}""", CancellationToken.None));
        Assert.DoesNotContain(f.Clients.Calls, x => x.ConnectionId == receiver.Context.ConnectionId);
        Assert.True(receiver.Context.Aborted);
    }

    [Fact]
    public async Task Excel_collaboration_save_reports_require_collaboration_and_write_access_and_stay_local()
    {
        const string report = """{"Id":"{1CD3F263-C528-40EB-923A-12E70A96D984}","OnBehalfOfOcs":true}""";
        foreach (bool enabled in new[] { false, true })
        {
            Fixture f = new(options: enabled ? new CellBridgeOptions() : new CellBridgeOptions { EnableOfficeCollaboration = false });
            using var store = f.Store;
            var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
            await f.Connect(sender.Ticket.ResourceId, 1, "peer");
            Task<bool> Send(string body) => store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
                4, body, CancellationToken.None);
            Assert.Equal(enabled, await Send(report));
            Assert.False(await Send(report.Replace("true", "false")));
            Assert.False(await Send(report.Replace("true", "true,\"TD\":10")));
            Assert.False(await Send(report.Replace("1CD3F263", "invalid")));
            f.Authorizer.DeniedWriteSubjects.Add("sender");
            Assert.False(await Send(report));
            Assert.Empty(f.Clients.Calls);
        }
    }

    [Fact]
    public async Task Native_latency_reports_are_authorized_locally_and_never_relayed()
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
        await f.Connect(sender.Ticket.ResourceId, 1, "peer");
        const string report = "{\"Id\":\"{1CD3F263-C528-40EB-923A-12E70A96D984}\",\"TD\":270}";
        Assert.True(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            4, report, CancellationToken.None));
        Assert.Empty(f.Clients.Calls);
        foreach (var invalid in new[] { "{}", "{\"Id\":\"bad\",\"TD\":1}",
            "{\"Id\":\"{1CD3F263-C528-40EB-923A-12E70A96D984}\",\"TD\":\"270\"}",
            report.Replace("270", "-1"), report.Replace("270", "270,\"serverChangeToken\":1") })
            Assert.False(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
                4, invalid, CancellationToken.None));
        f.Authorizer.DeniedSubjects.Add("sender");
        Assert.False(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            4, report, CancellationToken.None));
        f.Authorizer.DeniedSubjects.Remove("sender");
        await f.Store.DisconnectAsync(sender.Context.ConnectionId, CancellationToken.None);
        Assert.False(await f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            4, report, CancellationToken.None));
    }

    [Fact]
    public async Task Enforces_payload_channel_and_connection_bounds()
    {
        Fixture f = new();
        var first = await f.Connect(Guid.NewGuid(), 1, "same-subject");
        for (int i = 0; i < 7; i++) await f.Connect(first.Ticket.ResourceId, 1, "same-subject");
        var overflow = await f.Connect(first.Ticket.ResourceId, 1, "same-subject", expectSuccess: false);

        Assert.False(overflow.IsConnected);
        Assert.False(await f.Store.SendUpdateNotificationAsync(first.Ticket, first.Context.ConnectionId,
            4, "{}", CancellationToken.None));
        Assert.False(await f.Store.SendUpdateNotificationAsync(first.Ticket, first.Context.ConnectionId,
            3, new string('x', 64 * 1024 + 1), CancellationToken.None));
        Assert.False(await f.Store.UpdatePresenceAsync(first.Ticket, first.Context.ConnectionId,
            "{\"A\":\"bad\",\"A\":\"duplicate\"}", CancellationToken.None));
    }

    [Fact]
    public async Task Large_room_delivers_to_readers_and_writers_and_returns_complete_authorized_presence()
    {
        Fixture f = new();
        using var store = f.Store;
        Guid firstResource = Guid.NewGuid();
        var sender = await f.Connect(firstResource, 1, "writer");
        var peers = new List<Connected>();
        for (int i = 0; i < 133; i++)
        {
            string subject = "peer-" + i;
            if (i % 2 == 0) f.Authorizer.DeniedWriteSubjects.Add(subject);
            peers.Add(await f.Connect(firstResource, 1, subject));
        }
        await f.Connect(Guid.NewGuid(), 1, "other-room");
        foreach (var peer in peers)
            Assert.True(await store.UpdatePresenceAsync(peer.Ticket, peer.Context.ConnectionId, "{}", default));

        f.Authorizer.DeniedSubjects.Add(peers[0].Ticket.Actor.Identity.Subject);
        f.Authorizer.DeniedSubjects.Add(peers[^1].Ticket.Actor.Identity.Subject);
        f.Authorizer.BatchSizes.Clear();
        var snapshot = await store.GetCompletePresenceStateAsync(sender.Ticket, sender.Context.ConnectionId, default);
        var expected = peers.Skip(1).SkipLast(1).ToArray();
        Assert.Equal(expected.Select(peer => ClientKey(peer.Ticket.ClientId)).Order(), snapshot.Keys.Order());
        Assert.Contains(IOfficeRealTimeAuthorizer.BatchSize + 1, f.Authorizer.BatchSizes);
        Assert.All(f.Authorizer.BatchSizes, size => Assert.InRange(size, 1, IOfficeRealTimeAuthorizer.BatchSize + 1));
        Assert.True(peers[0].Context.Aborted);
        Assert.True(peers[^1].Context.Aborted);

        f.Clients.Calls.Clear();
        const string payload = """{"Version":2,"ClientType":0,"PresenceType":3,"SeqNum":1,"SessionId":"session"}""";
        Assert.True(await store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId, 8, payload, default));
        Assert.Equal(expected.Select(peer => peer.Context.ConnectionId).Order(),
            f.Clients.Calls.Select(call => call.ConnectionId).Order());
        Assert.All(f.Clients.Calls, call => Assert.Equal(new object?[] { 8, payload }, call.Arguments));
    }

    [Fact]
    public async Task Split_presence_snapshot_does_not_return_results_across_an_authority_change()
    {
        Fixture f = new();
        using var store = f.Store;
        var requester = await f.Connect(Guid.NewGuid(), 1, "requester");
        for (int index = 0; index <= IOfficeRealTimeAuthorizer.BatchSize; index++)
        {
            var peer = await f.Connect(requester.Ticket.ResourceId, 1, "peer-" + index);
            Assert.True(await store.UpdatePresenceAsync(peer.Ticket, peer.Context.ConnectionId, "{}", default));
        }

        int authorityReads = 0;
        f.Authorizer.SnapshotAuthority = () => ++authorityReads;
        await Assert.ThrowsAsync<OfficeRealTimeBusyException>(() =>
            store.GetCompletePresenceStateAsync(requester.Ticket, requester.Context.ConnectionId, default));
        Assert.Equal(2, authorityReads);
        Assert.False(requester.Context.Aborted);
    }

    [Fact]
    public async Task Reconnect_moves_presence_and_old_disconnect_cannot_remove_it()
    {
        Fixture f = new();
        Guid resource = Guid.NewGuid();
        var owner = await f.Connect(resource, 1, "owner");
        var peer = await f.Connect(resource, 1, "peer");
        string presence = $$"""{"A":"{{owner.Ticket.ClientId:B}}","state":"editing"}""";
        Assert.True(await f.Store.UpdatePresenceAsync(owner.Ticket, owner.Context.ConnectionId, presence, CancellationToken.None));

        var replacement = await f.Connect(resource, 1, "owner", owner.Ticket.ClientId);
        Assert.True(owner.Context.Aborted);
        await f.Store.DisconnectAsync(owner.Context.ConnectionId, CancellationToken.None);
        Dictionary<string, string> snapshot = await f.Store.GetCompletePresenceStateAsync(
            peer.Ticket, peer.Context.ConnectionId, CancellationToken.None);
        Assert.Equal(presence, snapshot[ClientKey(owner.Ticket.ClientId)]);

        await f.Store.DisconnectAsync(replacement.Context.ConnectionId, CancellationToken.None);
        Assert.Contains(f.Clients.Calls, call => call.ConnectionId == peer.Context.ConnectionId &&
            call.Method == "presenceUpdated" && ((string[])call.Arguments[1]!).Contains(ClientKey(owner.Ticket.ClientId)));
    }

    [Fact]
    public async Task Presence_snapshot_rechecks_requester_after_waiting_for_source_authority()
    {
        Fixture f = new();
        var requester = await f.Connect(Guid.NewGuid(), 1, "requester");
        var source = await f.Connect(requester.Ticket.ResourceId, 1, "source");
        Assert.True(await f.Store.UpdatePresenceAsync(source.Ticket, source.Context.ConnectionId,
            $$"""{"A":"{{source.Ticket.ClientId:B}}","state":"editing"}""", CancellationToken.None));
        TaskCompletionSource entered = new(TaskCreationOptions.RunContinuationsAsynchronously);
        TaskCompletionSource release = new(TaskCreationOptions.RunContinuationsAsynchronously);
        f.Authorizer.BeforeAuthorization = async (ticket, owned, cancellationToken) =>
        {
            if (ticket == source.Ticket && owned)
            {
                entered.TrySetResult();
                await release.Task.WaitAsync(cancellationToken);
            }
        };

        var pending = f.Store.GetCompletePresenceStateAsync(requester.Ticket,
            requester.Context.ConnectionId, CancellationToken.None);
        await entered.Task.WaitAsync(TimeSpan.FromSeconds(2));
        f.Authorizer.DeniedSubjects.Add("requester");
        release.SetResult();

        Assert.Empty(await pending);
        Assert.True(requester.Context.Aborted);
    }

    [Fact]
    public async Task Presence_snapshot_excludes_source_disconnected_during_final_requester_check()
    {
        Fixture f = new();
        var requester = await f.Connect(Guid.NewGuid(), 1, "requester");
        var source = await f.Connect(requester.Ticket.ResourceId, 1, "source");
        Assert.True(await f.Store.UpdatePresenceAsync(source.Ticket, source.Context.ConnectionId,
            $$"""{"A":"{{source.Ticket.ClientId:B}}"}""", CancellationToken.None));
        TaskCompletionSource entered = new(TaskCreationOptions.RunContinuationsAsynchronously);
        TaskCompletionSource release = new(TaskCreationOptions.RunContinuationsAsynchronously);
        int requesterChecks = 0;
        f.Authorizer.BeforeAuthorization = async (ticket, owned, cancellationToken) =>
        {
            if (ticket == requester.Ticket && owned && ++requesterChecks == 2)
            {
                entered.TrySetResult();
                await release.Task.WaitAsync(cancellationToken);
            }
        };

        var pending = f.Store.GetCompletePresenceStateAsync(requester.Ticket,
            requester.Context.ConnectionId, CancellationToken.None);
        await entered.Task.WaitAsync(TimeSpan.FromSeconds(2));
        try
        {
            await f.Store.DisconnectAsync(source.Context.ConnectionId, new CancellationToken(canceled: true));
        }
        finally { release.SetResult(); }

        Assert.Empty(await pending);
        Assert.False(requester.Context.Aborted);
    }

    [Fact]
    public async Task Presence_snapshot_rechecks_common_authority_after_awaited_departure_delivery()
    {
        Fixture f = new();
        var requester = await f.Connect(Guid.NewGuid(), 1, "requester");
        var allowedSource = await f.Connect(requester.Ticket.ResourceId, 1, "allowed");
        var deniedSource = await f.Connect(requester.Ticket.ResourceId, 1, "denied");
        foreach (var source in new[] { allowedSource, deniedSource })
            Assert.True(await f.Store.UpdatePresenceAsync(source.Ticket, source.Context.ConnectionId,
                $$"""{"A":"{{source.Ticket.ClientId:B}}","state":"editing"}""", CancellationToken.None));
        f.Authorizer.DeniedSubjects.Add("denied");
        TaskCompletionSource entered = new(TaskCreationOptions.RunContinuationsAsynchronously);
        TaskCompletionSource release = new(TaskCreationOptions.RunContinuationsAsynchronously);
        f.Clients.BeforeSend = async (connectionId, method, arguments, cancellationToken) =>
        {
            if (connectionId == requester.Context.ConnectionId && method == "presenceUpdated" &&
                ((string[])arguments[1]!).Contains(ClientKey(deniedSource.Ticket.ClientId)))
            {
                // The requester has passed departure-recipient authorization before this wait.
                entered.TrySetResult();
                await release.Task.WaitAsync(cancellationToken);
            }
        };

        var pending = f.Store.GetCompletePresenceStateAsync(requester.Ticket,
            requester.Context.ConnectionId, CancellationToken.None);
        await entered.Task.WaitAsync(TimeSpan.FromSeconds(2));
        f.Authorizer.DeniedSubjects.Add("requester");
        release.SetResult();

        Assert.Empty(await pending);
        Assert.True(requester.Context.Aborted);
        Assert.True(deniedSource.Context.Aborted);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Delivery_rechecks_sender_write_access_and_expiry_after_recipient_authority_wait(bool expire)
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
        var peer = await f.Connect(sender.Ticket.ResourceId, 1, "peer", lifetime: TimeSpan.FromMinutes(30));
        TaskCompletionSource entered = new(TaskCreationOptions.RunContinuationsAsynchronously);
        TaskCompletionSource release = new(TaskCreationOptions.RunContinuationsAsynchronously);
        f.Authorizer.BeforeAuthorization = async (ticket, owned, cancellationToken) =>
        {
            if (ticket == peer.Ticket && !owned)
            {
                entered.TrySetResult();
                await release.Task.WaitAsync(cancellationToken);
            }
        };

        var pending = f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            3, $$"""{"A":"{{sender.Ticket.ClientId:B}}","text":"typed"}""", CancellationToken.None);
        await entered.Task.WaitAsync(TimeSpan.FromSeconds(2));
        if (expire) f.Clock.Advance(TimeSpan.FromMinutes(6));
        else f.Authorizer.DeniedWriteSubjects.Add("sender");
        release.SetResult();

        Assert.False(await pending);
        Assert.True(sender.Context.Aborted);
        Assert.DoesNotContain(f.Clients.Calls, call => call.Method == "updateNotification");
    }

    [Fact]
    public async Task Delivery_rejects_recipient_revoked_while_final_sender_check_waits()
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
        var peer = await f.Connect(sender.Ticket.ResourceId, 1, "peer");
        TaskCompletionSource entered = new(TaskCreationOptions.RunContinuationsAsynchronously);
        TaskCompletionSource release = new(TaskCreationOptions.RunContinuationsAsynchronously);
        int senderChecks = 0;
        f.Authorizer.BeforeAuthorization = async (ticket, owned, cancellationToken) =>
        {
            if (ticket == sender.Ticket && owned && ++senderChecks == 3)
            {
                entered.TrySetResult();
                await release.Task.WaitAsync(cancellationToken);
            }
        };

        var pending = f.Store.SendUpdateNotificationAsync(sender.Ticket, sender.Context.ConnectionId,
            3, $$"""{"A":"{{sender.Ticket.ClientId:B}}","text":"typed"}""", CancellationToken.None);
        await entered.Task.WaitAsync(TimeSpan.FromSeconds(2));
        f.Authorizer.DeniedSubjects.Add("peer");
        release.SetResult();

        Assert.True(await pending);
        Assert.True(peer.Context.Aborted);
        Assert.DoesNotContain(f.Clients.Calls, call => call.Method == "updateNotification");
    }

    [Fact]
    public async Task Canceled_disconnect_removes_state_while_delivery_holds_room_gate()
    {
        Fixture f = new();
        var sender = await f.Connect(Guid.NewGuid(), 1, "sender");
        var peer = await f.Connect(sender.Ticket.ResourceId, 1, "peer");
        for (int i = 0; i < 7; i++) await f.Connect(Guid.NewGuid(), 1, "sender");
        TaskCompletionSource entered = new(TaskCreationOptions.RunContinuationsAsynchronously);
        TaskCompletionSource release = new(TaskCreationOptions.RunContinuationsAsynchronously);
        f.Authorizer.BeforeAuthorization = async (ticket, owned, cancellationToken) =>
        {
            if (ticket == peer.Ticket && !owned)
            {
                entered.TrySetResult();
                await release.Task.WaitAsync(cancellationToken);
            }
        };

        var pending = f.Store.UpdatePresenceAsync(sender.Ticket, sender.Context.ConnectionId,
            $$"""{"A":"{{sender.Ticket.ClientId:B}}"}""", CancellationToken.None);
        await entered.Task.WaitAsync(TimeSpan.FromSeconds(2));
        Connected replacement;
        try
        {
            await f.Store.DisconnectAsync(sender.Context.ConnectionId, new CancellationToken(canceled: true));
            replacement = await f.Connect(Guid.NewGuid(), 1, "sender", expectSuccess: false);
        }
        finally
        {
            release.SetResult();
            await pending;
        }

        Assert.True(replacement.IsConnected);
        Assert.Empty(await f.Store.GetCompletePresenceStateAsync(peer.Ticket, peer.Context.ConnectionId,
            CancellationToken.None));
        Assert.DoesNotContain(f.Clients.Calls, call => call.Method == "presenceUpdated");
    }

    [Theory]
    [InlineData(8)]
    [InlineData(128)]
    [InlineData(135)]
    public async Task Admission_reclaims_expired_memberships(int count)
    {
        Fixture f = new();
        Guid resource = Guid.NewGuid();
        List<Connected> expired = [];
        for (int i = 0; i < count; i++)
            expired.Add(await f.Connect(count == 128 ? Guid.NewGuid() : resource, 1,
                count == 8 ? "owner" : "owner-" + i));
        var source = expired[0];
        Assert.True(await f.Store.UpdatePresenceAsync(source.Ticket, source.Context.ConnectionId,
            $$"""{"A":"{{source.Ticket.ClientId:B}}"}""", CancellationToken.None));

        f.Clock.Advance(TimeSpan.FromMinutes(6));
        var fresh = await f.Connect(count == 128 ? Guid.NewGuid() : resource, 1,
            count == 8 ? "owner" : "fresh", expectSuccess: false);

        Assert.True(fresh.IsConnected);
        Assert.All(expired, connection => Assert.True(connection.Context.Aborted));
        Assert.Empty(await f.Store.GetCompletePresenceStateAsync(fresh.Ticket, fresh.Context.ConnectionId,
            CancellationToken.None));
    }

    [Fact]
    public async Task Concurrent_expiration_sends_every_departure_in_bounded_batches()
    {
        Fixture f = new();
        using var store = f.Store;
        var resource = Guid.NewGuid();
        var survivor = await f.Connect(resource, 1, "survivor", lifetime: TimeSpan.FromMinutes(30));
        var expired = new List<Connected>();
        for (int i = 0; i < 70; i++)
        {
            var peer = await f.Connect(resource, 1, "peer-" + i);
            expired.Add(peer);
            Assert.True(await store.UpdatePresenceAsync(peer.Ticket, peer.Context.ConnectionId, "{}", default));
        }
        f.Clients.Calls.Clear();
        f.Clock.Advance(TimeSpan.FromMinutes(6));

        await f.Connect(resource, 1, "new");

        Assert.All(expired, peer => Assert.True(peer.Context.Aborted));
        Assert.All(f.Clients.Calls, call =>
        {
            Assert.Equal(survivor.Context.ConnectionId, call.ConnectionId);
            Assert.Equal("presenceUpdated", call.Method);
            Assert.InRange(Assert.IsType<string[]>(call.Arguments[1]).Length, 1, IOfficeRealTimeAuthorizer.BatchSize);
        });
        Assert.Equal(expired.Select(peer => ClientKey(peer.Ticket.ClientId)).Order(),
            f.Clients.Calls.SelectMany(call => Assert.IsType<string[]>(call.Arguments[1])).Order());
    }

    private sealed class Fixture
    {
        internal FakeAuthorizer Authorizer { get; } = new();
        internal FakeClients Clients { get; } = new();
        internal ManualClock Clock { get; } = new();
        internal OfficeRealTimeSessionStore Store { get; }

        internal Fixture(ProtocolCaptureStore? captures = null, CellBridgeOptions? options = null) =>
            Store = new(Authorizer, new FakeHubContext(Clients), Clock, captures, options: options);

        internal async Task<Connected> Connect(Guid resource, long generation, string subject,
            Guid? clientId = null, bool expectSuccess = true, TimeSpan? lifetime = null)
        {
            OfficeRealTimeTicket ticket = new(resource, generation,
                new CellBridgeActor(new SubjectIdentity(subject, subject, subject)), clientId ?? Guid.NewGuid(),
                Clock.GetUtcNow().Add(lifetime ?? TimeSpan.FromMinutes(5)));
            FakeHubCallerContext context = new(Guid.NewGuid().ToString("N"));
            bool connected = await Store.ConnectAsync(ticket, context, CancellationToken.None);
            if (expectSuccess) Assert.True(connected);
            return new(ticket, context, connected);
        }
    }

    private sealed record Connected(OfficeRealTimeTicket Ticket, FakeHubCallerContext Context, bool IsConnected);

    private sealed class FakeAuthorizer : IOfficeRealTimeAuthorizer
    {
        internal List<int> BatchSizes { get; } = [];
        internal HashSet<string> DeniedSubjects { get; } = new(StringComparer.Ordinal);
        internal HashSet<string> DeniedWriteSubjects { get; } = new(StringComparer.Ordinal);
        internal Func<OfficeRealTimeTicket, bool, CancellationToken, Task>? BeforeAuthorization { get; set; }
        internal Func<long>? SnapshotAuthority { get; set; }
        public async ValueTask<bool> AuthorizeAsync(OfficeRealTimeTicket ticket, DocumentAccess requiredAccess,
            bool requireOwnedClient, CancellationToken cancellationToken)
        {
            if (BeforeAuthorization is { } before) await before(ticket, requireOwnedClient, cancellationToken);
            return Allowed(ticket, requiredAccess);
        }

        public async ValueTask<bool[]> AuthorizeTogetherAsync(IReadOnlyList<OfficeRealTimeTicketCheck> checks,
            CancellationToken cancellationToken, Func<CancellationToken, ValueTask>? beforeConfirmation = null)
        {
            BatchSizes.Add(checks.Count);
            if (BeforeAuthorization is { } before)
                foreach (var check in checks) await before(check.Ticket, check.RequireOwnedClient, cancellationToken);
            // Model one permission snapshot acquired after all asynchronous admission work.
            return checks.Select(check => Allowed(check.Ticket, check.RequiredAccess)).ToArray();
        }

        public ValueTask<(bool Allowed, long StateVersion, long AuthorityGeneration)> ReadSnapshotAuthorityAsync(
            OfficeRealTimeTicket requester, CancellationToken cancellationToken) =>
            ValueTask.FromResult((Allowed(requester, DocumentAccess.Read), SnapshotAuthority?.Invoke() ?? 0, 0L));

        private bool Allowed(OfficeRealTimeTicket ticket, DocumentAccess requiredAccess) =>
            !DeniedSubjects.Contains(ticket.Actor.Identity.Subject) &&
            (requiredAccess != DocumentAccess.Write || !DeniedWriteSubjects.Contains(ticket.Actor.Identity.Subject));
    }

    private sealed class ManualClock : TimeProvider
    {
        private DateTimeOffset now = DateTimeOffset.Parse("2026-10-30T12:00:00Z");
        public override DateTimeOffset GetUtcNow() => now;
        public override long TimestampFrequency => TimeSpan.TicksPerSecond;
        public override long GetTimestamp() => now.Ticks;
        internal void Advance(TimeSpan elapsed) => now += elapsed;
    }

    private sealed class FakeHubContext(FakeClients clients) : IHubContext<OfficeRealTimeHub>
    {
        public IHubClients Clients => clients;
        public IGroupManager Groups { get; } = new FakeGroupManager();
    }

    private sealed class FakeClients : IHubClients
    {
        private readonly Dictionary<string, FakeClientProxy> _proxies = new(StringComparer.Ordinal);
        internal List<SentCall> Calls { get; } = [];
        internal Func<string, string, object?[], CancellationToken, Task>? BeforeSend { get; set; }
        public IClientProxy Client(string connectionId) => Proxy(connectionId);
        public IClientProxy Clients(IReadOnlyList<string> connectionIds) => Proxy("many:" + string.Join(',', connectionIds));
        public IClientProxy Group(string groupName) => Proxy("group:" + groupName);
        public IClientProxy GroupExcept(string groupName, IReadOnlyList<string> excludedConnectionIds) => Proxy("group-except:" + groupName);
        public IClientProxy Groups(IReadOnlyList<string> groupNames) => Proxy("groups:" + string.Join(',', groupNames));
        public IClientProxy User(string userId) => Proxy("user:" + userId);
        public IClientProxy Users(IReadOnlyList<string> userIds) => Proxy("users:" + string.Join(',', userIds));
        public IClientProxy All => Proxy("all");
        public IClientProxy AllExcept(IReadOnlyList<string> excludedConnectionIds) => Proxy("all-except");
        private FakeClientProxy Proxy(string id) => _proxies.TryGetValue(id, out FakeClientProxy? proxy)
            ? proxy : _proxies[id] = new FakeClientProxy(id, this);
    }

    private sealed class FakeClientProxy(string connectionId, FakeClients clients) : IClientProxy
    {
        public async Task SendCoreAsync(string method, object?[] args, CancellationToken cancellationToken = default)
        {
            if (clients.BeforeSend is { } before) await before(connectionId, method, args, cancellationToken);
            lock (clients.Calls) clients.Calls.Add(new(connectionId, method, args));
        }
    }

    private sealed record SentCall(string ConnectionId, string Method, object?[] Arguments);

    private sealed class FakeGroupManager : IGroupManager
    {
        public Task AddToGroupAsync(string connectionId, string groupName, CancellationToken cancellationToken = default) => Task.CompletedTask;
        public Task RemoveFromGroupAsync(string connectionId, string groupName, CancellationToken cancellationToken = default) => Task.CompletedTask;
    }

    private sealed class FakeHubCallerContext(string connectionId) : HubCallerContext
    {
        private readonly Dictionary<object, object?> _items = [];
        public override string ConnectionId => connectionId;
        public override string? UserIdentifier => null;
        public override ClaimsPrincipal? User => null;
        public override IDictionary<object, object?> Items => _items;
        public override CancellationToken ConnectionAborted => CancellationToken.None;
        public override IFeatureCollection Features => throw new NotImplementedException();
        public bool Aborted { get; private set; }
        public override void Abort() => Aborted = true;
    }

    private static string ClientKey(Guid clientId) => clientId.ToString("B").ToLowerInvariant();
}
