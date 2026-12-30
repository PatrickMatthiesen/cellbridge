using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed partial class DistributedOfficeRealTimeSessionTests
{
    [Fact]
    public async Task Remote_publication_uses_admission_watermark_even_after_presence_snapshot()
    {
        var broker = new FakeBackplane();
        var clients = new FakeClients();
        await using var publisher = new DistributedOfficeRealTimeSessionStore(new AllowAllAuthorizer(),
            new FakeHubContext(new FakeClients()), broker);
        await using var receiver = new DistributedOfficeRealTimeSessionStore(new AllowAllAuthorizer(),
            new FakeHubContext(clients), broker);
        var file = new OfficeFilePublication(Guid.NewGuid(), 1, 2, 3, Guid.NewGuid());

        await publisher.PublishServerNotificationAsync(OfficeRealTimeServerNotification.ForFilePublication(file), default);
        var existing = await Connect(receiver, file.ResourceId, "existing");
        await publisher.PublishServerNotificationAsync(
            OfficeRealTimeServerNotification.ForFilePublication(file with { LifecycleGeneration = 2 }), default);
        await publisher.PublishServerNotificationAsync(OfficeRealTimeServerNotification.ForFilePublication(file), default);
        Assert.Empty(await receiver.GetCompletePresenceStateAsync(existing.Ticket, existing.Context.ConnectionId, default));
        var late = await Connect(receiver, file.ResourceId, "late");
        await PollRoom(receiver, file.ResourceId);

        Assert.Equal(0, publisher.Diagnostics.OccupiedRooms);
        var call = Assert.Single(clients.Calls);
        Assert.Equal(existing.Context.ConnectionId, call.ConnectionId);
        Assert.Equal("updateNotification", call.Method);
        Assert.Equal(4, Assert.IsType<int>(call.Arguments[0]));
        using var payload = JsonDocument.Parse(Assert.IsType<string>(call.Arguments[1]));
        Assert.Equal(file.Id, Guid.Parse(payload.RootElement.GetProperty("Id").GetString()!));
        Assert.False(late.Context.Aborted);

        clients.Calls.Clear();
        await publisher.PublishServerNotificationAsync(
            OfficeRealTimeServerNotification.ForFilePublication(file with { Id = Guid.NewGuid() }), default);
        await PollRoom(receiver, file.ResourceId);
        Assert.Equal(2, clients.Calls.Count);
        Assert.Contains(clients.Calls, sent => sent.ConnectionId == late.Context.ConnectionId);
    }

    [Fact]
    public async Task Publication_rechecks_owned_read_access_and_membership()
    {
        var broker = new FakeBackplane();
        var clients = new FakeClients();
        var checks = new List<OfficeRealTimeTicketCheck>();
        var authorizer = new AllowAllAuthorizer
        {
            Batch = batch =>
            {
                checks.AddRange(batch);
                return Task.FromResult(batch.Select(check => check.Ticket.Actor.Identity.Subject != "revoked").ToArray());
            },
        };
        await using var store = new DistributedOfficeRealTimeSessionStore(authorizer, new FakeHubContext(clients), broker);
        var file = new OfficeFilePublication(Guid.NewGuid(), 1, 2, 3, Guid.NewGuid());
        var revoked = await Connect(store, file.ResourceId, "revoked");
        var replaced = await Connect(store, file.ResourceId, "replaced");
        var reader = await Connect(store, file.ResourceId, "reader");
        await broker.RemoveAsync(replaced.Member, null, "replacement", default);
        await broker.ConnectAsync(replaced.Member with { Incarnation = Guid.NewGuid() }, default);

        await broker.PublishServerNotificationAsync(OfficeRealTimeServerNotification.ForFilePublication(file), default);
        await PollRoom(store, file.ResourceId);

        Assert.Equal(new[] { revoked.Ticket, reader.Ticket }, checks.Select(check => check.Ticket));
        Assert.All(checks, check =>
        {
            Assert.Equal(DocumentAccess.Read, check.RequiredAccess);
            Assert.True(check.RequireOwnedClient);
        });
        Assert.True(revoked.Context.Aborted);
        Assert.True(replaced.Context.Aborted);
        Assert.Equal(reader.Context.ConnectionId, Assert.Single(clients.Calls).ConnectionId);
    }

    [Theory]
    [InlineData("method")]
    [InlineData("resource")]
    [InlineData("lifecycle")]
    [InlineData("event")]
    [InlineData("revision")]
    [InlineData("version")]
    [InlineData("sender")]
    [InlineData("client")]
    public async Task Mismatched_publication_invalidates_the_room_without_dispatch(string mismatch)
    {
        var broker = new FakeBackplane();
        var clients = new FakeClients();
        await using var store = new DistributedOfficeRealTimeSessionStore(new AllowAllAuthorizer(),
            new FakeHubContext(clients), broker);
        Guid resource = Guid.NewGuid();
        var reader = await Connect(store, resource, "reader");
        var file = new OfficeFilePublication(mismatch == "resource" ? Guid.NewGuid() : resource,
            mismatch == "lifecycle" ? 2 : 1, mismatch == "version" ? 0u : 2u,
            mismatch == "revision" ? 0UL : 3UL, Guid.NewGuid());
        var item = OfficeRealTimeBackplaneEvent.CreateServerNotification(OfficeRealTimeServerNotification.ForFilePublication(file));
        broker.AppendServerNotification(mismatch switch
        {
            "method" => item with { Method = "presenceUpdated" },
            "event" => item with { EventId = Guid.NewGuid().ToString("N") },
            "sender" => item with { Sender = reader.Member },
            "client" => item with { ClientKey = reader.Ticket.ClientId.ToString("B") },
            _ => item,
        });

        await PollRoom(store, resource, succeeds: false);

        Assert.Empty(clients.Calls);
        Assert.True(reader.Context.Aborted);
    }
}
