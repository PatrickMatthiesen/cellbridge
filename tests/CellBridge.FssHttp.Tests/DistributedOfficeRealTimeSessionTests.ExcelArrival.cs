using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed partial class DistributedOfficeRealTimeSessionTests
{
    [Fact]
    public async Task Remote_excel_arrival_respects_generation_admission_and_revocation()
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
        await using var publisher = new DistributedOfficeRealTimeSessionStore(new AllowAllAuthorizer(),
            new FakeHubContext(new FakeClients()), broker);
        await using var receiver = new DistributedOfficeRealTimeSessionStore(authorizer, new FakeHubContext(clients), broker);
        Guid resourceId = Guid.NewGuid();
        var reader = await Connect(receiver, resourceId, "reader");
        var revoked = await Connect(receiver, resourceId, "revoked");

        await publisher.PublishServerNotificationAsync(OfficeRealTimeServerNotification.ForExcelCoauthorJoined(resourceId, 2), default);
        await PollRoom(receiver, resourceId);
        Assert.Empty(clients.Calls);
        Assert.Empty(checks);

        await publisher.PublishServerNotificationAsync(OfficeRealTimeServerNotification.ForExcelCoauthorJoined(resourceId, 1), default);
        var late = await Connect(receiver, resourceId, "late");
        await PollRoom(receiver, resourceId);
        await PollRoom(receiver, resourceId);

        Assert.Equal(0, publisher.Diagnostics.OccupiedRooms);
        Assert.Equal(new[] { reader.Ticket, revoked.Ticket }, checks.Select(check => check.Ticket));
        Assert.All(checks, check =>
        {
            Assert.Equal(DocumentAccess.Read, check.RequiredAccess);
            Assert.True(check.RequireOwnedClient);
        });
        var call = Assert.Single(clients.Calls);
        Assert.Equal(reader.Context.ConnectionId, call.ConnectionId);
        Assert.Equal("updateNotification", call.Method);
        Assert.Equal(new object?[] { 1, "" }, call.Arguments);
        Assert.True(revoked.Context.Aborted);
        Assert.False(late.Context.Aborted);
    }

    [Theory]
    [InlineData("kind")]
    [InlineData("resource")]
    [InlineData("generation")]
    [InlineData("event")]
    [InlineData("empty-event")]
    [InlineData("extra-field")]
    [InlineData("duplicate-field")]
    [InlineData("wrong-type")]
    public async Task Invalid_excel_arrival_envelopes_close_the_room_without_delivery(string invalid)
    {
        var broker = new FakeBackplane();
        var clients = new FakeClients();
        await using var store = new DistributedOfficeRealTimeSessionStore(new AllowAllAuthorizer(),
            new FakeHubContext(clients), broker);
        Guid resourceId = Guid.NewGuid();
        var reader = await Connect(store, resourceId, "reader");
        var notification = OfficeRealTimeServerNotification.ForExcelCoauthorJoined(
            invalid == "resource" ? Guid.NewGuid() : resourceId, invalid == "generation" ? 2 : 1);
        var item = OfficeRealTimeBackplaneEvent.CreateServerNotification(notification);
        broker.AppendServerNotification(invalid switch
        {
            "kind" => item with { Kind = "unknown" },
            "event" => item with { EventId = Guid.NewGuid().ToString("N") },
            "empty-event" => item with
            {
                EventId = Guid.Empty.ToString("N"),
                PayloadJson = JsonSerializer.Serialize(new { ResourceId = resourceId, LifecycleGeneration = 1, Id = Guid.Empty }),
            },
            "extra-field" => item with { PayloadJson = item.PayloadJson.Insert(1, "\"ChangeToken\":\"1\",") },
            "duplicate-field" => item with { PayloadJson = item.PayloadJson.Insert(1, "\"LifecycleGeneration\":1,") },
            "wrong-type" => item with { PayloadJson = item.PayloadJson.Replace("\"LifecycleGeneration\":1", "\"LifecycleGeneration\":\"1\"") },
            _ => item,
        });

        await PollRoom(store, resourceId, succeeds: false);

        Assert.Empty(clients.Calls);
        Assert.True(reader.Context.Aborted);
    }
}
