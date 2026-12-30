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
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task Server_notification_rechecks_membership_and_tickets_after_authorization(
        bool excelArrival, bool allowPreviousTicket)
    {
        var broker = new FakeBackplane();
        var clients = new FakeClients();
        var entered = new TaskCompletionSource<IReadOnlyList<OfficeRealTimeTicketCheck>>(TaskCreationOptions.RunContinuationsAsynchronously);
        var resume = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var authorizer = new AllowAllAuthorizer
        {
            Batch = async checks =>
            {
                bool firstBatch = entered.TrySetResult(checks);
                if (firstBatch) await resume.Task;
                return checks.Select(check => !firstBatch || allowPreviousTicket ||
                    check.Ticket.Actor.Identity.Subject != "renewing").ToArray();
            },
        };
        await using var store = new DistributedOfficeRealTimeSessionStore(authorizer, new FakeHubContext(clients), broker);
        Guid resource = Guid.NewGuid();
        var replaced = await Connect(store, resource, "replaced");
        var renewing = await Connect(store, resource, "renewing");
        var brokerChanged = await Connect(store, resource, "broker-changed");
        var accessLimit = new DocumentAccessLimit(resource, DocumentAccess.Read) { LifecycleGeneration = 1 };
        var reader = await Connect(store, resource, "reader", accessLimit);
        var observedReader = reader.Member with
        {
            Ticket = reader.Ticket with
            {
                Actor = reader.Ticket.Actor with
                {
                    AccessLimit = new DocumentAccessLimit(resource, DocumentAccess.Read) { LifecycleGeneration = 1 },
                },
            },
        };
        Assert.Equal(OfficeRealTimeBackplaneStatus.Ok,
            (await broker.RenewTicketAsync(reader.Member, observedReader, default)).Status);

        OfficeRealTimeServerNotification NewNotification() => excelArrival
            ? OfficeRealTimeServerNotification.ForExcelCoauthorJoined(resource, 1)
            : OfficeRealTimeServerNotification.ForFilePublication(new OfficeFilePublication(resource, 1, 2, 3, Guid.NewGuid()));
        await broker.PublishServerNotificationAsync(NewNotification(), default);
        var replacement = replaced.Member with { HostId = Guid.NewGuid(), Incarnation = Guid.NewGuid() };
        var renewed = renewing.Ticket with { ExpiresUtc = renewing.Ticket.ExpiresUtc.AddMinutes(5) };
        var brokerRenewed = brokerChanged.Member with
        {
            Ticket = brokerChanged.Ticket with { ExpiresUtc = brokerChanged.Ticket.ExpiresUtc.AddMinutes(5) },
        };
        var dispatch = PollRoom(store, resource);
        try
        {
            var checks = await entered.Task.WaitAsync(TimeSpan.FromSeconds(3));
            Assert.Equal(1, broker.Observations);
            Assert.Equal(new[] { replaced.Ticket, renewing.Ticket, brokerChanged.Ticket, reader.Ticket },
                checks.Select(check => check.Ticket));
            await broker.RemoveAsync(replaced.Member, null, "replacement", default);
            await broker.ConnectAsync(replacement, default);
            Assert.Equal(OfficeRealTimeBackplaneStatus.Ok,
                (await broker.RenewTicketAsync(brokerChanged.Member, brokerRenewed, default)).Status);
            Assert.True(await store.RenewTicketAsync(renewing.Ticket, renewed, renewing.Context.ConnectionId, default));
        }
        finally
        {
            resume.TrySetResult();
            await dispatch.WaitAsync(TimeSpan.FromSeconds(3));
        }

        Assert.Equal(2, broker.Observations);
        Assert.Equal(0, store.Diagnostics.PendingOperations);
        Assert.True(replaced.Context.Aborted);
        Assert.False(renewing.Context.Aborted);
        Assert.False(brokerChanged.Context.Aborted);
        var sent = Assert.Single(clients.Calls);
        Assert.Equal(reader.Context.ConnectionId, sent.ConnectionId);
        Assert.Equal(excelArrival ? 1 : 4, Assert.IsType<int>(sent.Arguments[0]));
        var snapshot = (await broker.ReadSnapshotAsync(replaced.Member.Room, default)).Snapshot!;
        Assert.Contains(replacement, snapshot.Members);
        Assert.Contains(snapshot.Members, member => member.Incarnation == renewing.Member.Incarnation && member.Ticket == renewed);

        clients.Calls.Clear();
        await broker.PublishServerNotificationAsync(NewNotification(), default);
        await PollRoom(store, resource);
        Assert.Equal(4, broker.Observations);
        Assert.Equal(new[] { renewing.Context.ConnectionId, reader.Context.ConnectionId }, clients.Calls.Select(call => call.ConnectionId));
        Assert.False(renewing.Context.Aborted);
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
