using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.SignalR.Client;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.Storage.Tests;

public sealed partial class OfficeRealTimeMultipleHostTests
{
    [Fact]
    public async Task Excel_arrival_from_an_unoccupied_host_reaches_only_remote_readers_with_current_access()
    {
        await using var fixture = await Fixture.StartAsync(backend);
        var file = await fixture.CreateDocumentAsync(readerAccess: true);
        Guid client = Guid.NewGuid();
        await fixture.JoinReadOnlyAsync(fixture.Second, file.Path, client);
        await using var reader = await fixture.ConnectAsync(fixture.Second,
            await fixture.GetDocumentTicketAsync(fixture.Second, file.Path, "reader"), client);

        var services = fixture.First.App.Services;
        var documents = services.GetRequiredService<CellBridgeDocumentService>();
        var control = Assert.IsType<DocumentControlRead>(await documents.Provider.Documents.ReadControlAsync(file.ResourceId));
        var backplane = services.GetRequiredService<IOfficeRealTimeBackplane>();
        var sessions = services.GetRequiredService<IOfficeRealTimeSessionStore>();
        var received = new TaskCompletionSource<(int Channel, string Payload)>(TaskCreationOptions.RunContinuationsAsynchronously);
        int deliveries = 0;
        using var subscription = reader.Connection.On<int, string>("updateNotification", (channel, payload) =>
        {
            Interlocked.Increment(ref deliveries);
            received.TrySetResult((channel, payload));
        });

        await WaitForAdmissionAsync(reader);
        Assert.Equal(0, fixture.First.Scheduler.Diagnostics.OccupiedRooms);
        var wrongGeneration = OfficeRealTimeServerNotification.ForExcelCoauthorJoined(
            file.ResourceId, control.Head.LifecycleGeneration + 1);
        Assert.Equal(OfficeRealTimeBackplaneStatus.Missing,
            (await backplane.PublishServerNotificationAsync(wrongGeneration, default)).Status);

        await SendArrivalAsync();
        Assert.Equal((1, ""), await received.Task.WaitAsync(TimeSpan.FromSeconds(10)));

        await TestStorage.SetPermissionsAsync(documents.Provider, file.ResourceId, control.Head.Security with
        {
            Grants = control.Head.Security.Grants.Remove(ReaderActor.Identity.Subject),
        });
        await SendArrivalAsync();
        await reader.Closed.Task.WaitAsync(TimeSpan.FromSeconds(15));
        Assert.Equal(1, Volatile.Read(ref deliveries));

        Task SendArrivalAsync() => sessions.PublishServerNotificationAsync(
            OfficeRealTimeServerNotification.ForExcelCoauthorJoined(file.ResourceId, control.Head.LifecycleGeneration), default);
    }
}
