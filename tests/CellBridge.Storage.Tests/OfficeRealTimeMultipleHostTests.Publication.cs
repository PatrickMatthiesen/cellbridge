using System.Globalization;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.TestFixtures;
using Microsoft.AspNetCore.SignalR.Client;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.Storage.Tests;

public sealed partial class OfficeRealTimeMultipleHostTests
{
    // SignalR completes its handshake before OnConnectedAsync finishes the
    // Redis join. An event sent before admission must not reach a new peer.
    private static Task WaitForAdmissionAsync(params SignalRPeer[] peers) =>
        Task.WhenAll(peers.Select(peer => peer.Connection.InvokeAsync<Dictionary<string, string>>(
            "GetCompletePresenceState"))).WaitAsync(TimeSpan.FromSeconds(10));

    [Fact]
    public async Task Restore_fans_out_once_per_host_even_if_the_publisher_loses_the_Redis_reply()
    {
        await using var fixture = await Fixture.StartAsync(backend, distributedHosts: 3, faultableFirstHost: true);
        var file = await fixture.CreateDocumentAsync(readerAccess: true);
        var documents = fixture.First.App.Services.GetRequiredService<CellBridgeDocumentService>();
        await using var first = await ConnectReader(fixture.First);
        await using var second = await ConnectReader(fixture.Second);
        await using var third = await ConnectReader(fixture.Third);
        var peers = new[] { first, second, third };
        var received = peers.Select(_ => new TaskCompletionSource<string>(
            TaskCreationOptions.RunContinuationsAsynchronously)).ToArray();
        int appends = 0;
        fixture.First.FaultableBackplane!.AfterFileAppend = () =>
        {
            if (Interlocked.Increment(ref appends) == 1) throw new IOException("Lost Redis reply");
        };
        for (int i = 0; i < peers.Length; i++)
        {
            var promise = received[i];
            peers[i].Connection.On<int, string>("updateNotification", (channel, payload) =>
            {
                if (channel == 4) promise.TrySetResult(payload);
            });
        }

        await WaitForAdmissionAsync(peers);
        var restored = await documents.RestoreRevisionAsync(file.ResourceId, 1, 1, "restore", TestActor.Value);
        Assert.False(restored.IsReplay);
        var payloads = await Task.WhenAll(received.Select(item => item.Task)).WaitAsync(TimeSpan.FromSeconds(10));
        using var payload = JsonDocument.Parse(Assert.Single(payloads.Distinct()));
        Assert.Equal(restored.Revision.RevisionNumber.ToString(CultureInfo.InvariantCulture),
            payload.RootElement.GetProperty("SyncToken").GetString());
        Assert.Equal(1, Volatile.Read(ref appends));

        async Task<SignalRPeer> ConnectReader(Host host)
        {
            var client = Guid.NewGuid();
            await fixture.JoinReadOnlyAsync(host, file.Path, client);
            return await fixture.ConnectAsync(host, await fixture.GetDocumentTicketAsync(host, file.Path, "reader"), client);
        }
    }

    [Fact]
    public async Task Host_without_rtc_members_reaches_a_remote_reader_until_its_grant_is_revoked()
    {
        await using var fixture = await Fixture.StartAsync(backend);
        var file = await fixture.CreateDocumentAsync(readerAccess: true);
        Guid client = Guid.NewGuid();
        await fixture.JoinReadOnlyAsync(fixture.Second, file.Path, client);
        await using var reader = await fixture.ConnectAsync(fixture.Second,
            await fixture.GetDocumentTicketAsync(fixture.Second, file.Path, "reader"), client);
        var documents = fixture.First.App.Services.GetRequiredService<CellBridgeDocumentService>();
        var locks = new SharedDocumentLocks(documents);
        const string token = "test-host-lock";
        Assert.True((await locks.ApplyAsync(file.ResourceId, HostLockOperation.Acquire, token, TestActor.Value)).Success);
        var received = new TaskCompletionSource<(int Channel, string Payload)>(TaskCreationOptions.RunContinuationsAsynchronously);
        int deliveries = 0;
        using var subscription = reader.Connection.On<int, string>("updateNotification", (channel, payload) =>
        {
            Interlocked.Increment(ref deliveries);
            received.TrySetResult((channel, payload));
        });

        await WaitForAdmissionAsync(reader);
        Assert.Equal(0, fixture.First.Scheduler.Diagnostics.OccupiedRooms);
        using var content = new MemoryStream(MinimalDocx.Create("Saved on the other host"));
        var saved = await documents.SaveWholeFileAsync(file.ResourceId, content, "upload", TestActor.Value, token);
        Assert.False(saved.IsReplay);

        var notification = await received.Task.WaitAsync(TimeSpan.FromSeconds(10));
        Assert.Equal(4, notification.Channel);
        using var payload = JsonDocument.Parse(notification.Payload);
        Assert.NotEqual(Guid.Empty, Guid.Parse(payload.RootElement.GetProperty("Id").GetString()!));
        Assert.Equal(saved.Revision.ContentVersion.ToString(CultureInfo.InvariantCulture),
            payload.RootElement.GetProperty("ChangeToken").GetString());
        Assert.Equal(saved.Revision.RevisionNumber.ToString(CultureInfo.InvariantCulture),
            payload.RootElement.GetProperty("SyncToken").GetString());
        Assert.False(reader.Closed.Task.IsCompleted);

        var control = (await documents.Provider.Documents.ReadControlAsync(file.ResourceId))!;
        await TestStorage.SetPermissionsAsync(documents.Provider, file.ResourceId, control.Head.Security with
        {
            Grants = control.Head.Security.Grants.Remove(ReaderActor.Identity.Subject),
        });
        using var second = new MemoryStream(MinimalDocx.Create("Saved after revocation"));
        var next = await documents.SaveWholeFileAsync(file.ResourceId, second, "second", TestActor.Value, token);
        Assert.Equal(saved.Revision.ContentVersion + 1, next.Revision.ContentVersion);
        await reader.Closed.Task.WaitAsync(TimeSpan.FromSeconds(15));
        Assert.Equal(1, Volatile.Read(ref deliveries));
    }
}
