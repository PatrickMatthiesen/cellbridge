using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using CellBridge.Tests;
using Microsoft.Extensions.Logging.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OfficeRealTimeHubTests
{
    [Fact]
    public async Task Publication_reaches_only_current_owned_readers_and_cannot_be_forged_by_a_client()
    {
        Fixture f = new();
        using var store = f.Store;
        var file = new OfficeFilePublication(Guid.NewGuid(), 3, uint.MaxValue, ulong.MaxValue, Guid.NewGuid());
        var writer = await f.Connect(file.ResourceId, 3, "writer");
        var reader = await f.Connect(file.ResourceId, 3, "reader");
        var revoked = await f.Connect(file.ResourceId, 3, "revoked");
        var expired = await f.Connect(file.ResourceId, 3, "expired", lifetime: TimeSpan.FromSeconds(1));
        await f.Connect(file.ResourceId, 2, "previous");
        await f.Connect(Guid.NewGuid(), 3, "other");
        f.Authorizer.DeniedWriteSubjects.Add("reader");
        f.Authorizer.DeniedSubjects.Add("revoked");
        var checkedSubjects = new List<string>();
        f.Authorizer.BeforeAuthorization = (ticket, owned, _) =>
        {
            Assert.True(owned);
            checkedSubjects.Add(ticket.Actor.Identity.Subject);
            return Task.CompletedTask;
        };
        f.Clock.Advance(TimeSpan.FromSeconds(2));
        await store.PublishServerNotificationAsync(OfficeRealTimeServerNotification.ForFilePublication(file), default);
        Assert.Contains("reader", checkedSubjects);
        Assert.Contains("writer", checkedSubjects);
        Assert.DoesNotContain("previous", checkedSubjects);
        Assert.DoesNotContain("other", checkedSubjects);
        Assert.True(revoked.Context.Aborted);
        Assert.True(expired.Context.Aborted);
        Assert.Equal(2, f.Clients.Calls.Count);
        foreach (var member in new[] { writer, reader })
        {
            var call = Assert.Single(f.Clients.Calls, c => c.ConnectionId == member.Context.ConnectionId);
            Assert.Equal("updateNotification", call.Method);
            Assert.Equal(2, call.Arguments.Length);
            Assert.Equal(4, Assert.IsType<int>(call.Arguments[0]));
            using var json = JsonDocument.Parse(Assert.IsType<string>(call.Arguments[1]));
            var data = json.RootElement;
            Assert.Equal(3, data.EnumerateObject().Count());
            Assert.Equal(file.Id.ToString("B"), data.GetProperty("Id").GetString());
            Assert.Equal("4294967295", data.GetProperty("ChangeToken").GetString());
            Assert.Equal("18446744073709551615", data.GetProperty("SyncToken").GetString());
        }

        f.Authorizer.BeforeAuthorization = null;
        var payload = Assert.IsType<string>(f.Clients.Calls[0].Arguments[1]);
        f.Clients.Calls.Clear();
        Assert.False(await store.SendUpdateNotificationAsync(writer.Ticket, writer.Context.ConnectionId,
            4, payload, default));
        Assert.Empty(f.Clients.Calls);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Publication_rechecks_the_socket_and_ticket_after_the_authorization_wait(bool expire)
    {
        Fixture f = new();
        using var store = f.Store;
        using var closed = new CancellationTokenSource();
        var file = new OfficeFilePublication(Guid.NewGuid(), 1, 2, 3, Guid.NewGuid());
        var healthy = await f.Connect(file.ResourceId, 1, "healthy");
        var ticket = new OfficeRealTimeTicket(file.ResourceId, 1,
            new CellBridgeActor(new SubjectIdentity("native", "native", "Native")), Guid.NewGuid(),
            f.Clock.GetUtcNow().AddSeconds(1));
        bool aborted = false;
        var socket = new OfficeRealTimeConnection("classic", closed.Token,
            (_, _, _) => throw new InvalidOperationException("Unexpected delivery."), () => aborted = true);
        Assert.True(await store.ConnectAsync(ticket, socket, default));
        var entered = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        f.Authorizer.BeforeAuthorization = (candidate, _, ct) =>
        {
            if (candidate != ticket) return Task.CompletedTask;
            entered.TrySetResult();
            return release.Task.WaitAsync(ct);
        };
        var delivery = store.PublishServerNotificationAsync(OfficeRealTimeServerNotification.ForFilePublication(file), default);
        try
        {
            await entered.Task.WaitAsync(TimeSpan.FromSeconds(5));
            if (expire) f.Clock.Advance(TimeSpan.FromSeconds(2));
            else closed.Cancel();
        }
        finally { release.TrySetResult(); }
        await delivery;
        Assert.True(aborted);
        Assert.Equal(healthy.Context.ConnectionId, Assert.Single(f.Clients.Calls).ConnectionId);
    }

    [Theory]
    [InlineData(69, 0, 64)] // Only the last 64 queued saves fit.
    [InlineData(3, 30, 1)] // The second save expires before the worker resumes.
    public async Task Blocked_dispatch_does_not_block_saves_and_only_retained_fresh_hints_reach_readers(
        int saves, int ageSeconds, int expectedDeliveries)
    {
        Fixture f = new();
        using var store = f.Store;
        var documents = new CellBridgeDocumentService(TestStorage.Memory());
        var head = Assert.IsType<DocumentHead>(await documents.CreateAsync("/test.docx", MinimalDocx.Create(), TestActor.Value));
        var locks = new SharedDocumentLocks(documents);
        const string token = "host-lock";
        Assert.True((await locks.ApplyAsync(head.ResourceId, HostLockOperation.Acquire, token, TestActor.Value)).Success);
        await f.Connect(head.ResourceId, head.LifecycleGeneration, "reader");
        using var worker = new OfficePublicationDispatcher(documents, store, f.Clock,
            NullLogger<OfficePublicationDispatcher>.Instance);
        var entered = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var latest = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var versions = new List<uint>();
        f.Authorizer.BeforeAuthorization = async (_, _, _) =>
        {
            if (!entered.TrySetResult()) return;
            await release.Task;
            throw new IOException("Temporary authorization failure");
        };
        f.Clients.BeforeSend = (_, _, args, _) =>
        {
            using var json = JsonDocument.Parse(Assert.IsType<string>(args[1]));
            var version = uint.Parse(json.RootElement.GetProperty("ChangeToken").GetString()!,
                System.Globalization.CultureInfo.InvariantCulture);
            versions.Add(version);
            if (version == head.ContentVersion + saves) latest.TrySetResult();
            return Task.CompletedTask;
        };

        await worker.StartAsync(default);
        try
        {
            await SaveAsync(1);
            await entered.Task.WaitAsync(TimeSpan.FromSeconds(5));
            for (int i = 2; i < saves; i++) await SaveAsync(i);
            f.Clock.Advance(TimeSpan.FromSeconds(ageSeconds));
            await SaveAsync(saves);
            Assert.Empty(versions);
            release.TrySetResult();
            await latest.Task.WaitAsync(TimeSpan.FromSeconds(10));
        }
        finally
        {
            release.TrySetResult();
            await worker.StopAsync(default);
        }
        Assert.Equal(Enumerable.Range(saves - expectedDeliveries + 1, expectedDeliveries)
            .Select(i => head.ContentVersion + (uint)i), versions);

        async Task SaveAsync(int index)
        {
            using var content = new MemoryStream(MinimalDocx.Create($"Version {index}"));
            var saved = await documents.SaveWholeFileAsync(head.ResourceId, content, $"save-{index}", TestActor.Value, token);
            Assert.Equal(head.ContentVersion + (uint)index, saved.Revision.ContentVersion);
        }
    }
}
