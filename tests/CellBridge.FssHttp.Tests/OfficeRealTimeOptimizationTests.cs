using System.Reflection;
using System.Runtime.ExceptionServices;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.FssHttp.Tests;

public sealed class OfficeRealTimeOptimizationTests
{
    private static readonly CellBridgeActor Editor = new(new("rtc:editor", "editor", "RTC editor"));

    [Theory]
    [InlineData(DocumentAccess.Read)]
    [InlineData(DocumentAccess.Write)]
    public async Task Single_admission_reads_control_once_for_stored_grants(DocumentAccess access)
    {
        var (storage, head, clientId) = await CreateDocumentWithEditorAsync();
        var service = CountControlReads(storage, out var counter);
        bool requiresClient = access == DocumentAccess.Write;

        var admitted = await service.AuthorizeOfficeRealTimeAsync(head.ResourceId, head.LifecycleGeneration,
            Editor, requiresClient ? clientId : null, access, requiresClient, CancellationToken.None);

        Assert.NotNull(admitted);
        Assert.Same(Editor, admitted.Actor);
        Assert.Equal(1, counter.ReadCount);
    }

    [Fact]
    public async Task Batch_admission_without_confirmation_reads_control_once()
    {
        var (storage, head, clientId) = await CreateDocumentWithEditorAsync();
        var service = CountControlReads(storage, out var counter);

        var allowed = await service.AuthorizeOfficeRealTimeTogetherAsync(head.ResourceId, head.LifecycleGeneration,
            [
                new(Editor, null, DocumentAccess.Read, RequireOwnedClient: false),
                new(Editor, clientId, DocumentAccess.Write, RequireOwnedClient: true),
                new(Editor, Guid.NewGuid(), DocumentAccess.Write, RequireOwnedClient: true),
            ], CancellationToken.None, beforeConfirmation: null);

        Assert.Equal(new[] { true, true, false }, allowed);
        Assert.Equal(1, counter.ReadCount);
    }

    [Theory]
    [InlineData(false, 2, 1)]
    [InlineData(true, 4, 2)]
    public async Task Batch_admission_confirms_each_callback_and_retries_a_grant_change(
        bool revokeGrant, int expectedReads, int expectedCallbacks)
    {
        var (storage, head, clientId) = await CreateDocumentWithEditorAsync();
        var service = CountControlReads(storage, out var counter);
        int callbacks = 0;

        var allowed = await service.AuthorizeOfficeRealTimeTogetherAsync(head.ResourceId, head.LifecycleGeneration,
            [
                new(TestActor.Value, null, DocumentAccess.Read, RequireOwnedClient: false),
                new(Editor, clientId, DocumentAccess.Write, RequireOwnedClient: true),
            ], CancellationToken.None, ConfirmAsync);

        Assert.Equal(new[] { true, !revokeGrant }, allowed);
        Assert.Equal(expectedReads, counter.ReadCount);
        Assert.Equal(expectedCallbacks, callbacks);

        async ValueTask ConfirmAsync(CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            callbacks++;
            Assert.Equal(2 * callbacks - 1, counter.ReadCount);
            if (revokeGrant && callbacks == 1)
                await TestStorage.SetPermissionsAsync(storage, head.ResourceId, head.Security);
        }
    }

    private static async Task<(StorageProvider Storage, DocumentHead Head, Guid ClientId)> CreateDocumentWithEditorAsync()
    {
        var storage = TestStorage.Memory();
        var service = new CellBridgeDocumentService(storage);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/rtc.docx", MinimalDocx.Create(), TestActor.Value));
        await TestStorage.SetPermissionsAsync(storage, head.ResourceId, head.Security with
        {
            Grants = head.Security.Grants.Add(Editor.Identity.Subject, DocumentAccess.Write),
        });
        var clientId = Guid.NewGuid();
        var acquired = await service.ExecuteControlAsync(head.ResourceId, new FssHttpSubRequest
        {
            Type = SubRequestType.ExclusiveLock,
            SubRequestDataAttributes =
            {
                ["ExclusiveLockRequestType"] = "GetLock",
                ["ExclusiveLockID"] = Guid.NewGuid().ToString("D"),
                ["SchemaLockID"] = Guid.NewGuid().ToString("D"),
                ["ClientID"] = clientId.ToString("D"),
                ["Timeout"] = "3600",
            },
        }, Editor, CancellationToken.None);
        Assert.Null(acquired.ErrorCode);
        Assert.True(acquired.Changed);
        return (storage, head, clientId);
    }

    private static CellBridgeDocumentService CountControlReads(StorageProvider storage, out ControlReadCounter counter)
    {
        var repository = DispatchProxy.Create<IDocumentRepository, ControlReadCounter>();
        counter = (ControlReadCounter)repository;
        counter.Backing = storage.Documents;
        return new(new StorageProvider(repository, storage.Content, storage.Limits));
    }

    public class ControlReadCounter : DispatchProxy
    {
        internal IDocumentRepository Backing { get; set; } = null!;
        internal int ReadCount { get; private set; }

        protected override object? Invoke(MethodInfo? method, object?[]? args)
        {
            if (method!.Name == nameof(IDocumentRepository.ReadControlAsync)) ReadCount++;
            try { return method.Invoke(Backing, args); }
            catch (TargetInvocationException error) when (error.InnerException is { } cause)
            {
                ExceptionDispatchInfo.Throw(cause);
                throw;
            }
        }
    }
}

public sealed partial class DistributedOfficeRealTimeSessionTests
{
    private const int WirePayloadLimit = 64 * 1024;
    private const string WireClientId = "11111111-2222-3333-4444-555555555555";
    private const string OtherWireClientId = "22222222-3333-4444-5555-666666666666";
    private const string SaveCompletionReport = "{\"Id\":\"" + WireClientId + "\",\"OnBehalfOfOcs\":true}";

    [Theory]
    [InlineData("{}", true)]
    [InlineData("{\"A\":\"{" + WireClientId + "}\",\"clientId\":\"" + WireClientId + "\",\"Cid\":\"\"}", true)]
    [InlineData("{\"Cid\":\"" + WireClientId + "\"}", true)]
    [InlineData("{\"A\":\"" + OtherWireClientId + "\"}", false)]
    [InlineData("{\"clientId\":\"" + OtherWireClientId + "\"}", false)]
    [InlineData("{\"Cid\":\"" + OtherWireClientId + "\"}", false)]
    [InlineData("{\"A\":\"\"}", false)]
    [InlineData("{\"Cid\":null}", false)]
    [InlineData("{\"state\":1,\"state\":2}", false)]
    [InlineData("{\"state\":[{\"name\":1,\"name\":2}]}", false)]
    [InlineData("{\"state\":/*comment*/1}", false)]
    [InlineData("[]", false)]
    [InlineData("", false)]
    [InlineData(null, false)]
    public async Task Presence_wire_validation_matches_both_session_stores(string? payload, bool valid)
    {
        await AssertWirePayloadAsync(null, payload, valid ? DocumentAccess.Read : DocumentAccess.None, relay: valid);
    }

    [Theory]
    [InlineData(1, "", DocumentAccess.Write, true)]
    [InlineData(1, "{\"HQ\":{},\"Id\":\"1\",\"NT\":0,\"WEB\":true}", DocumentAccess.Write, true)]
    [InlineData(1, "{}", DocumentAccess.None, false)]
    [InlineData(1, "{\"HQ\":{},\"ChangeToken\":\"1\"}", DocumentAccess.None, false)]
    [InlineData(1, "{\"Id\":\"1\",\"Unknown\":true}", DocumentAccess.None, false)]
    [InlineData(1, "{\"Id\":\"1\",\"Id\":\"2\"}", DocumentAccess.None, false)]
    [InlineData(2, "{}", DocumentAccess.Read, false)]
    [InlineData(2, "{\"Id\":\"1\"}", DocumentAccess.None, false)]
    [InlineData(3, "{\"A\":\"" + WireClientId + "\"}", DocumentAccess.Write, true)]
    [InlineData(3, "{\"A\":\"" + OtherWireClientId + "\"}", DocumentAccess.None, false)]
    [InlineData(3, "{\"Version\":2,\"ClientType\":0,\"PresenceType\":10}", DocumentAccess.Write, true)]
    [InlineData(3, "{\"Version\":2,\"ClientType\":0,\"PresenceType\":5}", DocumentAccess.None, false)]
    [InlineData(4, "{\"Id\":\"00000000-0000-0000-0000-000000000000\",\"TD\":0}", DocumentAccess.Read, false)]
    [InlineData(4, "{\"Id\":\"" + WireClientId + "\",\"TD\":-1}", DocumentAccess.None, false)]
    [InlineData(4, SaveCompletionReport, DocumentAccess.Write, false)]
    [InlineData(4, SaveCompletionReport, DocumentAccess.None, false, false)]
    [InlineData(8, "{\"SL2\":null,\"A\":\"" + WireClientId + "\"}", DocumentAccess.Write, true)]
    [InlineData(8, "{\"SL2\":true,\"A\":\"" + OtherWireClientId + "\"}", DocumentAccess.None, false)]
    [InlineData(8, "{\"Version\":2,\"ClientType\":2,\"PresenceType\":3,\"SeqNum\":42,\"SessionId\":\"s\"}", DocumentAccess.Write, true)]
    [InlineData(8, "{\"Version\":2,\"ClientType\":2,\"PresenceType\":3,\"SeqNum\":42}", DocumentAccess.None, false)]
    [InlineData(14, "{\"A\":\"" + WireClientId + "\"}", DocumentAccess.Write, true)]
    [InlineData(14, "{\"A\":\"" + OtherWireClientId + "\"}", DocumentAccess.None, false)]
    [InlineData(14, null, DocumentAccess.None, false)]
    [InlineData(18, "{}", DocumentAccess.Write, true)]
    [InlineData(18, "{\"A\":\"" + OtherWireClientId + "\"}", DocumentAccess.None, false)]
    [InlineData(18, "{\"A\":42}", DocumentAccess.None, false)]
    [InlineData(18, "{\"state\":[{\"name\":1,\"name\":2}]}", DocumentAccess.None, false)]
    [InlineData(0, "{}", DocumentAccess.None, false)]
    [InlineData(5, "{}", DocumentAccess.None, false)]
    [InlineData(19, "{}", DocumentAccess.None, false)]
    public async Task Notification_wire_validation_matches_both_session_stores(int channel, string? payload,
        DocumentAccess access, bool relay, bool collaborationEnabled = true)
    {
        await AssertWirePayloadAsync(channel, payload, access, relay, collaborationEnabled);
    }

    [Theory]
    [InlineData(null, false)]
    [InlineData(null, true)]
    [InlineData(14, false)]
    [InlineData(14, true)]
    public async Task Wire_payload_limit_counts_UTF8_bytes_in_both_session_stores(int? channel, bool oversized)
    {
        const string prefix = "{\"state\":\"";
        const string suffix = "\"}";
        string payload = prefix + new string('x', WirePayloadLimit - prefix.Length - suffix.Length - 1) +
            (oversized ? "é" : "x") + suffix;
        var access = oversized ? DocumentAccess.None : channel is null ? DocumentAccess.Read : DocumentAccess.Write;

        await AssertWirePayloadAsync(channel, payload, access, relay: !oversized);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Wire_payload_depth_limit_applies_in_both_session_stores(bool notification)
    {
        string payload = "{\"state\":" + new string('[', 16) + "0" + new string(']', 16) + "}";

        await AssertWirePayloadAsync(notification ? 14 : null, payload, DocumentAccess.None, relay: false);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Acknowledgements_preserve_connection_lookup_and_denial_handling(bool distributed)
    {
        var granted = DocumentAccess.Read;
        var authorizer = new AllowAllAuthorizer { Check = (_, required) => granted.HasFlag(required) };
        var clients = new FakeClients();
        var hub = new FakeHubContext(clients);
        using var local = new OfficeRealTimeSessionStore(authorizer, hub);
        await using var remote = new DistributedOfficeRealTimeSessionStore(authorizer, hub, new FakeBackplane());
        IOfficeRealTimeSessionStore store = distributed ? remote : local;
        var ticket = new OfficeRealTimeTicket(Guid.NewGuid(), 1, TestActor.Value, Guid.Parse(WireClientId),
            DateTimeOffset.UtcNow.AddMinutes(2));
        var context = new FakeHubCallerContext("sender");
        Assert.True(await store.ConnectAsync(ticket, OfficeRealTimeConnection.FromSignalR(context, hub), default));

        Assert.False(await store.SendUpdateNotificationAsync(ticket, "missing", 2, "{}", default));
        Assert.False(await store.SendUpdateNotificationAsync(ticket, "missing", 4, SaveCompletionReport, default));
        Assert.False(await store.SendUpdateNotificationAsync(ticket, context.ConnectionId, 4, SaveCompletionReport, default));
        Assert.False(context.Aborted);
        Assert.True(await store.SendUpdateNotificationAsync(ticket, context.ConnectionId, 2, "{}", default));

        granted = DocumentAccess.None;
        Assert.False(await store.SendUpdateNotificationAsync(ticket, context.ConnectionId, 2, "{}", default));
        Assert.True(context.Aborted);
        Assert.Empty(clients.Calls);
    }

    private static async Task AssertWirePayloadAsync(int? channel, string? payload, DocumentAccess access, bool relay,
        bool collaborationEnabled = true)
    {
        bool valid = access != DocumentAccess.None;
        var clientId = Guid.Parse(WireClientId);
        if (channel is { } notificationChannel)
        {
            Assert.Equal(valid, OfficeRealTimePayloadValidator.TryValidateUpdateNotification(notificationChannel,
                payload, clientId, collaborationEnabled, WirePayloadLimit, out var validation));
            if (valid) Assert.Equal(new OfficeRealTimeNotificationValidation(access, relay), validation);
        }
        else
        {
            Assert.Equal(valid, OfficeRealTimePayloadValidator.IsValidPresencePayload(payload, clientId, WirePayloadLimit));
        }

        var senderChecks = new List<DocumentAccess>();
        var authorizer = new AllowAllAuthorizer
        {
            Check = (ticket, required) =>
            {
                if (ticket.ClientId == clientId) senderChecks.Add(required);
                return true;
            },
        };
        var clients = new FakeClients();
        var hub = new FakeHubContext(clients);
        var options = new CellBridgeOptions { EnableOfficeCollaboration = collaborationEnabled };
        using var local = new OfficeRealTimeSessionStore(authorizer, hub, options: options);
        await using var distributed = new DistributedOfficeRealTimeSessionStore(authorizer, hub,
            new FakeBackplane(), options: options);
        await VerifyStoreAsync(local);
        await VerifyStoreAsync(distributed);

        async Task VerifyStoreAsync(IOfficeRealTimeSessionStore store)
        {
            var sender = new OfficeRealTimeTicket(Guid.NewGuid(), 1, TestActor.Value, clientId, DateTimeOffset.UtcNow.AddMinutes(2));
            var recipient = sender with { ClientId = Guid.NewGuid() };
            var from = new FakeHubCallerContext("sender");
            var to = new FakeHubCallerContext("recipient");
            Assert.True(await store.ConnectAsync(sender, OfficeRealTimeConnection.FromSignalR(from, hub), default));
            Assert.True(await store.ConnectAsync(recipient, OfficeRealTimeConnection.FromSignalR(to, hub), default));
            clients.Calls.Clear();
            senderChecks.Clear();

            var accepted = channel is { } number
                ? await store.SendUpdateNotificationAsync(sender, from.ConnectionId, number, payload!, default)
                : await store.UpdatePresenceAsync(sender, from.ConnectionId, payload!, default);

            Assert.Equal(valid, accepted);
            if (store is DistributedOfficeRealTimeSessionStore remote)
                await PollRoom(remote, sender.ResourceId);
            if (valid)
            {
                Assert.NotEmpty(senderChecks);
                Assert.All(senderChecks, required => Assert.Equal(access, required));
            }
            else
            {
                Assert.Empty(senderChecks);
            }
            Assert.False(from.Aborted);
            if (!relay)
            {
                Assert.Empty(clients.Calls);
                return;
            }

            var delivery = Assert.Single(clients.Calls);
            Assert.Equal(to.ConnectionId, delivery.ConnectionId);
            if (channel is { } publishedChannel)
            {
                Assert.Equal("updateNotification", delivery.Method);
                Assert.Equal(new object?[] { publishedChannel, payload }, delivery.Arguments);
            }
            else
            {
                Assert.Equal("presenceUpdated", delivery.Method);
                var presence = Assert.IsType<Dictionary<string, string>>(delivery.Arguments[0]);
                Assert.Equal(payload, presence[ClientKey(clientId)]);
            }
        }
    }
}
