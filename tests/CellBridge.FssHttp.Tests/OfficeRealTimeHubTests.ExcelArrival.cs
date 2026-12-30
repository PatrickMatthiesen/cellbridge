using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using Microsoft.Extensions.Logging.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OfficeRealTimeHubTests
{
    [Fact]
    public async Task Committed_excel_arrival_signals_only_current_authorized_members_without_publishing_a_file()
    {
        Fixture f = new();
        using var store = f.Store;
        var storage = TestStorage.Memory();
        var documents = new CellBridgeDocumentService(storage) { OfficeCollaborationOptions = new() };
        var head = Assert.IsType<DocumentHead>(await documents.CreateAsync("/test.xlsx", MinimalXlsx.Create(), TestActor.Value));
        var secondWriter = new CellBridgeActor(new SubjectIdentity("second", "second", "Second writer"));
        await TestStorage.SetPermissionsAsync(storage, head.ResourceId, head.Security with
        {
            Grants = head.Security.Grants.SetItem(secondWriter.Identity.Subject, DocumentAccess.Read | DocumentAccess.Write),
        });
        var reader = await f.Connect(head.ResourceId, head.LifecycleGeneration, "reader");
        var revoked = await f.Connect(head.ResourceId, head.LifecycleGeneration, "revoked");
        var otherGeneration = await f.Connect(head.ResourceId, head.LifecycleGeneration + 1, "other-generation");
        f.Authorizer.DeniedWriteSubjects.Add("reader");
        f.Authorizer.DeniedSubjects.Add("revoked");
        f.Authorizer.BeforeAuthorization = (_, owned, _) =>
        {
            Assert.True(owned);
            return Task.CompletedTask;
        };
        int filePublications = 0;
        documents.FilePublished += _ => Interlocked.Increment(ref filePublications);
        var received = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        f.Clients.BeforeSend = (_, _, _, _) =>
        {
            received.TrySetResult();
            return Task.CompletedTask;
        };
        using var worker = new OfficePublicationDispatcher(documents, store, f.Clock,
            NullLogger<OfficePublicationDispatcher>.Instance);
        string schema = Guid.NewGuid().ToString();

        await worker.StartAsync(default);
        try
        {
            Assert.False((await JoinAsync(reader.Ticket.ClientId, TestActor.Value)).EnteredCoauthoring);
            Assert.Empty(f.Clients.Calls);
            var joined = await JoinAsync(Guid.NewGuid(), secondWriter);
            Assert.True(joined.Changed);
            Assert.True(joined.EnteredCoauthoring);
            await received.Task.WaitAsync(TimeSpan.FromSeconds(5));
        }
        finally { await worker.StopAsync(default); }

        var call = Assert.Single(f.Clients.Calls);
        Assert.Equal(reader.Context.ConnectionId, call.ConnectionId);
        Assert.Equal("updateNotification", call.Method);
        Assert.Equal(new object?[] { 1, "" }, call.Arguments);
        Assert.True(revoked.Context.Aborted);
        Assert.False(otherGeneration.Context.Aborted);
        Assert.Equal(0, Volatile.Read(ref filePublications));
        var committed = Assert.IsType<DocumentControlRead>(await storage.Documents.ReadControlAsync(head.ResourceId));
        Assert.Equal(2, committed.Coordination.CoauthorClients.Length);
        Assert.Equal(head.ContentVersion, committed.Head.ContentVersion);
        Assert.Equal(head.LatestRevisionNumber, committed.Head.LatestRevisionNumber);

        async Task<ControlResult> JoinAsync(Guid clientId, CellBridgeActor actor)
        {
            var result = await documents.ExecuteControlAsync(head.ResourceId, new FssHttpSubRequest
            {
                Type = SubRequestType.Coauth,
                SubRequestDataAttributes =
                {
                    ["CoauthRequestType"] = "JoinCoauthoring",
                    ["ClientID"] = clientId.ToString(),
                    ["SchemaLockID"] = schema,
                    ["Timeout"] = "3600",
                },
            }, actor, default);
            Assert.Null(result.ErrorCode);
            return result;
        }
    }
}
