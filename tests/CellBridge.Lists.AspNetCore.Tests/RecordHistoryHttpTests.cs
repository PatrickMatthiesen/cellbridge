using System.Net;
using System.Net.Http.Json;
using CellBridge.Lists;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
    [Fact]
    public async Task History_routes_forward_revision_and_number_cursors_and_reject_invalid_queries()
    {
        await using var host = await Host.Create();
        var records = host.Path + "/records";
        var record = records + "/" + host.Engine.Record.Id;
        using var deleted = await host.Client.GetAsync(records + "/deleted?afterNumber=40&limit=2");
        Assert.Equal(HttpStatusCode.OK, deleted.StatusCode);
        Assert.True(deleted.Headers.CacheControl!.NoStore);
        Assert.Equal((40L, 2), host.Engine.LastHistoryPage);
        Assert.Equal(42, (await deleted.Content.ReadFromJsonAsync<DeletedRecordPage>())!.Records[0].Number);

        using var revisions = await host.Client.GetAsync(record + "/history?beforeRevision=5&limit=3");
        Assert.Equal(HttpStatusCode.OK, revisions.StatusCode);
        Assert.Equal((5L, 3), host.Engine.LastHistoryPage);
        Assert.Equal(2, (await revisions.Content.ReadFromJsonAsync<RecordHistoryPage>())!.CurrentRevision);
        var snapshot = await host.Client.GetFromJsonAsync<ListRecord>(record + "/history/1");
        Assert.Equal(host.Engine.Record.Id, snapshot!.Id);

        foreach (var path in new[] { record + "/history?limit=101", record + "/history?beforeRevision=-1",
            records + "/deleted?afterNumber=1&afterNumber=2", record + "/history/1?limit=2" })
            Assert.Equal(HttpStatusCode.BadRequest, (await host.Client.GetAsync(path)).StatusCode);
        host.Client.DefaultRequestHeaders.Remove("X-Test-Actor");
        Assert.Equal(HttpStatusCode.Unauthorized, (await host.Client.GetAsync(record + "/history")).StatusCode);
    }

    [Fact]
    public async Task Restore_requires_a_conditional_request_and_applies_ordinary_write_protection()
    {
        await using var host = await Host.Create();
        var route = "/records/" + host.Engine.Record.Id + "/restore";
        const string request = """{"revision":1,"expectedRevision":2,"schemaVersion":1}""";
        const string stale = """{"revision":1,"expectedRevision":1,"schemaVersion":1}""";
        const string incomplete = """{"revision":1,"schemaVersion":1}""";
        Assert.Equal(HttpStatusCode.BadRequest, (await host.Post(route, incomplete)).StatusCode);
        Assert.Null(host.Engine.LastRestore);
        Assert.Equal(HttpStatusCode.Conflict, (await host.Post(route, stale)).StatusCode);
        using var response = await host.Post(route, request);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal(3, (await response.Content.ReadFromJsonAsync<ListRecord>())!.Revision);
        Assert.Equal(new RestoreRecordRequest(1, 2, 1), host.Engine.LastRestore);

        host.Engine.LastRestore = null;
        host.Client.DefaultRequestHeaders.Add("Cookie", "session=human");
        Assert.Equal(HttpStatusCode.BadRequest, (await host.Post(route, request)).StatusCode);
        Assert.Null(host.Engine.LastRestore);
    }

    private sealed partial class FakeEngine : IListRecordHistory
    {
        public (long? Cursor, int? Limit) LastHistoryPage { get; private set; }
        public RestoreRecordRequest? LastRestore { get; set; }

        public Task<RecordHistoryPage> GetRecordHistoryAsync(ListActor actor, Guid workspaceId, Guid listId, Guid recordId,
            long? beforeRevision = null, int? limit = null, CancellationToken ct = default)
        {
            LastHistoryPage = (beforeRevision, limit);
            return Task.FromResult(new RecordHistoryPage(2, true,
                [new(1, 1, Record.ModifiedUtc, Record.ModifiedBy)], null));
        }

        public Task<ListRecord> GetRecordRevisionAsync(ListActor actor, Guid workspaceId, Guid listId, Guid recordId,
            long revision, CancellationToken ct = default) => Task.FromResult(Record with { Revision = revision });

        public Task<DeletedRecordPage> GetDeletedRecordsAsync(ListActor actor, Guid workspaceId, Guid listId,
            long? afterNumber = null, int? limit = null, CancellationToken ct = default)
        {
            LastHistoryPage = (afterNumber, limit);
            return Task.FromResult(new DeletedRecordPage(
                [new(Record.Id, Record.Number, 2, Record.ModifiedUtc, Record.ModifiedBy)], null));
        }

        public Task<ListRecord> RestoreRecordAsync(ListActor actor, Guid workspaceId, Guid listId, Guid recordId,
            RestoreRecordRequest request, CancellationToken ct = default)
        {
            LastRestore = request;
            if (request.ExpectedRevision != 2) throw new ListException(ListFailure.Conflict, "The record revision changed.");
            return Task.FromResult(Record with { Revision = 3 });
        }
    }
}
