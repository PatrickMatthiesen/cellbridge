using System.Net;
using System.Text.Json;
using CellBridge.Lists;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
    private const string BatchMutationsPath = "/records/batch-mutations";

    [Fact]
    public async Task Record_batch_requires_opt_in_and_existing_write_protection()
    {
        await using var disabled = await Host.Create();
        using var rejected = await disabled.Post(BatchMutationsPath, BatchBody(disabled));
        Assert.Equal(HttpStatusCode.NotFound, rejected.StatusCode);
        Assert.Null(disabled.Engine.LastRecordBatch);

        await using var host = await Host.Create(configure: options => options.EnableRecordBatchMutations = true);
        host.Client.DefaultRequestHeaders.Add("Cookie", "session=human");
        using var cookie = await host.Post(BatchMutationsPath, BatchBody(host));
        Assert.Equal(HttpStatusCode.BadRequest, cookie.StatusCode);
        host.Client.DefaultRequestHeaders.Remove("X-Test-Actor");
        using var anonymous = await host.Post(BatchMutationsPath, BatchBody(host));
        Assert.Equal(HttpStatusCode.Unauthorized, anonymous.StatusCode);
        Assert.Null(host.Engine.LastRecordBatch);
    }

    [Fact]
    public async Task Record_batch_rejects_bad_envelopes_and_calls_engine_once_with_typed_operations()
    {
        await using var host = await Host.Create(configure: options => options.EnableRecordBatchMutations = true);
        var body = BatchBody(host);
        foreach (var invalid in new[]
        {
            body.Replace("\"patch\"", "1"), body.Replace("\"patch\"", "\"create\""),
            body.Replace("\"expectedRevision\":3,", ""), body.Replace("\"expectedRevision\":3", "\"expectedRevision\":0"),
            body.Replace("\"operation\":\"delete\"", "\"operation\":\"delete\",\"changes\":[]"),
            body.Replace("\"schemaVersion\":7", "\"schemaVersion\":7,\"schemaVersion\":8"),
            body.Replace("11111111-2222-3333-4444-555555555555", host.Engine.Record.Id.ToString("D")),
        })
        {
            using var invalidResponse = await host.Post(BatchMutationsPath, invalid);
            Assert.Equal(HttpStatusCode.BadRequest, invalidResponse.StatusCode);
        }
        using var query = await host.Post(BatchMutationsPath + "?retry=true", body);
        Assert.Equal(HttpStatusCode.BadRequest, query.StatusCode);
        var tooMany = JsonSerializer.Serialize(new
        {
            schemaVersion = 1,
            operations = Enumerable.Range(0, ListRecordBatchRequest.MaxOperations + 1)
                .Select(_ => new { recordId = Guid.NewGuid(), expectedRevision = 1, operation = "delete" })
        });
        using var limited = await host.Post(BatchMutationsPath, tooMany);
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, limited.StatusCode);
        Assert.Null(host.Engine.LastRecordBatch);

        using var accepted = await host.Post(BatchMutationsPath, body);
        Assert.Equal(HttpStatusCode.OK, accepted.StatusCode);
        Assert.True(accepted.Headers.CacheControl!.NoStore);
        var (actor, workspace, list, request) = host.Engine.LastRecordBatch!.Value;
        Assert.Equal(("issuer:reader", host.Engine.Workspace, host.Engine.Definition.Id), (actor.Subject, workspace, list));
        Assert.Equal(7, request.SchemaVersion);
        Assert.Equal(ListRecordBatchOperationKind.Patch, request.Operations[0].Operation);
        Assert.Equal(3, request.Operations[0].ExpectedRevision);
        Assert.Equal("new value", Assert.Single(request.Operations[0].Changes!).Value!.GetValue<string>());
        Assert.Equal(ListRecordBatchOperationKind.Delete, request.Operations[1].Operation);
        Assert.Null(request.Operations[1].Changes);
        using var result = JsonDocument.Parse(await accepted.Content.ReadAsStringAsync());
        Assert.Equal("patch", result.RootElement.GetProperty("operations")[0].GetProperty("operation").GetString());
        Assert.Equal(4, result.RootElement.GetProperty("operations")[0].GetProperty("revision").GetInt64());
        Assert.Equal("delete", result.RootElement.GetProperty("operations")[1].GetProperty("operation").GetString());
        Assert.Equal(1, host.Engine.RecordBatchCalls);
    }

    private static string BatchBody(Host host) => $$"""
        {"schemaVersion":7,"operations":[
          {"recordId":"{{host.Engine.Record.Id}}","expectedRevision":3,"operation":"patch",
           "changes":[{"fieldId":"{{host.Engine.Text}}","value":"new value"}]},
          {"recordId":"11111111-2222-3333-4444-555555555555","expectedRevision":5,"operation":"delete"}
        ]}
        """;

    private sealed partial class FakeEngine : IListRecordBatchMutations
    {
        public (ListActor Actor, Guid Workspace, Guid List, ListRecordBatchRequest Request)? LastRecordBatch { get; private set; }
        public int RecordBatchCalls { get; private set; }

        public Task<ListRecordBatchResult> ApplyRecordBatchAsync(ListActor actor, Guid workspaceId, Guid listId,
            ListRecordBatchRequest request, CancellationToken ct = default)
        {
            LastRecordBatch = (actor, workspaceId, listId, request);
            RecordBatchCalls++;
            return Task.FromResult(new ListRecordBatchResult(request.SchemaVersion, request.Operations.Select(operation =>
                new ListRecordBatchItem(operation.RecordId, operation.Operation, operation.ExpectedRevision + 1)).ToArray()));
        }
    }
}
