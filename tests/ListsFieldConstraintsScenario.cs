using System.Text.Json.Nodes;
using CellBridge.Lists;
using Xunit;

namespace CellBridge.Lists.Tests;

public static class ListsFieldConstraintsScenario
{
    public static async Task VerifyDefaultsAsync(IListEngine engine, ListActor actor, Guid workspace)
    {
        var invalid = new ListField(Guid.NewGuid(), "Invalid", ListFieldType.Choice, Choices: [null!], DefaultValue: "a");
        await Fails(ListFailure.Validation, () => engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Invalid", [invalid])));

        var title = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text, Required: true, DefaultValue: "new");
        var flag = new ListField(Guid.NewGuid(), "Flag", ListFieldType.Boolean, DefaultValue: false);
        var decimalField = new ListField(Guid.NewGuid(), "Value", ListFieldType.Decimal,
            DefaultValue: JsonNode.Parse("0e-20000"));
        var flagKey = flag.Id.ToString("D");
        var list = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Defaults", [title, flag, decimalField]));
        var request = new CreateRecordRequest(Guid.NewGuid(), 1, new() { [flagKey] = null });
        var created = await engine.CreateRecordAsync(actor, workspace, list.Id, request);
        var original = await engine.GetRecordAsync(actor, workspace, list.Id, created.Id);
        Assert.Equal("new", original.Values[title.Id.ToString("D")]!.GetValue<string>());
        Assert.Equal(0m, original.Values[decimalField.Id.ToString("D")]!.GetValue<decimal>());
        Assert.Null(original.Values[flagKey]);
        Assert.True(original.Values.ContainsKey(flagKey));
        Assert.Single(request.Values);
        await Fails(ListFailure.Validation, () => engine.CreateRecordAsync(actor, workspace, list.Id,
            new(Guid.NewGuid(), 1, new() { [title.Id.ToString("D")] = null })));

        var removed = await engine.UpdateRecordAsync(actor, workspace, list.Id, created.Id,
            new(1, 1, [new(flag.Id, Remove: true)]));
        Assert.False(removed.Values.ContainsKey(flagKey));
        await engine.PublishSchemaAsync(actor, workspace, list.Id,
            new(1, list.Name, [title with { DefaultValue = null }, flag with { DefaultValue = true }, decimalField]));
        Assert.Equal(created with { Replayed = true }, await engine.CreateRecordAsync(actor, workspace, list.Id, request));
        await Fails(ListFailure.Conflict, () => engine.CreateRecordAsync(actor, workspace, list.Id,
            request with { Values = (JsonObject)original.Values.DeepClone() }));

        var restored = await ((IListRecordHistory)engine).RestoreRecordAsync(actor, workspace, list.Id, created.Id, new(2, 2, 2));
        Assert.False(restored.Values.ContainsKey(flagKey));
        var subsequent = await engine.CreateRecordAsync(actor, workspace, list.Id,
            new(Guid.NewGuid(), 2, new() { [title.Id.ToString("D")] = "supplied" }));
        var next = await engine.GetRecordAsync(actor, workspace, list.Id, subsequent.Id);
        Assert.True(next.Values[flagKey]!.GetValue<bool>());
    }

    public static async Task VerifyUniqueValuesAsync(IListEngine engine, ListActor actor, Guid workspace)
    {
        var title = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text, MaxLength: 80);
        var code = new ListField(Guid.NewGuid(), "Code", ListFieldType.Text, MaxLength: 256, Unique: true);
        var key = code.Id.ToString("D");
        var list = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Stock", [title]));
        var old = await engine.CreateRecordAsync(actor, workspace, list.Id, new(Guid.NewGuid(), 1, new()));
        await Fails(ListFailure.Validation, () => engine.PublishSchemaAsync(actor, workspace, list.Id,
            new(1, list.Name, [title with { Unique = true }])));
        await engine.PublishSchemaAsync(actor, workspace, list.Id, new(1, list.Name, [title, code]));
        await Fails(ListFailure.Validation, () => engine.PublishSchemaAsync(actor, workspace, list.Id,
            new(2, list.Name, [title, code with { Unique = false }])));
        Assert.False((await ReadAsync(old.Id)).Values.ContainsKey(key));

        var requests = new[] { Request("SKU"), Request("SKU") };
        var attempts = await Task.WhenAll(requests.Select(async request =>
        {
            try { return await engine.CreateRecordAsync(actor, workspace, list.Id, request); }
            catch (ListException exception) when (exception.Failure == ListFailure.Conflict) { return null; }
        }));
        var winner = Assert.Single(attempts.OfType<CreateRecordResult>());
        var losingRequest = requests.Single(request => request.Id != winner.Id);
        Assert.Equal(2, (await engine.QueryAsync(actor, workspace, list.Id, new ListQuery())).Records.Count);

        await Fails(ListFailure.Validation, () => engine.CreateRecordAsync(actor, workspace, list.Id, Request("a\nb")));
        await CreateAsync("sku");
        var padded = await CreateAsync("SKU ");
        var matches = await engine.QueryAsync(actor, workspace, list.Id, new([new(code.Id, FilterOperator.Contains, " ")]));
        Assert.Equal(padded.Id, Assert.Single(matches.Records).Id);
        await CreateAsync(new string('漢', 256));
        await CreateAsync(null);
        await CreateAsync(null);
        var otherList = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Other", [code]));
        await engine.CreateRecordAsync(actor, workspace, otherList.Id, Request("SKU") with { SchemaVersion = 1 });
        await Fails(ListFailure.Conflict, () => PatchAsync(padded.Id, 1, "SKU"));
        Assert.Equal("SKU ", (await ReadAsync(padded.Id)).Values[key]!.GetValue<string>());

        await engine.DeleteRecordAsync(actor, workspace, list.Id, winner.Id, 1);
        var next = await engine.CreateRecordAsync(actor, workspace, list.Id, losingRequest);
        var retry = await engine.CreateRecordAsync(actor, workspace, list.Id, requests.Single(request => request.Id == winner.Id));
        Assert.True(retry.Replayed);
        await Fails(ListFailure.Conflict, () => RestoreAsync(winner.Id, 1, 2));
        var batch = (IListRecordBatchMutations)engine;
        await Fails(ListFailure.Conflict, () => batch.ApplyRecordBatchAsync(actor, workspace, list.Id, new(2,
            [new(old.Id, 1, ListRecordBatchOperationKind.Patch, [new(code.Id, "temporary")]),
             new(next.Id, 1, ListRecordBatchOperationKind.Patch, [new(code.Id, "SKU ")])])));
        Assert.False((await ReadAsync(old.Id)).Values.ContainsKey(key));
        await CreateAsync("temporary");
        await batch.ApplyRecordBatchAsync(actor, workspace, list.Id, new(2,
            [new(next.Id, 1, ListRecordBatchOperationKind.Delete),
             new(old.Id, 1, ListRecordBatchOperationKind.Patch, [new(code.Id, "SKU")])]));
        Assert.Equal("SKU", (await ReadAsync(old.Id)).Values[key]!.GetValue<string>());

        await engine.UpdateRecordAsync(actor, workspace, list.Id, old.Id, new(2, 2, [new(code.Id, Remove: true)]));
        Assert.Equal(3, (await RestoreAsync(winner.Id, 1, 2)).Revision);
        await PatchAsync(winner.Id, 3, "different");
        await PatchAsync(old.Id, 3, "SKU");
        await Fails(ListFailure.Conflict, () => RestoreAsync(winner.Id, 1, 4));
        Assert.Equal("different", (await ReadAsync(winner.Id)).Values[key]!.GetValue<string>());
        await PatchAsync(old.Id, 4, null);
        Assert.Equal("SKU", (await RestoreAsync(winner.Id, 1, 4)).Values[key]!.GetValue<string>());

        CreateRecordRequest Request(string? value) => new(Guid.NewGuid(), 2, new() { [key] = value });
        Task<CreateRecordResult> CreateAsync(string? value) => engine.CreateRecordAsync(actor, workspace, list.Id, Request(value));
        Task<ListRecord> ReadAsync(Guid id) => engine.GetRecordAsync(actor, workspace, list.Id, id);
        Task<ListRecord> PatchAsync(Guid id, long revision, string? value) =>
            engine.UpdateRecordAsync(actor, workspace, list.Id, id, new(revision, 2, [new(code.Id, value)]));
        Task<ListRecord> RestoreAsync(Guid id, long revision, long expected) =>
            ((IListRecordHistory)engine).RestoreRecordAsync(actor, workspace, list.Id, id, new(revision, expected, 2));
    }

    private static async Task Fails(ListFailure failure, Func<Task> operation) =>
        Assert.Equal(failure, (await Assert.ThrowsAsync<ListException>(operation)).Failure);
}
