using System.Text.Json.Nodes;
using CellBridge.Lists;
using Xunit;

namespace CellBridge.Lists.Tests;

public static partial class ListsFieldConstraintsScenario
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

    private static async Task Fails(ListFailure failure, Func<Task> operation) =>
        Assert.Equal(failure, (await Assert.ThrowsAsync<ListException>(operation)).Failure);
}
