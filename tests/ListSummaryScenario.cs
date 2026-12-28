using System.Text.Json.Nodes;
using CellBridge.Lists;

namespace CellBridge.Tests;

internal static class ListSummaryScenario
{
    public static async Task VerifyAsync(IListEngine engine, Guid workspace, ListActor owner)
    {
        var archive = Assert.IsAssignableFrom<IListArchive>(engine);
        var status = new ListField(Guid.NewGuid(), "Status", ListFieldType.Choice,
            Choices: [new("closed", "Closed"), new("open", "Open")]);
        var included = new ListField(Guid.NewGuid(), "Included", ListFieldType.Boolean);
        var budget = new ListField(Guid.NewGuid(), "Budget", ListFieldType.Money, CurrencyCode: "USD");
        var euroBudget = new ListField(Guid.NewGuid(), "Euro budget", ListFieldType.Money, CurrencyCode: "EUR");
        var list = await engine.CreateListAsync(owner, workspace, new(Guid.NewGuid(), "Projects", [status, included, budget, euroBudget]));
        var other = await engine.CreateListAsync(owner, workspace, new(Guid.NewGuid(), "Private", [status, included, budget]));
        var reader = new ListActor("summary:reader");
        await engine.SetMembershipAsync(owner, workspace, reader.Subject, true, false, false);
        await engine.SetListGrantAsync(owner, workspace, list.Id, reader.Subject, ListAccess.Read);
        await Insert(list.Id, true, "open", 9007199254740993.000000000001m, 4m);
        await Insert(list.Id, true, "open", 0m, null);
        await Insert(list.Id, true, "closed", 20.25m, 1m);
        await Insert(list.Id, true, null, null, null);
        await Insert(list.Id, false, "closed", 999m, 999m);
        await Insert(other.Id, true, "open", 999m, null);
        var query = new ListQuery([new(included.Id, FilterOperator.Equal, JsonValue.Create(true))],
            SortFieldId: budget.Id, Descending: true, Limit: 1);
        var request = new ListSummaryRequest(list.SchemaVersion, query,
            [new(budget.Id, ListSummaryOperator.Sum), new(euroBudget.Id, ListSummaryOperator.Sum),
             new(budget.Id, ListSummaryOperator.CountNonEmpty), new(budget.Id, ListSummaryOperator.Min)], status.Id);
        var limits = new ListLimits { MaxPageSize = 2 };
        var before = (await engine.GetAuditAsync(owner, workspace)).Select(e => e.Id).ToArray();
        await VerifyResult();
        Assert.Equal(before, (await engine.GetAuditAsync(owner, workspace)).Select(e => e.Id));
        await Failure(ListFailure.NotFound, () => engine.SummarizeAsync(reader, workspace, other.Id, request, limits));
        var unknownWorkspace = Guid.NewGuid();
        var readFailure = await Assert.ThrowsAsync<ListException>(() => engine.GetListAsync(reader, unknownWorkspace, list.Id));
        Assert.Contains(readFailure.Failure, new[] { ListFailure.Forbidden, ListFailure.NotFound });
        await Failure(readFailure.Failure, () => engine.SummarizeAsync(reader, unknownWorkspace, list.Id, request, limits));
        await Failure(ListFailure.Conflict, () => Read(request with { SchemaVersion = list.SchemaVersion + 1 }));

        await engine.SetListGrantAsync(owner, workspace, list.Id, reader.Subject, ListAccess.None);
        await Failure(ListFailure.NotFound, () => Read(request));
        await engine.SetListGrantAsync(owner, workspace, list.Id, reader.Subject, ListAccess.Read);

        var archived = await archive.ArchiveListAsync(owner, workspace, list.Id, new(list.SchemaVersion, list.LifecycleVersion));
        await Failure(ListFailure.NotFound, () => Read(request));
        await archive.RestoreListAsync(owner, workspace, list.Id, new(list.SchemaVersion, archived.LifecycleVersion));
        await VerifyResult();

        Task<ListSummaryResult> Read(ListSummaryRequest summary) => engine.SummarizeAsync(reader, workspace, list.Id, summary, limits);

        async Task VerifyResult()
        {
            var result = await Read(request);
            Assert.Equal(4, result.Global.RecordCount);
            Assert.Equal(["9007199254741013.250000000001", "5", "3", "0"], result.Global.Values);
            Assert.Equal(["USD", "EUR", null, "USD"], result.Columns.Select(column => column.CurrencyCode));
            Assert.Equal([null, "closed", "open"], result.Groups.Select(group => group.Key));
            Assert.Equal([1, 1, 2], result.Groups.Select(group => group.Summary.RecordCount));
            Assert.Equal([null, null, "0", null], result.Groups[0].Summary.Values);
            Assert.Equal(["20.25", "1", "1", "20.25"], result.Groups[1].Summary.Values);
            Assert.Equal(["9007199254740993.000000000001", "4", "2", "0"], result.Groups[2].Summary.Values);
        }

        Task<CreateRecordResult> Insert(Guid listId, bool include, string? choice, decimal? usd, decimal? eur)
        {
            var values = new JsonObject { [included.Id.ToString()] = include, [status.Id.ToString()] = choice };
            if (usd is not null) values[budget.Id.ToString()] = usd.Value;
            if (eur is not null) values[euroBudget.Id.ToString()] = eur.Value;
            return engine.CreateRecordAsync(owner, workspace, listId, new(Guid.NewGuid(), list.SchemaVersion, values));
        }

        static async Task Failure(ListFailure failure, Func<Task> invoke) =>
            Assert.Equal(failure, (await Assert.ThrowsAsync<ListException>(invoke)).Failure);
    }
}
