using System.Globalization;
using System.Reflection;
using System.Text.Json.Nodes;

namespace CellBridge.Lists.Tests;

public sealed class ListSummaryTests
{
    [Fact]
    public async Task Sum_preserves_values_beyond_Int64_and_Decimal()
    {
        var integer = Field(ListFieldType.Integer);
        var number = Field(ListFieldType.Decimal);
        var (engine, stub) = Create(integer, number);
        for (var index = 0; index < 8; index++)
            stub.Add(new() { [integer.Id.ToString()] = long.MaxValue, [number.Id.ToString()] = 9999999999999999999999999999m });
        stub.Add(new() { [number.Id.ToString()] = 0.000000000001m });
        var result = await stub.Run(engine,
            [new(integer.Id, ListSummaryOperator.Sum), new(number.Id, ListSummaryOperator.Sum),
             new(number.Id, ListSummaryOperator.Min), new(number.Id, ListSummaryOperator.Max)]);

        Assert.Equal(9, result.Global.RecordCount);
        Assert.Equal(["73786976294838206456", "79999999999999999999999999992.000000000001",
            "0.000000000001", "9999999999999999999999999999"], result.Global.Values);
        Assert.Empty(result.Groups);
    }

    [Theory]
    [InlineData("0", "0.000000000001", "0")]
    [InlineData("0.000000000001", "0.000000000002", "0.000000000002")]
    [InlineData("-0.000000000001", "-0.000000000002", "-0.000000000002")]
    [InlineData("0", "-0.000000000001", "0")]
    [InlineData("-1.2", "1.4", "0.1")]
    public async Task Average_rounds_midpoints_to_even_in_both_directions(string first, string second, string expected)
    {
        var number = Field(ListFieldType.Decimal);
        var (engine, stub) = Create(number);
        stub.Add(new() { [number.Id.ToString()] = JsonNode.Parse(first) });
        stub.Add(new() { [number.Id.ToString()] = JsonNode.Parse(second) });
        stub.Add(new() { [number.Id.ToString()] = null });
        var result = await stub.Run(engine, [new(number.Id, ListSummaryOperator.Average)]);
        Assert.Equal(expected, Assert.Single(result.Global.Values));
        Assert.Equal(3, result.Global.RecordCount);
    }

    [Fact]
    public async Task Count_nonempty_distinguishes_empty_values_from_false_zero_and_whitespace()
    {
        var text = Field(ListFieldType.Text);
        var boolean = Field(ListFieldType.Boolean);
        var duration = Field(ListFieldType.Duration);
        var selections = Field(ListFieldType.MultipleChoice) with { Choices = [new("choice", "Label")] };
        var (engine, stub) = Create(text, boolean, duration, selections);
        stub.Add(new() { [text.Id.ToString()] = "", [boolean.Id.ToString()] = false,
            [duration.Id.ToString()] = 0, [selections.Id.ToString()] = new JsonArray() });
        stub.Add(new() { [text.Id.ToString()] = " ", [selections.Id.ToString()] = new JsonArray(JsonValue.Create("choice")) });
        stub.Add(new() { [text.Id.ToString()] = null, [boolean.Id.ToString()] = null });
        stub.Add(new());
        var measures = new[] { text, boolean, duration, selections }.Select(field =>
            new ListSummaryMeasure(field.Id, ListSummaryOperator.CountNonEmpty)).ToArray();
        var result = await stub.Run(engine, measures, boolean.Id);
        Assert.Equal(["1", "1", "1", "1"], result.Global.Values);
        Assert.Equal([null, "false"], result.Groups.Select(group => group.Key));
        Assert.Equal([3, 1], result.Groups.Select(group => group.Summary.RecordCount));
        stub.Records.Clear();
        var empty = await stub.Run(engine, [.. measures, new(duration.Id, ListSummaryOperator.Sum)], boolean.Id);
        Assert.Equal(0, empty.Global.RecordCount);
        Assert.Equal(["0", "0", "0", "0", null], empty.Global.Values);
        Assert.Empty(empty.Groups);
    }

    [Fact]
    public async Task Timestamp_grouping_uses_UTC_days_and_enforces_group_limit_including_null()
    {
        var timestamp = Field(ListFieldType.Timestamp);
        var (engine, stub) = Create(timestamp);
        var start = new DateOnly(2026, 1, 1);
        for (var index = 0; index < ListSummaries.MaxGroups - 1; index++)
            stub.Add(new() { [timestamp.Id.ToString()] = Day(index) + "T23:59:59.9999999Z" });
        stub.Add(new() { [timestamp.Id.ToString()] = Day(0) + "T00:00:00Z" });
        stub.Add(new());
        var result = await stub.Run(engine, [], timestamp.Id);
        Assert.Equal(ListSummaries.MaxGroups, result.Groups.Count);
        Assert.Null(result.Groups[0].Key);
        Assert.Equal(Day(0), result.Groups[1].Key);
        Assert.Equal(2, result.Groups[1].Summary.RecordCount);
        stub.Add(new() { [timestamp.Id.ToString()] = Day(ListSummaries.MaxGroups - 1) + "T00:00:00Z" });
        var exceeded = await Assert.ThrowsAsync<ListException>(() => stub.Run(engine, [], timestamp.Id));
        Assert.Equal(ListFailure.Limit, exceeded.Failure);

        string Day(int offset) => start.AddDays(offset).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
    }

    [Fact]
    public async Task Record_limit_accepts_exact_bound_and_rejects_an_extra_page()
    {
        var (engine, stub) = Create();
        for (var index = 0; index < ListSummaries.MaxRecords; index++) stub.Add(new());
        Assert.Equal(ListSummaries.MaxRecords, (await stub.Run(engine, [])).Global.RecordCount);
        stub.Add(new());
        var exceeded = await Assert.ThrowsAsync<ListException>(() => stub.Run(engine, []));
        Assert.Equal(ListFailure.Limit, exceeded.Failure);
    }

    [Theory]
    [InlineData("repeat", ListFailure.Conflict)]
    [InlineData("cursor", ListFailure.Conflict)]
    [InlineData("anchor", ListFailure.Conflict)]
    [InlineData("schema", ListFailure.Conflict)]
    [InlineData("lifecycle", ListFailure.Conflict)]
    [InlineData("version", ListFailure.Conflict)]
    [InlineData("revoked", ListFailure.NotFound)]
    public async Task Summary_fails_closed_if_traversal_is_inconsistent(string change, ListFailure failure)
    {
        var (engine, stub) = Create();
        stub.Add(new());
        stub.Add(new());
        var first = stub.Records.OrderBy(record => record.Id).First();
        stub.AlterPage = (query, page) => change switch
        {
            "repeat" when query.AfterRecordId is not null => page with { Records = [first] },
            "cursor" when query.AfterRecordId is null => page with { NextRecordId = Guid.NewGuid() },
            "anchor" when query.AfterRecordId is not null => throw new ListException(ListFailure.Validation, "Cursor not found."),
            "schema" => page with { SchemaVersion = 2 },
            "lifecycle" => page with { LifecycleVersion = 2 },
            _ => page
        };
        if (change == "version") stub.Version = () => (stub.Queries > 0 ? 2 : 1).ToString(CultureInfo.InvariantCulture);
        if (change == "revoked") stub.Version = () => stub.Queries > 0
            ? throw new ListException(ListFailure.NotFound, "Read access removed.") : "1";
        var error = await Assert.ThrowsAsync<ListException>(() => stub.Run(engine, [], limits: new() { MaxPageSize = 1 }));
        Assert.Equal(failure, error.Failure);
    }

    [Fact]
    public async Task Version_tracking_is_required()
    {
        var engine = DispatchProxy.Create<IListEngine, EngineStub>();
        var error = await Assert.ThrowsAsync<ListException>(() =>
            engine.SummarizeAsync(new("test:reader"), Guid.NewGuid(), Guid.NewGuid(), new(1, new(), [])));
        Assert.Equal(ListFailure.NotSupported, error.Failure);
    }

    private static ListField Field(ListFieldType type) => new(Guid.NewGuid(), type.ToString(), type);

    private static (IListEngine Engine, EngineStub Stub) Create(params ListField[] fields)
    {
        var engine = DispatchProxy.Create<IVersionedEngine, EngineStub>();
        var stub = (EngineStub)(object)engine;
        stub.Definition = new(Guid.NewGuid(), Guid.NewGuid(), "Projects", 1, fields) { LifecycleVersion = 1 };
        return (engine, stub);
    }

    public interface IVersionedEngine : IListEngine, IListExportVersionProvider;

    public class EngineStub : DispatchProxy
    {
        internal ListDefinition Definition { get; set; } = null!;
        internal List<ListRecord> Records { get; } = [];
        internal int Queries { get; private set; }
        internal Func<ListQuery, RecordPage, RecordPage>? AlterPage { get; set; }
        internal Func<string> Version { get; set; } = () => "1";
        private readonly ListActor actor = new("test:reader");

        internal void Add(JsonObject values) => Records.Add(new(Guid.NewGuid(), Definition.WorkspaceId,
            Definition.Id, 1, 1, Records.Count + 1, values, DateTimeOffset.UtcNow, DateTimeOffset.UtcNow,
            actor.Subject, actor.Subject));

        internal Task<ListSummaryResult> Run(IListEngine engine, IReadOnlyList<ListSummaryMeasure> measures,
            Guid? group = null, ListLimits? limits = null) =>
            engine.SummarizeAsync(actor, Definition.WorkspaceId, Definition.Id, new(1, new(Limit: 1), measures, group), limits);

        protected override object Invoke(MethodInfo? method, object?[]? args)
        {
            Assert.Equal(actor, args![0]);
            Assert.Equal(Definition.WorkspaceId, args[1]);
            Assert.Equal(Definition.Id, args[2]);
            return method!.Name switch
            {
                nameof(IListExportVersionProvider.GetExportVersionAsync) => Task.FromResult(Version()),
                nameof(IListEngine.GetListAsync) => Task.FromResult(Definition),
                nameof(IListEngine.QueryAsync) => Task.FromResult(Page((ListQuery)args[3]!)),
                _ => throw new NotSupportedException(method.Name)
            };
        }

        private RecordPage Page(ListQuery query)
        {
            Queries++;
            var page = ListQueryEvaluator.Query(Definition, Records, query, new()) with { LifecycleVersion = 1 };
            return AlterPage?.Invoke(query, page) ?? page;
        }
    }
}
