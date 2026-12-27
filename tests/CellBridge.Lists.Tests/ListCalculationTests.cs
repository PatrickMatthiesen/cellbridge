using System.Reflection;
using System.Text.Json.Nodes;
using static CellBridge.Lists.ListCalculationOperator;
using Expression = CellBridge.Lists.ListCalculationExpression;

namespace CellBridge.Lists.Tests;

public sealed class ListCalculationTests
{
    [Fact]
    public async Task Projects_only_the_authorized_page_and_keeps_query_order_cursor_and_record_values()
    {
        var quantity = Field(ListFieldType.Integer);
        var price = Field(ListFieldType.Money, "DKK");
        var discount = Field(ListFieldType.Percentage);
        var (engine, stub) = Create(quantity, price, discount);
        var older = stub.Add(1, (quantity, 2), (price, 30m), (discount, 25m));
        var largest = stub.Add(2, (quantity, 4), (price, 100m), (discount, 12.5m));
        stub.AddHidden(2, (quantity, 6), (price, 1000m), (discount, 0m));
        stub.Add(2, (quantity, 1), (price, 1000m), (discount, 0m));

        Expression gross = new Expression.Binary(Multiply, new Expression.Field(quantity.Id), new Expression.Field(price.Id));
        Expression rate = new Expression.Field(discount.Id);
        var projection = stub.Projection(
            new("total", new Expression.Binary(Multiply, gross,
                new Expression.Binary(Subtract, new Expression.Constant(1m), rate))),
            new("rate", rate),
            new("ratio", new Expression.Binary(Divide, gross, new Expression.Field(price.Id))));
        var query = new ListQuery([new(quantity.Id, FilterOperator.GreaterOrEqual, 2)], quantity.Id, true, Limit: 1);
        var originalValues = largest.Values.DeepClone();

        var first = await stub.Run(engine, projection, query);
        Assert.Same(query, Assert.Single(stub.Queries));
        Assert.Equal(largest.Id, first.Page.NextRecordId);
        Assert.Same(largest, Assert.Single(first.Page.Records));
        Assert.True(JsonNode.DeepEquals(originalValues, largest.Values));
        Assert.Equal([new("total", "DKK"), new("rate", null), new("ratio", null)], first.Columns);
        AssertRow(first, largest, Value(350m), Value(0.125m), Value(4m));

        var next = query with { AfterRecordId = first.Page.NextRecordId };
        var second = await stub.Run(engine, projection, next);
        Assert.Same(next, stub.Queries[1]);
        Assert.Equal(2, stub.SchemaReads);
        Assert.Null(second.Page.NextRecordId);
        AssertRow(second, older, Value(45m), Value(0.25m), Value(2m));
    }

    [Fact]
    public async Task Distinguishes_missing_or_invalid_inputs_from_arithmetic_errors_per_cell()
    {
        var count = Field(ListFieldType.Integer);
        var divisor = Field(ListFieldType.Decimal);
        var percent = Field(ListFieldType.Percentage);
        var (engine, stub) = Create(count, divisor, percent);
        var absent = stub.Add(1, (count, null), (percent, 45m));
        var malformed = stub.Add(2, (count, JsonNode.Parse("1.5")), (divisor, new JsonObject()), (percent, "25"));
        var zero = stub.Add(2, (count, -5), (divisor, 0m), (percent, 101));
        var valid = stub.Add(2, (count, long.MaxValue), (divisor, 2.5m), (percent, 100));
        var projection = stub.Projection(
            new("ratio", new Expression.Binary(Divide, new Expression.Field(count.Id), new Expression.Field(divisor.Id))),
            new("percent", new Expression.Field(percent.Id)),
            new("only_divisor", new Expression.Field(divisor.Id)),
            new("overflow", new Expression.Binary(Add, new Expression.Constant(decimal.MaxValue), new Expression.Constant(1m))));
        var page = await stub.Run(engine, projection);

        var missing = new ListCalculatedCell(ListCalculationStatus.Missing);
        var invalid = new ListCalculatedCell(ListCalculationStatus.InvalidInput);
        var overflow = new ListCalculatedCell(ListCalculationStatus.Overflow);
        AssertRow(page, absent, missing, Value(0.45m), missing, overflow);
        AssertRow(page, malformed, invalid, invalid, invalid, overflow);
        AssertRow(page, zero, new(ListCalculationStatus.DivisionByZero), invalid, Value(0m), overflow);
        AssertRow(page, valid, Value(long.MaxValue / 2.5m), Value(1m), Value(2.5m), overflow);
        Assert.Equal(1, absent.SchemaVersion);
        Assert.Equal(2, page.Page.SchemaVersion);
    }

    [Fact]
    public async Task Money_arithmetic_preserves_currency_and_empty_pages_still_describe_calculated_columns()
    {
        var amount = Field(ListFieldType.Money, "DKK");
        var (engine, stub) = Create(amount);
        var money = new Expression.Field(amount.Id);
        var twice = new Expression.Binary(Add, money, money);
        var projection = stub.Projection(
            new("plus", twice),
            new("minus", new Expression.Binary(Subtract, money, twice)),
            new("half", new Expression.Binary(Divide, money, new Expression.Constant(2m))));
        var empty = await stub.Run(engine, projection);
        Assert.Equal(["DKK", "DKK", "DKK"], empty.Columns.Select(column => column.CurrencyCode));
        Assert.Empty(empty.Rows);

        var record = stub.Add(2, (amount, 12.35m));
        var page = await stub.Run(engine, projection);
        Assert.Equal(empty.Columns.ToArray(), page.Columns.ToArray());
        AssertRow(page, record, Value(24.70m), Value(-12.35m), Value(6.175m));
    }

    [Fact]
    public async Task Rejects_unknown_unsupported_or_incompatible_expressions_before_reading_records()
    {
        var dkk = Field(ListFieldType.Money, "DKK");
        var usd = Field(ListFieldType.Money, "USD");
        var text = Field(ListFieldType.Text);
        var duration = Field(ListFieldType.Duration);
        var (engine, stub) = Create(dkk, usd, text, duration);
        var price = new Expression.Field(dkk.Id);
        var foreignPrice = new Expression.Field(usd.Id);
        var scalar = new Expression.Constant(2);
        ListCalculationExpression[] invalid =
        [
            new Expression.Field(Guid.NewGuid()),
            new Expression.Field(text.Id),
            new Expression.Field(duration.Id),
            new Expression.Binary(Add, price, foreignPrice),
            new Expression.Binary(Subtract, scalar, price),
            new Expression.Binary(Multiply, price, price),
            new Expression.Binary(Divide, price, foreignPrice),
            new Expression.Binary(Divide, scalar, price),
            new Expression.Binary((ListCalculationOperator)99, scalar, scalar),
            new Expression.Binary(Add, null!, scalar),
        ];
        foreach (var expression in invalid)
        {
            var error = await Assert.ThrowsAsync<ListException>(() =>
                stub.Run(engine, stub.Projection(new ListCalculationColumn("result", expression))));
            Assert.Equal(ListFailure.Validation, error.Failure);
        }
        foreach (var badKey in new[] { "", "Upper", "1total", dkk.Id.ToString("D"), new string('a', 65) })
        {
            var error = await Assert.ThrowsAsync<ListException>(() =>
                stub.Run(engine, stub.Projection(new ListCalculationColumn(badKey, scalar))));
            Assert.Equal(ListFailure.Validation, error.Failure);
        }
        var duplicate = await Assert.ThrowsAsync<ListException>(() =>
            stub.Run(engine, stub.Projection(new("duplicate", scalar), new("duplicate", scalar))));
        Assert.Equal(ListFailure.Validation, duplicate.Failure);
        Assert.Empty(stub.Queries);
    }

    [Fact]
    public async Task Bounds_columns_depth_total_nodes_and_worst_case_page_work()
    {
        var (engine, stub) = Create();
        var constant = new Expression.Constant(1);
        Expression Tree(int depth)
        {
            if (depth == 1) return constant;
            var child = Tree(depth - 1);
            return new Expression.Binary(Add, child, child);
        }

        Expression Chain(int depth) => depth == 1 ? constant : new Expression.Binary(Add, Chain(depth - 1), constant);
        var atLimit = stub.Projection(new("tree", Tree(7)), new("extra", constant));
        var tooManyColumns = Enumerable.Range(0, ListCalculations.MaxColumns + 1)
            .Select(i => new ListCalculationColumn($"col_{i}", constant)).ToArray();
        (ListCalculationDefinition Projection, int PageSize)[] rejected =
        [
            (stub.Projection(tooManyColumns), 1),
            (stub.Projection(new ListCalculationColumn("tree", Chain(ListCalculations.MaxDepth + 1))), 1),
            (stub.Projection([.. atLimit.Columns, new("excess", constant)]), 1),
            (atLimit, ListCalculations.MaxNodeVisitsPerPage / ListCalculations.MaxNodes + 1),
            (stub.Projection(new ListCalculationColumn("scalar", constant)), ListCalculations.MaxPageSize + 1)
        ];
        foreach (var (projection, limit) in rejected)
        {
            var error = await Assert.ThrowsAsync<ListException>(() => stub.Run(engine, projection, new(Limit: limit)));
            Assert.Equal(ListFailure.Limit, error.Failure);
        }
        Assert.Empty(stub.Queries);

        stub.Add(2);
        var maxCost = await stub.Run(engine, atLimit, new(Limit: ListCalculations.MaxNodeVisitsPerPage / ListCalculations.MaxNodes));
        Assert.Equal([Value(64m), Value(1m)], Assert.Single(maxCost.Rows).Cells);
        var maxDepth = await stub.Run(engine, stub.Projection(new ListCalculationColumn("chain", Chain(ListCalculations.MaxDepth))));
        Assert.Equal(Value(8m), Assert.Single(Assert.Single(maxDepth.Rows).Cells));
    }

    [Theory]
    [InlineData("previous_version", ListFailure.Conflict, 0)]
    [InlineData("changed_schema", ListFailure.Conflict, 1)]
    [InlineData("restored_list", ListFailure.Conflict, 1)]
    [InlineData("denied_schema", ListFailure.NotFound, 0)]
    [InlineData("denied_query", ListFailure.Forbidden, 1)]
    [InlineData("wrong_schema_scope", ListFailure.Unavailable, 0)]
    [InlineData("wrong_record_scope", ListFailure.Unavailable, 1)]
    [InlineData("oversized_page", ListFailure.Unavailable, 1)]
    public async Task Rejects_stale_definitions_denied_reads_and_broken_page_contracts(string change, ListFailure failure,
        int queryCount)
    {
        var (engine, stub) = Create();
        var record = stub.Add(2);
        var projection = stub.Projection(new ListCalculationColumn("one", new Expression.Constant(1)));
        switch (change)
        {
            case "previous_version": projection = projection with { SchemaVersion = projection.SchemaVersion - 1 }; break;
            case "denied_schema": stub.SchemaError = new ListException(failure, "List not visible."); break;
            case "wrong_schema_scope": stub.ReadSchema = stub.Definition with { WorkspaceId = Guid.NewGuid() }; break;
            default:
                stub.AlterPage = page => change switch
                {
                    "changed_schema" => page with { SchemaVersion = page.SchemaVersion + 1 },
                    "restored_list" => page with { LifecycleVersion = page.LifecycleVersion + 1 },
                    "denied_query" => throw new ListException(failure, "Read access removed."),
                    "wrong_record_scope" => page with { Records = [record with { ListId = Guid.NewGuid() }] },
                    "oversized_page" => page with { Records = [record, record] },
                    _ => throw new InvalidOperationException()
                };
                break;
        }

        var error = await Assert.ThrowsAsync<ListException>(() => stub.Run(engine, projection, new(Limit: 1)));
        Assert.Equal(failure, error.Failure);
        Assert.Equal(queryCount, stub.Queries.Count);
    }

    [Fact]
    public async Task Passes_cancellation_to_both_reads_and_observes_it_after_the_query()
    {
        using var cancellation = new CancellationTokenSource();
        var (engine, stub) = Create();
        stub.ExpectedCancellation = cancellation.Token;
        stub.AlterPage = page =>
        {
            cancellation.Cancel();
            return page;
        };
        var projection = stub.Projection(new ListCalculationColumn("one", new Expression.Constant(1)));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => stub.Run(engine, projection, ct: cancellation.Token));
        Assert.Equal(1, stub.SchemaReads);
        Assert.Single(stub.Queries);
    }

    private static void AssertRow(ListCalculatedPage page, ListRecord record, params ListCalculatedCell[] cells) =>
        Assert.Equal(cells, Assert.Single(page.Rows, row => row.RecordId == record.Id).Cells);

    private static ListCalculatedCell Value(decimal value) => new(ListCalculationStatus.Value, value);

    private static ListField Field(ListFieldType type, string? currency = null) =>
        new(Guid.NewGuid(), currency ?? type.ToString(), type, CurrencyCode: currency);

    private static (IListEngine Engine, EngineStub Stub) Create(params ListField[] fields)
    {
        var engine = DispatchProxy.Create<IListEngine, EngineStub>();
        var stub = (EngineStub)(object)engine;
        stub.Definition = new(Guid.NewGuid(), Guid.NewGuid(), "Orders", 2, fields) { LifecycleVersion = 3 };
        return (engine, stub);
    }

    public class EngineStub : DispatchProxy
    {
        private readonly ListActor actor = new("test:reader", "test:tenant");
        private readonly List<(ListRecord Record, bool Visible)> records = [];
        internal ListDefinition Definition { get; set; } = null!;
        internal ListDefinition? ReadSchema { get; set; }
        internal ListException? SchemaError { get; set; }
        internal Func<RecordPage, RecordPage>? AlterPage { get; set; }
        internal CancellationToken ExpectedCancellation { get; set; }
        internal int SchemaReads { get; private set; }
        internal List<ListQuery> Queries { get; } = [];

        internal void AddHidden(long schemaVersion, params (ListField Field, JsonNode? Value)[] values) =>
            AddRecord(schemaVersion, values, false);

        internal ListRecord Add(long schemaVersion, params (ListField Field, JsonNode? Value)[] values) =>
            AddRecord(schemaVersion, values, true);

        private ListRecord AddRecord(long schemaVersion, (ListField Field, JsonNode? Value)[] values, bool visible)
        {
            var record = new ListRecord(Guid.NewGuid(), Definition.WorkspaceId, Definition.Id, schemaVersion, 1,
                records.Count + 1, new JsonObject(values.Select(entry =>
                    KeyValuePair.Create(entry.Field.Id.ToString("D"), entry.Value))), default, default, actor.Subject, actor.Subject);
            records.Add((record, visible));
            return record;
        }

        internal ListCalculationDefinition Projection(params ListCalculationColumn[] columns) =>
            new(Definition.WorkspaceId, Definition.Id, Definition.SchemaVersion, columns);

        internal Task<ListCalculatedPage> Run(IListEngine engine, ListCalculationDefinition projection,
            ListQuery? query = null, CancellationToken ct = default) =>
            engine.QueryCalculatedAsync(actor, projection, query ?? new(), ct);

        protected override object Invoke(MethodInfo? method, object?[]? args)
        {
            Assert.Same(actor, args![0]);
            Assert.Equal(Definition.WorkspaceId, args[1]);
            Assert.Equal(Definition.Id, args[2]);
            Assert.Equal(ExpectedCancellation, args[^1]);
            switch (method!.Name)
            {
                case nameof(IListEngine.GetListAsync):
                    SchemaReads++;
                    if (SchemaError is not null) throw SchemaError;
                    return Task.FromResult(ReadSchema ?? Definition);
                case nameof(IListEngine.QueryAsync):
                    var query = (ListQuery)args[3]!;
                    Queries.Add(query);
                    var visibleRecords = records.Where(entry => entry.Visible).Select(entry => entry.Record).ToArray();
                    var page = ListQueryEvaluator.Query(Definition, visibleRecords, query, new()) with
                    {
                        LifecycleVersion = Definition.LifecycleVersion
                    };
                    return Task.FromResult(AlterPage?.Invoke(page) ?? page);
                default: throw new NotSupportedException(method.Name);
            }
        }
    }
}
