using System.Text.Json.Nodes;
using BenchmarkDotNet.Attributes;
using CellBridge.Lists;
using CellBridge.Lists.PostgreSql;

[MemoryDiagnoser]
public class PostgreSqlPagingBenchmarks
{
    [Params(false, true)] public bool Analyzed { get; set; }
    private BenchmarkDatabase database = null!;
    private PostgreSqlListEngine engine = null!;
    private ListQuery first = null!, second = null!;

    [GlobalSetup]
    public async Task Setup()
    {
        database = await BenchmarkDatabase.OpenAsync(
            BenchmarkConnections.Require(BenchmarkConnections.ListsAdmin),
            BenchmarkConnections.Require(BenchmarkConnections.ListsRuntime));
        await database.ResetListsAsync();
        engine = new(database.Runtime);
        await using (var control = database.Admin.CreateCommand(
            "ALTER TABLE cellbridge_lists.records SET (autovacuum_analyze_threshold=2147483647, autovacuum_analyze_scale_factor=0)"))
            await control.ExecuteNonQueryAsync();
        await ListBenchmarkInputs.PrepareAsync(database, engine, 1000);
        if (Analyzed)
        {
            await using var analyze = database.Admin.CreateCommand("ANALYZE cellbridge_lists.records");
            await analyze.ExecuteNonQueryAsync();
        }
        await using (var stats = database.Admin.CreateCommand(
            "SELECT count(*) FROM pg_stats WHERE schemaname='cellbridge_lists' AND tablename='records'"))
        {
            var hasStatistics = (long)(await stats.ExecuteScalarAsync())! > 0;
            if (hasStatistics != Analyzed)
                throw new InvalidDataException("PostgreSQL statistics state differs from the requested case.");
        }
        first = new([new(ListBenchmarkInputs.Counter, FilterOperator.GreaterOrEqual, JsonValue.Create(500))],
            ListBenchmarkInputs.Counter, Limit: 100);
        var page = await engine.QueryAsync(ListBenchmarkInputs.Actor, ListBenchmarkInputs.Workspace,
            ListBenchmarkInputs.List, first);
        ListBenchmarkInputs.VerifyPage(page, 500);
        second = first with { AfterRecordId = page.NextRecordId };
        ListBenchmarkInputs.VerifyPage(await engine.QueryAsync(ListBenchmarkInputs.Actor,
            ListBenchmarkInputs.Workspace, ListBenchmarkInputs.List, second), 600);
    }

    [Benchmark] public Task<RecordPage> FirstPage() => engine.QueryAsync(ListBenchmarkInputs.Actor,
        ListBenchmarkInputs.Workspace, ListBenchmarkInputs.List, first);
    [Benchmark] public Task<RecordPage> SecondPage() => engine.QueryAsync(ListBenchmarkInputs.Actor,
        ListBenchmarkInputs.Workspace, ListBenchmarkInputs.List, second);

    [GlobalCleanup]
    public async Task Cleanup()
    {
        if (database is not null)
        {
            ListBenchmarkInputs.VerifyPage(await engine.QueryAsync(ListBenchmarkInputs.Actor,
                ListBenchmarkInputs.Workspace, ListBenchmarkInputs.List, first), 500);
            ListBenchmarkInputs.VerifyPage(await engine.QueryAsync(ListBenchmarkInputs.Actor,
                ListBenchmarkInputs.Workspace, ListBenchmarkInputs.List, second), 600);
            await database.DisposeAsync();
        }
    }
}

[MemoryDiagnoser]
public class PostgreSqlListMutationBenchmarks
{
    private const int BatchSize = 16;
    [Params("create", "patch")] public string Operation { get; set; } = "";
    private BenchmarkDatabase? database;
    private PostgreSqlListEngine engine = null!;
    private readonly CreateRecordRequest[] creates = new CreateRecordRequest[BatchSize];
    private readonly UpdateRecordRequest[] patches = new UpdateRecordRequest[BatchSize];
    private readonly CreateRecordResult[] created = new CreateRecordResult[BatchSize];
    private readonly ListRecord[] patched = new ListRecord[BatchSize];
    private Dictionary<string, long> before = null!;

    [GlobalSetup]
    public async Task Setup()
    {
        database = await BenchmarkDatabase.OpenAsync(
            BenchmarkConnections.Require(BenchmarkConnections.ListsAdmin),
            BenchmarkConnections.Require(BenchmarkConnections.ListsRuntime));
        await database.ResetListsAsync();
        engine = new(database.Runtime);
        await PrepareFixtureAsync();
        before = await database.CountsAsync();
        await Batch();
        await VerifyAsync();
        await database.ResetListsAsync();
    }

    [IterationSetup]
    public void Prepare() => PrepareAsync().GetAwaiter().GetResult();

    private async Task PrepareAsync()
    {
        await database!.ResetListsAsync();
        await PrepareFixtureAsync();
        before = await database.CountsAsync();
    }

    private async Task PrepareFixtureAsync()
    {
        await ListBenchmarkInputs.PrepareAsync(database!, engine, Operation == "patch" ? BatchSize : 0);
        for (var i = 0; i < BatchSize; i++)
        {
            creates[i] = new(ListBenchmarkInputs.RecordId(i), 1, ListBenchmarkInputs.Values(i));
            patches[i] = new(1, 1, [new(ListBenchmarkInputs.Counter, JsonValue.Create(i + BatchSize))]);
        }
    }

    [Benchmark(OperationsPerInvoke = BatchSize)]
    public async Task Batch()
    {
        for (var i = 0; i < BatchSize; i++)
        {
            if (Operation == "create")
                created[i] = await engine.CreateRecordAsync(ListBenchmarkInputs.Actor,
                    ListBenchmarkInputs.Workspace, ListBenchmarkInputs.List, creates[i]);
            else
                patched[i] = await engine.UpdateRecordAsync(ListBenchmarkInputs.Actor,
                    ListBenchmarkInputs.Workspace, ListBenchmarkInputs.List,
                    ListBenchmarkInputs.RecordId(i), patches[i]);
        }
    }

    [IterationCleanup]
    public void Verify() => VerifyAsync().GetAwaiter().GetResult();

    private async Task VerifyAsync()
    {
        for (var i = 0; i < BatchSize; i++)
        {
            var record = await engine.GetRecordAsync(ListBenchmarkInputs.Actor,
                ListBenchmarkInputs.Workspace, ListBenchmarkInputs.List, ListBenchmarkInputs.RecordId(i));
            var counter = i + (Operation == "patch" ? BatchSize : 0);
            if (record.Revision != (Operation == "patch" ? 2 : 1) || record.SchemaVersion != 1 ||
                record.Number != i + 1 || record.Values[ListBenchmarkInputs.Counter.ToString("D")]!.GetValue<long>() != counter ||
                record.Values[ListBenchmarkInputs.PayloadField.ToString("D")]!.GetValue<string>() != ListBenchmarkInputs.Payload)
                throw new InvalidDataException("List mutation readback differs from the expected record.");
            if (Operation == "create" && (created[i].Replayed || created[i].Id != record.Id || created[i].Revision != 1))
                throw new InvalidDataException("List create replayed or returned an invalid result.");
            if (Operation == "patch" && patched[i].Revision != record.Revision)
                throw new InvalidDataException("List patch result differs from the stored record.");
        }
        var counts = await database!.CountsAsync();
        if (counts["cellbridge_lists.records"] != BatchSize ||
            counts["cellbridge_lists.create_receipts"] != BatchSize ||
            counts["cellbridge_lists.audit_events"] - before["cellbridge_lists.audit_events"] != BatchSize)
            throw new InvalidDataException("Unexpected list mutation row or receipt count.");
    }

    [GlobalCleanup]
    public async Task Cleanup()
    {
        if (database is not null) await database.DisposeAsync();
    }
}

[MemoryDiagnoser]
public class PostgreSqlListOperationsBenchmarks
{
    private const int BatchSize = 32;
    private BenchmarkDatabase? database;
    private PostgreSqlListEngine engine = null!;
    private Guid workspace;
    private Guid parentListId;
    private Guid childListId;
    private Guid titleField;
    private Guid amountField;
    private Guid refField;
    private Guid linkField;
    private Guid[] uniqueFields = [];
    private Guid[] batchRecordIds = [];
    private long[] batchRevisions = [];
    private Guid uniqueRecordId;
    private long uniqueRecordRev;
    private Guid historyRecordId;
    private Guid[] parentIds = [];
    private ReferenceLookup[] resourceLookups = [];
    private ListChangeCheckpoint changeCheckpoint = null!;
    private long iterationCounter;

    [GlobalSetup]
    public async Task Setup()
    {
        database = await BenchmarkDatabase.OpenAsync(
            BenchmarkConnections.Require(BenchmarkConnections.ListsAdmin),
            BenchmarkConnections.Require(BenchmarkConnections.ListsRuntime));
        await database.ResetListsAsync();
        engine = new(database.Runtime);
        workspace = ListBenchmarkInputs.Workspace;
        await PostgreSqlListSetup.RegisterWorkspaceAsync(database.Admin, workspace, "Operations benchmark", ListBenchmarkInputs.Actor.Subject);

        titleField = Guid.NewGuid();
        amountField = Guid.NewGuid();
        linkField = Guid.NewGuid();
        uniqueFields = Enumerable.Range(0, 5).Select(_ => Guid.NewGuid()).ToArray();

        var parentFields = new List<ListField>
        {
            new(titleField, "Title", ListFieldType.Text, Required: true),
            new(amountField, "Amount", ListFieldType.Integer),
            new(linkField, "DocLink", ListFieldType.Document),
        };
        for (var i = 0; i < uniqueFields.Length; i++)
            parentFields.Add(new(uniqueFields[i], $"Code{i}", ListFieldType.Text, MaxLength: 64, Unique: true));

        var parent = await engine.CreateListAsync(ListBenchmarkInputs.Actor, workspace,
            new(Guid.NewGuid(), "Parents", parentFields));
        parentListId = parent.Id;

        refField = Guid.NewGuid();
        var childTitle = Guid.NewGuid();
        var child = await engine.CreateListAsync(ListBenchmarkInputs.Actor, workspace,
            new(Guid.NewGuid(), "Children", [
                new(childTitle, "Title", ListFieldType.Text),
                new(amountField, "Amount", ListFieldType.Integer),
                new(refField, "Parent", ListFieldType.Reference, ReferenceListId: parentListId, ReferenceDisplayFieldId: titleField),
            ]));
        childListId = child.Id;

        batchRecordIds = new Guid[BatchSize];
        batchRevisions = new long[BatchSize];
        for (var i = 0; i < BatchSize; i++)
        {
            var values = new JsonObject
            {
                [titleField.ToString("D")] = $"Row {i}",
                [amountField.ToString("D")] = i * 10,
                [linkField.ToString("D")] = Guid.NewGuid().ToString("D"),
                [uniqueFields[0].ToString("D")] = $"b0-{i}",
                [uniqueFields[1].ToString("D")] = $"b1-{i}",
                [uniqueFields[2].ToString("D")] = $"b2-{i}",
            };
            var created = await engine.CreateRecordAsync(ListBenchmarkInputs.Actor, workspace, parentListId,
                new(Guid.NewGuid(), 1, values));
            batchRecordIds[i] = created.Id;
            batchRevisions[i] = created.Revision;
        }

        parentIds = batchRecordIds.Take(10).ToArray();
        resourceLookups = batchRecordIds.Take(25).Select(id => new ReferenceLookup(id, linkField)).ToArray();

        for (var i = 0; i < 50; i++)
        {
            await engine.CreateRecordAsync(ListBenchmarkInputs.Actor, workspace, childListId, new(Guid.NewGuid(), 1,
                new JsonObject
                {
                    [childTitle.ToString("D")] = $"Child {i}",
                    [amountField.ToString("D")] = i + 1,
                    [refField.ToString("D")] = parentIds[i % parentIds.Length].ToString("D"),
                }));
        }

        var uniqValues = new JsonObject { [titleField.ToString("D")] = "UniqueTarget" };
        for (var f = 0; f < uniqueFields.Length; f++)
            uniqValues[uniqueFields[f].ToString("D")] = $"u-init-{f}";
        var uniqRec = await engine.CreateRecordAsync(ListBenchmarkInputs.Actor, workspace, parentListId,
            new(Guid.NewGuid(), 1, uniqValues));
        uniqueRecordId = uniqRec.Id;
        uniqueRecordRev = uniqRec.Revision;

        var histRec = await engine.CreateRecordAsync(ListBenchmarkInputs.Actor, workspace, parentListId,
            new(Guid.NewGuid(), 1, new JsonObject { [titleField.ToString("D")] = "Hist 0" }));
        historyRecordId = histRec.Id;
        for (var r = 1; r <= 24; r++)
            await engine.UpdateRecordAsync(ListBenchmarkInputs.Actor, workspace, parentListId, historyRecordId,
                new(r, 1, [new(titleField, JsonValue.Create($"Hist {r}"))]));

        changeCheckpoint = (await engine.ReadListChangesAsync(ListBenchmarkInputs.Actor, workspace, childListId)).Checkpoint!;
    }

    [Benchmark]
    public async Task<ListRecordBatchResult> ApplyRecordBatch32WithUniqueFields()
    {
        var tag = Interlocked.Increment(ref iterationCounter);
        var ops = new ListRecordBatchOperation[BatchSize];
        for (var i = 0; i < BatchSize; i++)
        {
            ops[i] = new(batchRecordIds[i], batchRevisions[i], ListRecordBatchOperationKind.Patch,
            [
                new(uniqueFields[0], JsonValue.Create($"b0-{tag}-{i}")),
                new(uniqueFields[1], JsonValue.Create($"b1-{tag}-{i}")),
                new(uniqueFields[2], JsonValue.Create($"b2-{tag}-{i}")),
            ]);
        }
        var result = await engine.ApplyRecordBatchAsync(ListBenchmarkInputs.Actor, workspace, parentListId, new(1, ops));
        for (var i = 0; i < BatchSize; i++) batchRevisions[i] = result.Operations[i].Revision;
        return result;
    }

    [Benchmark]
    public async Task<ListRecord> Update5UniqueFields()
    {
        var tag = Interlocked.Increment(ref iterationCounter);
        var changes = uniqueFields.Select((f, idx) => new FieldChange(f, JsonValue.Create($"u-{tag}-{idx}"))).ToArray();
        var updated = await engine.UpdateRecordAsync(ListBenchmarkInputs.Actor, workspace, parentListId, uniqueRecordId,
            new(uniqueRecordRev, 1, changes));
        uniqueRecordRev = updated.Revision;
        return updated;
    }

    [Benchmark]
    public Task<IReadOnlyList<ListResourceLinkResolution>> ResolveResourceLinks25() =>
        engine.ResolveResourceLinksAsync(ListBenchmarkInputs.Actor, workspace, parentListId, resourceLookups,
            new StaticLinkResolver());

    [Benchmark]
    public Task<RecordHistoryPage> ReadRecordHistory25() =>
        engine.GetRecordHistoryAsync(ListBenchmarkInputs.Actor, workspace, parentListId, historyRecordId);

    [Benchmark]
    public Task<ListSummaryResult> Summarize50Rows() =>
        engine.SummarizeAsync(ListBenchmarkInputs.Actor, workspace, childListId,
            new(1, new([], Limit: 50), [new(amountField, ListSummaryOperator.Sum), new(amountField, ListSummaryOperator.Average)]));

    [Benchmark]
    public Task<ListRollupResult> ComputeRollups10Parents50Children() =>
        engine.RollupAsync(ListBenchmarkInputs.Actor, workspace, childListId,
            new(1, 1, refField, parentIds, new([], Limit: 50), [new(amountField, ListSummaryOperator.Sum), new(amountField, ListSummaryOperator.Average)]));

    [Benchmark]
    public Task<ListChangePage> ReadListChanges() =>
        engine.ReadListChangesAsync(ListBenchmarkInputs.Actor, workspace, childListId, changeCheckpoint);

    [GlobalCleanup]
    public async Task Cleanup()
    {
        if (database is not null) await database.DisposeAsync();
    }

    private sealed class StaticLinkResolver : IListResourceLinkResolver
    {
        public ValueTask<IReadOnlyList<ListResourceLinkLabel>> ResolveAsync(ListResourceLinkScope scope,
            IReadOnlyList<ListResourceLinkTarget> targets, CancellationToken ct = default) =>
            ValueTask.FromResult<IReadOnlyList<ListResourceLinkLabel>>(
                targets.Select(t => new ListResourceLinkLabel(scope, t, $"Doc {t.ResourceId:N}")).ToArray());
    }
}

internal static class ListBenchmarkInputs
{
    public static readonly Guid Workspace = Guid.Parse("bb000000-0000-0000-0000-000000000001");
    public static readonly Guid List = Guid.Parse("bb000000-0000-0000-0000-000000000002");
    public static readonly Guid Title = Guid.Parse("ba000000-0000-0000-0000-000000000001");
    public static readonly Guid Counter = Guid.Parse("ba000000-0000-0000-0000-000000000002");
    public static readonly Guid PayloadField = Guid.Parse("ba000000-0000-0000-0000-000000000003");
    public static readonly ListActor Actor = new("benchmark:integration");
    public static readonly string Payload = new('x', 1024);

    public static JsonObject Values(int counter) => new()
    {
        [Title.ToString("D")] = "Prepared record", [Counter.ToString("D")] = counter,
        [PayloadField.ToString("D")] = Payload
    };

    public static Guid RecordId(int index) => Guid.Parse($"bc000000-0000-0000-0000-{index + 1:000000000000}");

    public static async Task PrepareAsync(BenchmarkDatabase database, PostgreSqlListEngine engine, int records)
    {
        await PostgreSqlListSetup.RegisterWorkspaceAsync(database.Admin, Workspace, "Provider benchmark", Actor.Subject);
        await engine.CreateListAsync(Actor, Workspace, new(List, "Provider benchmark", [
            new(Title, "Title", ListFieldType.Text), new(Counter, "Counter", ListFieldType.Integer),
            new(PayloadField, "Payload", ListFieldType.Text)]));
        for (var i = 0; i < records; i++)
        {
            var result = await engine.CreateRecordAsync(Actor, Workspace, List,
                new(RecordId(i), 1, Values(i)));
            if (result.Replayed || result.Revision != 1)
                throw new InvalidDataException("List preparation failed to create a record.");
        }
    }

    public static void VerifyPage(RecordPage page, int start)
    {
        if (page.SchemaVersion != 1 || page.Records.Count != 100 || page.NextRecordId != RecordId(start + 99))
            throw new InvalidDataException("Page shape or cursor differs from the expected result.");
        for (var i = 0; i < page.Records.Count; i++)
        {
            var record = page.Records[i];
            if (record.Id != RecordId(start + i) || record.Revision != 1 ||
                record.Values[Counter.ToString("D")]!.GetValue<long>() != start + i ||
                record.Values[PayloadField.ToString("D")]!.GetValue<string>() != Payload)
                throw new InvalidDataException("Page contains an unexpected record.");
        }
    }
}
