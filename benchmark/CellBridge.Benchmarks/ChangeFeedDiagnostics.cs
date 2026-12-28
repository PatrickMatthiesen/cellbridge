using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.Json.Nodes;
using CellBridge.AspNetCore;
using CellBridge.Lists;
using CellBridge.Lists.PostgreSql;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;
using CellBridge.TestFixtures;
using CellBridge.TestInfrastructure;
using Npgsql;

internal static class ChangeFeedDiagnostics
{
    private const int Warmup = 48;
    private const int Samples = 300;
    private const int WritesPerBlock = 40;
    private const int UnrelatedWrites = 500;
    private static readonly TimeSpan PollInterval = TimeSpan.FromMilliseconds(200);
    private static readonly TimeSpan WriteInterval = TimeSpan.FromMilliseconds(50);
    private static readonly CellBridgeActor DocumentOwner = new(new("bench:owner", "owner", "Owner"), CanCreate: true);
    private static readonly CellBridgeActor DocumentReader = new(new("bench:reader", "reader", "Reader"));
    private static readonly ListActor ListOwner = new("bench:owner");
    private static readonly ListActor ListReader = new("bench:reader");

    public static async Task RunAsync()
    {
        using var deadline = new CancellationTokenSource(TimeSpan.FromMinutes(8));
        var ct = deadline.Token;
        await using var environment = await PostgreSqlEnvironment.StartAsync(ct, initializeListsRuntime: true);
        await using var documents = CreateDataSource(environment.ConnectionString);
        await using var listAdmin = NpgsqlDataSource.Create(environment.ListsConnectionString);
        await using var listRuntime = CreateDataSource(environment.ListsRuntimeConnectionString!);
        await using (var version = documents.CreateCommand("SHOW server_version"))
            Console.WriteLine($"{RuntimeInformation.FrameworkDescription}, {RuntimeInformation.OSDescription}, " +
                $"PostgreSQL {await version.ExecuteScalarAsync(ct)}, Npgsql {typeof(NpgsqlConnection).Assembly.GetName().Version}");
        Console.WriteLine($"Read samples per case: {Samples} after {Warmup} warmups. Times in ms.");
        Console.WriteLine("Counts include explicit Npgsql commands and batches, with each batch counted once.");

        var service = new CellBridgeDocumentService(new(new PostgreSqlStateStore(documents), new PostgreSqlContentStore(documents)));
        var engine = new PostgreSqlListEngine(listRuntime);
        var field = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text);
        var packages = Enumerable.Range(0, 51).Select(i => MinimalDocx.Create($"Revision {i:000}")).ToArray();
        Console.WriteLine($"DOCX package sizes: {packages.Min(p => p.Length)} to {packages.Max(p => p.Length)} bytes.");

        var document = await NewDocumentAsync("reads");
        var documentStart = (await ReadDocumentAsync(document)).Checkpoint!;
        for (int i = 1; i < packages.Length - 1; i++) await SaveAsync(document, i);
        var documentLast = (await ReadDocumentAsync(document)).Checkpoint!;
        await SaveAsync(document, 50);
        var documentEnd = (await ReadDocumentAsync(document)).Checkpoint!;
        await MeasureReadsAsync(new (string, Func<Task>)[]
        {
            ("doc metadata", async () => Check((await service.GetDocumentMetadataAsync(document, DocumentReader, ct)).ResourceId == document)),
            ("doc baseline", () => CheckDocumentAsync(null, 0)),
            ("doc idle", () => CheckDocumentAsync(documentEnd, 0)),
            ("doc 1", () => CheckDocumentAsync(documentLast, 1)),
            ("doc 50", () => CheckDocumentAsync(documentStart, 50)),
        });

        var workspace = await NewWorkspaceAsync();
        var target = await NewListAsync(workspace, "Target");
        var unrelatedList = await NewListAsync(workspace, "Same workspace");
        var otherWorkspace = await NewWorkspaceAsync();
        var unrelatedWorkspaceList = await NewListAsync(otherWorkspace, "Other workspace");
        var listStart = (await ReadListAsync(workspace, target)).Checkpoint!;
        for (int i = 1; i < 50; i++) await CreateRecordAsync(workspace, target, i);
        var listLast = (await ReadListAsync(workspace, target)).Checkpoint!;
        await CreateRecordAsync(workspace, target, 50);
        var listEnd = (await ReadListAsync(workspace, target)).Checkpoint!;
        await MeasureReadsAsync(new (string, Func<Task>)[]
        {
            ("list GetListAsync", async () => Check((await engine.GetListAsync(ListReader, workspace, target, ct)).Id == target)),
            ("list baseline", () => CheckListAsync(null, 0)),
            ("list idle", () => CheckListAsync(listEnd, 0)),
            ("list 1", () => CheckListAsync(listLast, 1)),
            ("list 50", () => CheckListAsync(listStart, 50)),
        });

        for (int i = 0; i < UnrelatedWrites; i++) await CreateRecordAsync(otherWorkspace, unrelatedWorkspaceList, i);
        await MeasureReadsAsync(new (string, Func<Task>)[]
        {
            ($"list idle / {UnrelatedWrites} other workspace writes", () => CheckListAsync(listEnd, 0)),
        });

        for (int i = 0; i < UnrelatedWrites; i++) await CreateRecordAsync(workspace, unrelatedList, i);
        var afterNoise = (await ReadListAsync(workspace, target)).Checkpoint!;
        Check(afterNoise.Position > listEnd.Position);
        await MeasureReadsAsync(new (string, Func<Task>)[]
        {
            ("list idle / after cursor advance", () => CheckListAsync(afterNoise, 0, afterNoise)),
            ($"list 0 / {UnrelatedWrites} same workspace writes", () => CheckListAsync(listEnd, 0, afterNoise)),
        });

        await CompareWritesAsync("doc", async block =>
        {
            var id = await NewDocumentAsync($"save-{block}");
            var cursor = (await ReadDocumentAsync(id)).Checkpoint!;
            return (i => SaveAsync(id, i), async () =>
            {
                var page = await ReadDocumentAsync(id, cursor);
                // A concurrent save can move the head after selection. HasMore then
                // stays true even on a short page. Keep one read per timer tick and
                // pick up that save on the next poll or the final post-write drain.
                Check(!page.ResetRequired);
                Check(page.Checkpoint is not null);
                var position = cursor.RevisionNumber;
                foreach (var change in page.Changes)
                {
                    position++;
                    Check(change.Kind == DocumentChangeKind.Saved && change.Revision == position);
                }
                Check(page.Checkpoint!.RevisionNumber == position);
                cursor = page.Checkpoint!;
                return page.Changes.Count;
            });
        }, ct);
        await CompareWritesAsync("list", async block =>
        {
            var id = await NewListAsync(workspace, $"Records {block}");
            var cursor = (await ReadListAsync(workspace, id)).Checkpoint!;
            return (i => CreateRecordAsync(workspace, id, i), async () =>
            {
                var page = await ReadListAsync(workspace, id, cursor);
                Check(!page.ResetRequired && !page.HasMore && page.Checkpoint is not null);
                cursor = page.Checkpoint!;
                return page.Changes.Count;
            });
        }, ct);

        async Task<Guid> NewDocumentAsync(string name)
        {
            var head = (await service.CreateAsync($"/{name}.docx", packages[0], DocumentOwner, ct))!;
            Check(await service.SetRecipientGrantAsync(head.ResourceId, head.LifecycleGeneration, head.AuthorityGeneration,
                DocumentOwner, DocumentReader.Identity, DocumentAccess.Read, ct) == DocumentSharingUpdateStatus.Applied);
            Check((await new SharedDocumentLocks(service).ApplyAsync(head.ResourceId, HostLockOperation.Acquire, "bench", DocumentOwner,
                cancellationToken: ct)).Success);
            return head.ResourceId;
        }

        async Task SaveAsync(Guid id, int index)
        {
            await using var stream = new MemoryStream(packages[index], writable: false);
            var result = await service.SaveWholeFileAsync(id, stream, $"save-{index}", DocumentOwner, "bench", ct);
            Check(!result.IsReplay && result.Revision.RevisionNumber == (ulong)index + 1);
        }

        ValueTask<DocumentChangePage> ReadDocumentAsync(Guid id, DocumentChangeCheckpoint? cursor = null) =>
            service.ReadDocumentChangesAsync(id, DocumentReader, cursor, cancellationToken: ct);

        async Task CheckDocumentAsync(DocumentChangeCheckpoint? cursor, int expected)
        {
            var page = await ReadDocumentAsync(document, cursor);
            Check(!page.ResetRequired && !page.HasMore && page.Checkpoint == documentEnd && page.Changes.Count == expected);
        }

        async Task<Guid> NewWorkspaceAsync()
        {
            var id = Guid.NewGuid();
            await PostgreSqlListSetup.RegisterWorkspaceAsync(listAdmin, id, "Change feed benchmark", ListOwner.Subject, cancellationToken: ct);
            await engine.SetMembershipAsync(ListOwner, id, ListReader.Subject, true, false, false, ct);
            return id;
        }

        async Task<Guid> NewListAsync(Guid parent, string name)
        {
            var list = await engine.CreateListAsync(ListOwner, parent, new(Guid.NewGuid(), name, [field]), ct);
            await engine.SetListGrantAsync(ListOwner, parent, list.Id, ListReader.Subject, ListAccess.Read, ct);
            return list.Id;
        }

        async Task CreateRecordAsync(Guid parent, Guid id, int index)
        {
            var result = await engine.CreateRecordAsync(ListOwner, parent, id,
                new(Guid.NewGuid(), 1, new JsonObject { [field.Id.ToString()] = $"Record {index:000}" }), ct);
            Check(!result.Replayed && result.Revision == 1);
        }

        Task<ListChangePage> ReadListAsync(Guid parent, Guid id, ListChangeCheckpoint? cursor = null) =>
            engine.ReadListChangesAsync(ListReader, parent, id, cursor, ct: ct);

        async Task CheckListAsync(ListChangeCheckpoint? cursor, int expected, ListChangeCheckpoint? next = null)
        {
            var page = await ReadListAsync(workspace, target, cursor);
            Check(!page.ResetRequired && !page.HasMore && page.Checkpoint == (next ?? listEnd) && page.Changes.Count == expected);
        }
    }

    private static NpgsqlDataSource CreateDataSource(string connectionString)
    {
        var builder = new NpgsqlDataSourceBuilder(connectionString);
        builder.ConfigureTracing(tracing => tracing
            .ConfigureCommandEnrichmentCallback((activity, _) => activity.SetTag("benchmark.execution", true))
            .ConfigureBatchEnrichmentCallback((activity, _) => activity.SetTag("benchmark.execution", true)));
        return builder.Build();
    }

    private static async Task MeasureReadsAsync((string Name, Func<Task> Run)[] cases)
    {
        var samples = cases.Select(_ => new List<double>(Samples)).ToArray();
        for (int iteration = 0; iteration < Warmup + Samples; iteration++)
        {
            for (int step = 0; step < cases.Length; step++)
            {
                int index = (iteration + step) % cases.Length;
                long started = Stopwatch.GetTimestamp();
                await cases[index].Run();
                if (iteration >= Warmup) samples[index].Add(Stopwatch.GetElapsedTime(started).TotalMilliseconds);
            }
        }

        int commands = 0;
        using var listener = new ActivityListener
        {
            ShouldListenTo = source => source.Name == "Npgsql",
            Sample = (ref ActivityCreationOptions<ActivityContext> _) => ActivitySamplingResult.AllData,
            ActivityStopped = activity =>
            {
                if (activity.GetTagItem("benchmark.execution") is true) Interlocked.Increment(ref commands);
            },
        };
        ActivitySource.AddActivityListener(listener);
        for (int i = 0; i < cases.Length; i++)
        {
            var counts = new int[3];
            for (int probe = 0; probe < counts.Length; probe++)
            {
                int before = commands;
                await cases[i].Run();
                counts[probe] = commands - before;
            }
            Check(counts[0] > 0 && counts.All(count => count == counts[0]));
            Console.WriteLine($"{cases[i].Name,-42} {Percentiles(samples[i])}, {counts[0]} Npgsql executions/op");
        }
    }

    private static async Task CompareWritesAsync(string name,
        Func<int, Task<(Func<int, Task> Write, Func<Task<int>> Poll)>> setup, CancellationToken ct)
    {
        var warmup = await setup(0);
        for (int i = 1; i <= 12; i++) await warmup.Write(i);
        await warmup.Poll();

        // Reverse the order in the second pair to reduce sensitivity to warmup and drift.
        bool[] readers = [false, true, true, false];
        for (int block = 0; block < readers.Length; block++)
        {
            var (write, poll) = await setup(block + 1);
            using var timer = new PeriodicTimer(PollInterval);
            int calls = 0;
            int returned = 0;
            async Task ReadWhileWritingAsync()
            {
                while (await timer.WaitForNextTickAsync(ct))
                {
                    returned += await poll();
                    calls++;
                }
            }

            var samples = new List<double>(WritesPerBlock);
            long blockStart = Stopwatch.GetTimestamp();
            var reader = readers[block] ? ReadWhileWritingAsync() : Task.CompletedTask;
            try
            {
                for (int i = 1; i <= WritesPerBlock; i++)
                {
                    var remaining = WriteInterval * (i - 1) - Stopwatch.GetElapsedTime(blockStart);
                    if (remaining > TimeSpan.Zero) await Task.Delay(remaining, ct);
                    long started = Stopwatch.GetTimestamp();
                    await write(i);
                    samples.Add(Stopwatch.GetElapsedTime(started).TotalMilliseconds);
                }
            }
            finally
            {
                timer.Dispose();
                await reader;
            }
            double elapsed = Stopwatch.GetElapsedTime(blockStart).TotalSeconds;
            int readDuringWrites = returned;
            if (readers[block]) Check(calls > 0 && returned + await poll() == WritesPerBlock);
            Console.WriteLine(FormattableString.Invariant(
                $"{name} write block {block + 1}, reader={readers[block]}, n={WritesPerBlock}, {Percentiles(samples)}, {elapsed:F2}s, {calls} concurrent polls, {readDuringWrites} changes observed during writes"));
        }
    }

    private static string Percentiles(List<double> samples)
    {
        samples.Sort();
        return FormattableString.Invariant(
            $"p50={samples[(samples.Count - 1) / 2]:F3}, p95={samples[(int)Math.Ceiling(samples.Count * 0.95) - 1]:F3}");
    }

    private static void Check(bool success, [System.Runtime.CompilerServices.CallerArgumentExpression(nameof(success))] string? check = null)
    {
        if (!success) throw new InvalidOperationException($"Unexpected benchmark result: {check}");
    }
}
