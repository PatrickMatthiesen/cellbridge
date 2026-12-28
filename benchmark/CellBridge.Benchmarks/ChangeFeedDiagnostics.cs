using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.Json.Nodes;
using CellBridge.AspNetCore;
using CellBridge.Lists;
using CellBridge.Lists.PostgreSql;
using CellBridge.Lists.SqlServer;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;
using CellBridge.Storage.SqlServer;
using CellBridge.TestFixtures;
using CellBridge.TestInfrastructure;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;
using Npgsql;

internal static class ChangeFeedDiagnostics
{
    private const int Warmup = 48;
    private const int Samples = 300;
    private const int WritesPerBlock = 40;
    private const int UnrelatedWrites = 500;
    private const int HighConcurrencyPollers = 12;
    private static readonly TimeSpan PollInterval = TimeSpan.FromMilliseconds(200);
    private static readonly TimeSpan HighConcurrencyPollInterval = TimeSpan.FromMilliseconds(25);
    private static readonly TimeSpan WriteInterval = TimeSpan.FromMilliseconds(50);
    private static readonly CellBridgeActor DocumentOwner = new(new("bench:owner", "owner", "Owner"), CanCreate: true);
    private static readonly CellBridgeActor DocumentReader = new(new("bench:reader", "reader", "Reader"));
    private static readonly ListActor ListOwner = new("bench:owner");
    private static readonly ListActor ListReader = new("bench:reader");

    public static async Task<int> RunAsync(string[] args)
    {
        var mode = args.FirstOrDefault() ?? "all";
        if (args.Length > 1 || mode is not ("all" or "pg" or "sql"))
        {
            Console.Error.WriteLine("Usage: --change-feed [all|pg|sql]");
            return 2;
        }

        using var deadline = new CancellationTokenSource(TimeSpan.FromMinutes(12));
        var ct = deadline.Token;
        Console.WriteLine($"Write blocks: {WritesPerBlock} writes, {WriteInterval.TotalMilliseconds} ms target inter-start interval.");
        Console.WriteLine($"Poll intervals: {PollInterval.TotalMilliseconds} ms for a single poller, {HighConcurrencyPollInterval.TotalMilliseconds} ms each for {HighConcurrencyPollers} pollers.");
        if (mode is "all" or "pg")
        {
            await RunPostgreSqlAsync(ct);
            DiagnosticMeasurements.WritePeakRss("change-feed pg");
        }
        if (mode is "all" or "sql")
        {
            await RunSqlServerAsync(ct);
            DiagnosticMeasurements.WritePeakRss("change-feed sql");
        }

        return 0;
    }

    private static async Task RunPostgreSqlAsync(CancellationToken ct)
    {
        Console.WriteLine("=== Change Feed Diagnostics (PostgreSQL) ===");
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

        await RunProviderSuiteAsync("PG", "Npgsql executions/op", service, engine,
            async ws =>
            {
                await PostgreSqlListSetup.RegisterWorkspaceAsync(listAdmin, ws, "Change feed benchmark", ListOwner.Subject, cancellationToken: ct);
                await engine.SetMembershipAsync(ListOwner, ws, ListReader.Subject, true, false, false, ct);
            },
            () => Volatile.Read(ref commands),
            ct);
    }

    private static async Task RunSqlServerAsync(CancellationToken ct)
    {
        Console.WriteLine();
        Console.WriteLine("=== Change Feed Diagnostics (SQL Server) ===");
        await using var environment = await SqlServerEnvironment.StartAsync(ct);
        var docOptions = new DbContextOptionsBuilder<SqlServerDocumentDbContext>().UseSqlServer(environment.ConnectionString).Options;
        await new SqlServerStorageMigrator(docOptions).MigrateAsync(ct);

        var adminOptions = new DbContextOptionsBuilder<SqlServerListDbContext>().UseSqlServer(environment.ListsConnectionString).Options;
        await new SqlServerListMigrator(adminOptions).MigrateAsync(ct);

        var runtimeLogin = "cb_cf_rt_" + Guid.NewGuid().ToString("N")[..10];
        var runtimePassword = "P@" + Guid.NewGuid().ToString("N") + "a1!";
        var adminBuilder = new SqlConnectionStringBuilder(environment.ListsConnectionString);
        await using (var adminConn = new SqlConnection(environment.ListsConnectionString))
        {
            await adminConn.OpenAsync(ct);
            await using var cmd = adminConn.CreateCommand();
            cmd.CommandText = $"""
                IF SUSER_ID(N'{runtimeLogin}') IS NULL
                    CREATE LOGIN [{runtimeLogin}] WITH PASSWORD = N'{runtimePassword}', CHECK_POLICY = OFF;
                IF USER_ID(N'{runtimeLogin}') IS NULL
                    CREATE USER [{runtimeLogin}] FOR LOGIN [{runtimeLogin}];
                GRANT VIEW DEFINITION ON SCHEMA::cellbridge_lists TO [{runtimeLogin}];
                GRANT SELECT ON cellbridge_lists.schema_version TO [{runtimeLogin}];
                GRANT SELECT ON cellbridge_lists.templates TO [{runtimeLogin}];
                GRANT SELECT ON cellbridge_lists.__CellBridgeListsMigrationsHistory TO [{runtimeLogin}];
                GRANT SELECT, UPDATE ON cellbridge_lists.workspaces TO [{runtimeLogin}];
                GRANT SELECT, INSERT, UPDATE, DELETE ON cellbridge_lists.memberships TO [{runtimeLogin}];
                GRANT SELECT, INSERT, UPDATE ON cellbridge_lists.lists TO [{runtimeLogin}];
                GRANT SELECT, INSERT ON cellbridge_lists.list_schemas TO [{runtimeLogin}];
                GRANT SELECT, INSERT, UPDATE ON cellbridge_lists.list_counters TO [{runtimeLogin}];
                GRANT SELECT, INSERT, UPDATE, DELETE ON cellbridge_lists.list_grants TO [{runtimeLogin}];
                GRANT SELECT, INSERT, UPDATE, DELETE ON cellbridge_lists.records TO [{runtimeLogin}];
                GRANT SELECT, INSERT ON cellbridge_lists.record_tombstones TO [{runtimeLogin}];
                GRANT SELECT, INSERT, DELETE ON cellbridge_lists.record_revisions TO [{runtimeLogin}];
                GRANT SELECT, INSERT, DELETE ON cellbridge_lists.deleted_records TO [{runtimeLogin}];
                GRANT SELECT, INSERT, DELETE ON cellbridge_lists.record_unique_values TO [{runtimeLogin}];
                GRANT SELECT, INSERT, UPDATE ON cellbridge_lists.record_discussions TO [{runtimeLogin}];
                GRANT SELECT, INSERT ON cellbridge_lists.record_discussion_messages TO [{runtimeLogin}];
                GRANT SELECT, INSERT, DELETE ON cellbridge_lists.create_receipts TO [{runtimeLogin}];
                GRANT SELECT, INSERT, UPDATE, DELETE ON cellbridge_lists.record_references TO [{runtimeLogin}];
                GRANT SELECT, INSERT, UPDATE, DELETE ON cellbridge_lists.saved_views TO [{runtimeLogin}];
                GRANT SELECT, INSERT ON cellbridge_lists.audit_events TO [{runtimeLogin}];
                GRANT EXECUTE ON cellbridge_lists.scalar_key TO [{runtimeLogin}];
                GRANT EXECUTE ON cellbridge_lists.uuid_key TO [{runtimeLogin}];
                GRANT EXECUTE ON cellbridge_lists.key_compare TO [{runtimeLogin}];
                """;
            await cmd.ExecuteNonQueryAsync(ct);
        }
        var runtimeBuilder = new SqlConnectionStringBuilder(adminBuilder.ConnectionString)
        {
            UserID = runtimeLogin,
            Password = runtimePassword,
            MaxPoolSize = 64,
        };
        var runtimeOptions = new DbContextOptionsBuilder<SqlServerListDbContext>().UseSqlServer(runtimeBuilder.ConnectionString).Options;

        var docBuilder = new SqlConnectionStringBuilder(environment.ConnectionString) { MaxPoolSize = 64 };
        var docServiceOptions = new DbContextOptionsBuilder<SqlServerDocumentDbContext>().UseSqlServer(docBuilder.ConnectionString).Options;
        await using (var conn = new SqlConnection(docBuilder.ConnectionString))
        {
            await conn.OpenAsync(ct);
            await using var ver = new SqlCommand("SELECT CAST(SERVERPROPERTY('ProductVersion') AS nvarchar(64))", conn);
            Console.WriteLine($"{RuntimeInformation.FrameworkDescription}, {RuntimeInformation.OSDescription}, SQL Server {await ver.ExecuteScalarAsync(ct)}");
        }
        Console.WriteLine($"Read samples per case: {Samples} after {Warmup} warmups. Times in ms.");
        Console.WriteLine("Counts include SqlClient command executions.");

        var service = new CellBridgeDocumentService(new(new SqlServerStateStore(docServiceOptions), new SqlServerContentStore(docServiceOptions)));
        var engine = new SqlServerListEngine(runtimeOptions);

        using var sqlCounter = new SqlClientCommandCounter();
        await RunProviderSuiteAsync("SQL", "SqlClient commands/op", service, engine,
            async ws =>
            {
                await SqlServerListSetup.RegisterWorkspaceAsync(adminOptions, ws, "Change feed benchmark", ListOwner.Subject, ct: ct);
                await engine.SetMembershipAsync(ListOwner, ws, ListReader.Subject, true, false, false, ct);
            },
            () => sqlCounter.Count,
            ct);
    }

    private static async Task RunProviderSuiteAsync(string tag, string countUnit,
        CellBridgeDocumentService service, IListEngine engine, Func<Guid, Task> registerWorkspace,
        Func<int> readCommandCount, CancellationToken ct)
    {
        var listFeed = (IListChangeFeed)engine;
        var field = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text);
        var packages = Enumerable.Range(0, 51).Select(i => MinimalDocx.Create($"Revision {i:000}")).ToArray();
        Console.WriteLine($"[{tag}] DOCX package sizes: {packages.Min(p => p.Length)} to {packages.Max(p => p.Length)} bytes.");

        var document = await NewDocumentAsync("reads");
        var documentStart = (await ReadDocumentAsync(document)).Checkpoint!;
        for (int i = 1; i < packages.Length - 1; i++) await SaveAsync(document, i);
        var documentLast = (await ReadDocumentAsync(document)).Checkpoint!;
        await SaveAsync(document, 50);
        var documentEnd = (await ReadDocumentAsync(document)).Checkpoint!;
        await MeasureReadsAsync(countUnit, readCommandCount, new (string, Func<Task>)[]
        {
            ($"[{tag}] doc metadata", async () => Check((await service.GetDocumentMetadataAsync(document, DocumentReader, ct)).ResourceId == document)),
            ($"[{tag}] doc baseline", () => CheckDocumentAsync(null, 0)),
            ($"[{tag}] doc idle", () => CheckDocumentAsync(documentEnd, 0)),
            ($"[{tag}] doc 1", () => CheckDocumentAsync(documentLast, 1)),
            ($"[{tag}] doc 50", () => CheckDocumentAsync(documentStart, 50)),
        });

        var workspace = await NewWorkspaceAsync();
        var target = await NewListAsync(workspace, "Target");
        var unrelatedList = await NewListAsync(workspace, "Same workspace");
        var otherWorkspace = await NewWorkspaceAsync();
        var unrelatedWorkspaceList = await NewListAsync(otherWorkspace, "Other workspace");
        var listStart = (await ReadListAsync(workspace, target)).Checkpoint!;
        for (int i = 1; i < 50; i++) await CreateRecordAsync(workspace, target, Guid.NewGuid(), i);
        var listLast = (await ReadListAsync(workspace, target)).Checkpoint!;
        await CreateRecordAsync(workspace, target, Guid.NewGuid(), 50);
        var listEnd = (await ReadListAsync(workspace, target)).Checkpoint!;
        await MeasureReadsAsync(countUnit, readCommandCount, new (string, Func<Task>)[]
        {
            ($"[{tag}] list GetListAsync", async () => Check((await engine.GetListAsync(ListReader, workspace, target, ct)).Id == target)),
            ($"[{tag}] list baseline", () => CheckListAsync(null, 0)),
            ($"[{tag}] list idle", () => CheckListAsync(listEnd, 0)),
            ($"[{tag}] list 1", () => CheckListAsync(listLast, 1)),
            ($"[{tag}] list 50", () => CheckListAsync(listStart, 50)),
        });

        for (int i = 0; i < UnrelatedWrites; i++) await CreateRecordAsync(otherWorkspace, unrelatedWorkspaceList, Guid.NewGuid(), i);
        await MeasureReadsAsync(countUnit, readCommandCount, new (string, Func<Task>)[]
        {
            ($"[{tag}] list idle / {UnrelatedWrites} other ws", () => CheckListAsync(listEnd, 0)),
        });

        for (int i = 0; i < UnrelatedWrites; i++) await CreateRecordAsync(workspace, unrelatedList, Guid.NewGuid(), i);
        var afterNoise = (await ReadListAsync(workspace, target)).Checkpoint!;
        Check(afterNoise.Position > listEnd.Position);
        await MeasureReadsAsync(countUnit, readCommandCount, new (string, Func<Task>)[]
        {
            ($"[{tag}] list idle / after cursor advance", () => CheckListAsync(afterNoise, 0, afterNoise)),
            ($"[{tag}] list 0 / {UnrelatedWrites} same ws", () => CheckListAsync(listEnd, 0, afterNoise)),
        });

        await CompareWritesAsync($"[{tag}] doc", async block =>
        {
            var id = await NewDocumentAsync($"save-{block}");
            var cursor = (await ReadDocumentAsync(id)).Checkpoint!;
            return (i => SaveAsync(id, i), async () =>
            {
                var page = await ReadDocumentAsync(id, cursor);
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

        await CompareWritesAsync($"[{tag}] list", async block =>
        {
            var (write, makePoller) = await SetUpListPollingAsync($"Records {block}");
            return (write, makePoller());
        }, ct);

        // High concurrent polling stress: 12 concurrent pollers while writer commits 40 writes.
        await RunHighConcurrencyPollingAsync($"[{tag}] doc", async () =>
        {
            var id = await NewDocumentAsync("high-conc");
            var initial = (await ReadDocumentAsync(id)).Checkpoint!;
            Func<int, Task> write = i => SaveAsync(id, i);
            Func<Func<Task<int>>> makePoller = () =>
            {
                var cursor = initial;
                return async () =>
                {
                    var page = await ReadDocumentAsync(id, cursor);
                    Check(!page.ResetRequired && page.Checkpoint is not null);
                    var position = cursor.RevisionNumber;
                    foreach (var change in page.Changes)
                    {
                        position++;
                        Check(change.Kind == DocumentChangeKind.Saved && change.Revision == position);
                    }
                    Check(page.Checkpoint!.RevisionNumber == position);
                    cursor = page.Checkpoint!;
                    return page.Changes.Count;
                };
            };
            return (write, makePoller);
        }, ct);

        await RunHighConcurrencyPollingAsync($"[{tag}] list", () => SetUpListPollingAsync("HighConc"), ct);

        async Task<(Func<int, Task> Write, Func<Func<Task<int>>> MakePoller)> SetUpListPollingAsync(string name)
        {
            var id = await NewListAsync(workspace, name);
            var initial = (await ReadListAsync(workspace, id)).Checkpoint!;
            var expected = Enumerable.Range(0, WritesPerBlock).Select(_ => Guid.NewGuid()).ToArray();
            return (i => CreateRecordAsync(workspace, id, expected[i - 1], i), MakePoller);

            Func<Task<int>> MakePoller()
            {
                var cursor = initial;
                int next = 0;
                return async () =>
                {
                    var page = await ReadListAsync(workspace, id, cursor);
                    Check(!page.ResetRequired && !page.HasMore && page.Checkpoint is not null);
                    foreach (var change in page.Changes)
                    {
                        Check(next < expected.Length && change.RecordId == expected[next] && change.Revision == 1
                            && change.Kind == "record.create");
                        next++;
                    }
                    cursor = page.Checkpoint!;
                    return page.Changes.Count;
                };
            }
        }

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
            await registerWorkspace(id);
            return id;
        }

        async Task<Guid> NewListAsync(Guid parent, string name)
        {
            var list = await engine.CreateListAsync(ListOwner, parent, new(Guid.NewGuid(), name, [field]), ct);
            await engine.SetListGrantAsync(ListOwner, parent, list.Id, ListReader.Subject, ListAccess.Read, ct);
            return list.Id;
        }

        async Task CreateRecordAsync(Guid parent, Guid id, Guid recordId, int index)
        {
            var result = await engine.CreateRecordAsync(ListOwner, parent, id,
                new(recordId, 1, new JsonObject { [field.Id.ToString()] = $"Record {index:000}" }), ct);
            Check(!result.Replayed && result.Id == recordId && result.Revision == 1);
        }

        Task<ListChangePage> ReadListAsync(Guid parent, Guid id, ListChangeCheckpoint? cursor = null) =>
            listFeed.ReadListChangesAsync(ListReader, parent, id, cursor, ct: ct);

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

    private static async Task MeasureReadsAsync(string countUnit, Func<int> readCommandCount, (string Name, Func<Task> Run)[] cases)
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

        for (int i = 0; i < cases.Length; i++)
        {
            var counts = new int[3];
            for (int probe = 0; probe < counts.Length; probe++)
            {
                int before = readCommandCount();
                await cases[i].Run();
                counts[probe] = readCommandCount() - before;
            }
            Check(counts[0] > 0 && counts.All(count => count == counts[0]));
            Console.WriteLine($"{cases[i].Name,-46} {Percentiles(samples[i])}, {counts[0]} {countUnit}");
        }
    }

    private static async Task CompareWritesAsync(string name,
        Func<int, Task<(Func<int, Task> Write, Func<Task<int>> Poll)>> setup, CancellationToken ct)
    {
        var warmup = await setup(0);
        const int warmupWrites = 12;
        for (int i = 1; i <= warmupWrites; i++) await warmup.Write(i);
        Check(await warmup.Poll() == warmupWrites);

        // Reverse the order in the second pair to reduce sensitivity to warmup and drift.
        bool[] readers = [false, true, true, false];
        for (int block = 0; block < readers.Length; block++)
        {
            var (write, poll) = await setup(block + 1);
            await RunWriteBlockAsync($"{name} write block {block + 1}", write,
                readers[block] ? [poll] : [], PollInterval, ct);
        }
    }

    private static async Task RunHighConcurrencyPollingAsync(string name,
        Func<Task<(Func<int, Task> Write, Func<Func<Task<int>>> MakePoller)>> setup, CancellationToken ct)
    {
        var (write, makePoller) = await setup();
        var pollers = Enumerable.Range(0, HighConcurrencyPollers).Select(_ => makePoller()).ToArray();
        await RunWriteBlockAsync($"{name} high-concurrency", write, pollers, HighConcurrencyPollInterval, ct);
    }

    private static async Task RunWriteBlockAsync(string name, Func<int, Task> write, Func<Task<int>>[] pollers,
        TimeSpan pollInterval, CancellationToken ct)
    {
        using var stopPollers = CancellationTokenSource.CreateLinkedTokenSource(ct);
        var writeSamples = new List<double>(WritesPerBlock);
        var pending = pollers.Select(PollUntilStoppedAsync).ToArray();
        long writeStart = Stopwatch.GetTimestamp();
        TimeSpan writeElapsed;
        try
        {
            for (int i = 1; i <= WritesPerBlock; i++)
            {
                var remaining = WriteInterval * (i - 1) - Stopwatch.GetElapsedTime(writeStart);
                if (remaining > TimeSpan.Zero) await Task.Delay(remaining, ct);
                long started = Stopwatch.GetTimestamp();
                await write(i);
                writeSamples.Add(Stopwatch.GetElapsedTime(started).TotalMilliseconds);
            }
            writeElapsed = Stopwatch.GetElapsedTime(writeStart);
        }
        finally
        {
            await stopPollers.CancelAsync();
            await Task.WhenAll(pending);
        }

        var pollElapsed = Stopwatch.GetElapsedTime(writeStart);
        var pollSamples = new List<double>();
        int deliveries = 0;
        for (int i = 0; i < pollers.Length; i++)
        {
            var (samples, returned) = await pending[i];
            pollSamples.AddRange(samples);
            deliveries += returned;
            // Each cursor also validates the identities and order of all drained changes.
            Check(samples.Count > 0 && returned + await pollers[i]() == WritesPerBlock);
        }

        string writes = FormattableString.Invariant(
            $"{name}, {pollers.Length} pollers, {WritesPerBlock} writes, {Percentiles(writeSamples)}, write window {writeElapsed.TotalSeconds:F2}s");
        if (pollSamples.Count == 0)
        {
            Console.WriteLine(writes);
            return;
        }

        Console.WriteLine(FormattableString.Invariant(
            $"{writes}; {pollSamples.Count} polls before final drain ({pollSamples.Count / pollElapsed.TotalSeconds:F0}/s), {Percentiles(pollSamples)}, {deliveries} changes delivered across pollers"));

        async Task<(List<double> Samples, int Returned)> PollUntilStoppedAsync(Func<Task<int>> poll)
        {
            var samples = new List<double>();
            int returned = 0;
            using var timer = new PeriodicTimer(pollInterval);
            try
            {
                while (await timer.WaitForNextTickAsync(stopPollers.Token))
                {
                    long started = Stopwatch.GetTimestamp();
                    returned += await poll();
                    samples.Add(Stopwatch.GetElapsedTime(started).TotalMilliseconds);
                }
            }
            catch (OperationCanceledException) when (stopPollers.IsCancellationRequested && !ct.IsCancellationRequested) { }
            return (samples, returned);
        }
    }

    private sealed class SqlClientCommandCounter : IDisposable, IObserver<DiagnosticListener>, IObserver<KeyValuePair<string, object?>>
    {
        private int _count;
        private readonly IDisposable _allSub;
        private readonly List<IDisposable> _subs = [];
        public int Count => Volatile.Read(ref _count);
        public SqlClientCommandCounter() => _allSub = DiagnosticListener.AllListeners.Subscribe(this);
        public void OnNext(DiagnosticListener value)
        {
            if (value.Name == "SqlClientDiagnosticListener")
                _subs.Add(value.Subscribe(this));
        }
        public void OnNext(KeyValuePair<string, object?> value)
        {
            if (value.Key == "Microsoft.Data.SqlClient.WriteCommandBefore")
                Interlocked.Increment(ref _count);
        }
        public void OnError(Exception error) { }
        public void OnCompleted() { }
        public void Dispose()
        {
            _allSub.Dispose();
            foreach (var s in _subs) s.Dispose();
        }
    }

    private static string Percentiles(List<double> samples)
    {
        double median = DiagnosticMeasurements.Median(samples);
        double p95 = samples[(int)Math.Ceiling(samples.Count * 0.95) - 1];
        return FormattableString.Invariant($"p50={median:F3} ms, p95={p95:F3} ms");
    }

    private static void Check(bool success, [System.Runtime.CompilerServices.CallerArgumentExpression(nameof(success))] string? check = null)
    {
        if (!success) throw new InvalidOperationException($"Unexpected benchmark result: {check}");
    }
}
