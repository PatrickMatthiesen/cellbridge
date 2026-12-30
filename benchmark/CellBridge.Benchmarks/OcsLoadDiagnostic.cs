using System.Data.Common;
using System.Diagnostics;
using System.Globalization;
using System.Net;
using System.Security.Claims;
using System.Text.Encodings.Web;
using System.Text.Json;
using Aspire.Hosting;
using Aspire.Hosting.ApplicationModel;
using Aspire.Hosting.Testing;
using CellBridge.AspNetCore;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;
using CellBridge.Storage.SqlServer;
using CellBridge.TestFixtures;
using CellBridge.TestInfrastructure;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Hosting.Server;
using Microsoft.AspNetCore.Hosting.Server.Features;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;

internal static partial class OcsLoadDiagnostic
{
    private const int Members = 52;
    private const int ReceiptsPerMember = 64;
    private const int IsolatedUpdates = 64;
    private const int PageSamples = 16;
    private const int MaxMixedRounds = 24;
    private const string ActorHeader = "X-CellBridge-Benchmark-Actor";
    private const string SheetKey = "main/xl/worksheets/sheet1.xml";

    public static async Task<int> RunAsync(string[] args)
    {
        if (args is ["--help"] or ["-h"])
        {
            WriteUsage();
            return 0;
        }

        int rounds = 8;
        if (args.Length is < 1 or > 2 || args[0] is not ("pg" or "sql") ||
            args.Length == 2 && (!int.TryParse(args[1], NumberStyles.None, CultureInfo.InvariantCulture, out rounds)
                || rounds is < 1 or > MaxMixedRounds))
        {
            WriteUsage();
            return 2;
        }

        using var cancellation = new CancellationTokenSource();
        ConsoleCancelEventHandler cancel = (_, e) => { e.Cancel = true; cancellation.Cancel(); };
        Console.CancelKeyPress += cancel;
        var ct = cancellation.Token;
        try
        {
            var measurements = new Measurements();
            var limits = new StorageLimits();
            Console.WriteLine($"OCS load | provider={args[0]} | two loopback Kestrel hosts | {Members} workbook members | Redis RTC enabled");
            bool postgres = args[0] == "pg";
            using var startup = CancellationTokenSource.CreateLinkedTokenSource(ct);
            startup.CancelAfter(TimeSpan.FromMinutes(postgres ? 3 : 5));
            await using var model = await PostgreSqlEnvironment.CreateBuilderAsync(startup.Token);
            string database;
            if (postgres)
            {
                model.Resources.Remove(model.Resources.Single(resource => resource.Name == "webdemo"));
                database = "cellbridge";
            }
            else
            {
                // Use the same disposable SQL Server configuration as SqlServerEnvironment.
                model.Resources.Clear();
                database = "documents";
                model.AddSqlServer("sqlserver").WithImageTag("2022-latest")
                    .WithEnvironment("MSSQL_MEMORY_LIMIT_MB", "2048").WithEnvironment("MSSQL_PID", "Developer")
                    .AddDatabase(database);
            }
            model.AddContainer("rtc-redis", "redis", "7.4-alpine")
                .WithArgs("--save", "", "--appendonly", "no", "--maxmemory-policy", "noeviction")
                .WithEndpoint(targetPort: 6379, name: "tcp", scheme: "tcp");
            await using var environment = await model.BuildAsync(startup.Token);
            await environment.StartAsync(startup.Token);
            await environment.ResourceNotifications.WaitForResourceHealthyAsync(database, startup.Token);
            if (postgres)
            {
                await environment.ResourceNotifications.WaitForResourceAsync("storage-init", KnownResourceStates.Finished, startup.Token);
                Check(environment.ResourceNotifications.TryGetCurrentState("storage-init", out var state)
                    && state.Snapshot.ExitCode == 0, "The isolated PostgreSQL schema setup failed.");
            }
            string connectionString = await environment.GetConnectionStringAsync(database, startup.Token)
                ?? throw new InvalidOperationException("The disposable database connection string is unavailable.");
            await environment.ResourceNotifications.WaitForResourceAsync("rtc-redis", KnownResourceStates.Running, startup.Token);
            var endpoint = environment.GetEndpoint("rtc-redis", "tcp");
            string redis = $"{endpoint.Host}:{endpoint.Port},abortConnect=false";
            using (var probe = await StackExchange.Redis.ConnectionMultiplexer.ConnectAsync(redis))
                await probe.GetDatabase().PingAsync().WaitAsync(startup.Token);
            startup.CancelAfter(Timeout.InfiniteTimeSpan);

            if (postgres)
            {
                await using var first = TracedPostgreSql(connectionString);
                await using var second = TracedPostgreSql(connectionString);
                using var counter = ListenToPostgreSql(measurements);
                var firstContent = new PostgreSqlContentStore(first, limits.MaxObjectBytes);
                var secondContent = new PostgreSqlContentStore(second, limits.MaxObjectBytes);
                await RunScenarioAsync(new(new PostgreSqlStateStore(first, limits, firstContent), firstContent, limits),
                    new(new PostgreSqlStateStore(second, limits, secondContent), secondContent, limits),
                    first.CreateConnection, redis, measurements, rounds, ct);
            }
            else
            {
                var firstOptions = HostOptions("A");
                var secondOptions = HostOptions("B");
                await new SqlServerStorageMigrator(firstOptions).MigrateAsync(ct);
                using var counter = new SqlServerCommandListener(measurements);
                var firstContent = new SqlServerContentStore(firstOptions, limits.MaxObjectBytes);
                var secondContent = new SqlServerContentStore(secondOptions, limits.MaxObjectBytes);
                await RunScenarioAsync(new(new SqlServerStateStore(firstOptions, limits, firstContent), firstContent, limits),
                    new(new SqlServerStateStore(secondOptions, limits, secondContent), secondContent, limits),
                    () => new SqlConnection(connectionString), redis, measurements, rounds, ct);

                DbContextOptions<SqlServerDocumentDbContext> HostOptions(string host)
                {
                    var connection = new SqlConnectionStringBuilder(connectionString) { ApplicationName = $"CellBridge.OCS.Load.{host}" };
                    return new DbContextOptionsBuilder<SqlServerDocumentDbContext>().UseSqlServer(connection.ConnectionString).Options;
                }
            }
            DiagnosticMeasurements.WritePeakRss("OCS load");
            return 0;
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested)
        {
            return 130;
        }
        catch (Exception error)
        {
            Console.Error.WriteLine($"OCS load failed ({error.GetType().Name}): {error.Message}");
            return 1;
        }
        finally
        {
            Console.CancelKeyPress -= cancel;
        }
    }

    private static void WriteUsage() =>
        Console.WriteLine($"Usage: --ocs-load <pg|sql> [mixed-rounds, 1-{MaxMixedRounds}, default 8]");

    private static async Task RunScenarioAsync(StorageProvider first, StorageProvider second, Func<DbConnection> connect,
        string redis, Measurements measurements, int rounds, CancellationToken ct)
    {
        var keys = Directory.CreateTempSubdirectory("cellbridge-ocs-load-");
        try
        {
            await using var firstApp = await StartHostAsync(first, measurements, keys, redis, ct);
            await using var secondApp = await StartHostAsync(second, measurements, keys, redis, ct);
            using var primary = CreateClient(firstApp);
            using var secondary = CreateClient(secondApp);

            var documents = firstApp.Services.GetRequiredService<CellBridgeDocumentService>();
            var head = await CreateWorkbookAsync(documents, first, ct);
            var members = new List<Member>(Members);
            for (int i = 0; i < Members; i++)
            {
                // Both peers must accept tickets minted by the other peer.
                var (issuer, host) = i % 2 == 0 ? (secondary, primary) : (primary, secondary);
                members.Add(await JoinAsync(issuer, host, head, Actor(i), i + 1, ct));
            }
            Check(members.Select(m => m.Session).Distinct().Count() == 1
                && members.Select(m => m.Participant).Distinct().Count() == Members,
                "Participants did not join one shared session.");

            var writers = members.Take(2).ToArray();
            var initial = await SendAsync(primary, writers[0], "GET_REVISION", "{}"u8.ToArray(), ct);
            var saved = initial.Revision;
            Check(saved.OCSSessionId == writers[0].Session && saved.SequenceNumber == 1
                && initial.Control.GetProperty("RevisionContentFormat").GetInt32() == 2, "Invalid full revision reply.");
            var sheet = ReadPart(initial, SheetKey);
            var alternatives = new[]
            {
                RevisionPart("alt/xl/revisionEx/revStream1.xml", 42, "ipRlDgdDLm4ih//KG/y6qA=="),
                RevisionPart("alt/xl/revisionEx/revStream2.xml", 73, "eGnzmI1VB5WqUYrnCKhcZw=="),
            };
            var parts = alternatives.ToArray();

            var revision = saved;
            for (int i = 0; i < writers.Length; i++)
                revision = (await UpdateAsync(writers[i], revision, parts[i], ct)).Revision!;

            long warmupStart = Stopwatch.GetTimestamp();
            Console.WriteLine($"Filling {ReceiptsPerMember} replay receipts for each of {Members} distinct members.");
            await FillReplayQueuesAsync(members, revision, parts[0], primary, secondary, ct);
            Console.WriteLine(FormattableString.Invariant(
                $"Verified oldest receipt on the peer for every member after {Stopwatch.GetElapsedTime(warmupStart).TotalSeconds:F2}s."));
            foreach (var member in writers)
            {
                await PollAsync(member, revision, [], ct);
                await GetBlobAsync(member, sheet, ct);
            }

            Console.WriteLine("SQL counts provider command executions in OCS requests, with a batch counted once. Transaction APIs and background commands are excluded.");
            Console.WriteLine("Allocation averages are process-wide for each phase, including clients, both hosts and instrumentation.");
            Console.WriteLine("Page bytes include receipt Data and exclude keys, row overhead and database logs. SQL probes run outside timed intervals.");
            var previous = await ReadLatestPageWriteAsync(connect, head.ResourceId, ct);
            var pollers = members.Skip(writers.Length).ToArray();
            long totalBytes = 0, receiptBytes = 0;
            for (int i = 0; i < PageSamples; i++)
            {
                int writer = i % writers.Length;
                var proposal = Toggle(parts[writer]);
                // Keep both hosts polling, but isolate one commit so the SQL
                // probe can count its pages before the next write replaces them.
                var write = UpdateAsync(writers[writer], revision, proposal, ct);
                var polls = Task.WhenAll(pollers.Select(member => PollAsync(member, revision, [proposal], ct)));
                await Task.WhenAll(write, polls);
                revision = (await write).Revision!;
                parts[writer] = proposal;
                var sample = await ReadLatestPageWriteAsync(connect, head.ResourceId, ct);
                sample.Verify(previous, 1);
                totalBytes += sample.DataBytes;
                receiptBytes += sample.ReceiptBytes;
                previous = sample;
            }
            Console.WriteLine(FormattableString.Invariant(
                $"  {PageSamples} accepted UPDATE samples | mean committed page Data={(double)totalBytes / PageSamples:F1} B, of which receipt Data={(double)receiptBytes / PageSamples:F1} B"));
            foreach (var member in members) await PollAsync(member, revision, [], ct);
            await Task.WhenAll(pollers.Select(member => PollAsync(member, revision, [], ct)));
            await measurements.MeasureAsync("isolated unchanged revision", ["GET_REVISION"], async phase =>
            {
                for (int repeat = 0; repeat < 2; repeat++)
                    foreach (var member in members)
                        await phase.AttemptAsync("GET_REVISION", () => PollAsync(member, revision, [], ct));
                phase.VerifySql();
            });
            await measurements.MeasureAsync("isolated workbook blob", ["GET_BLOBS"], async phase =>
            {
                foreach (var member in members)
                    await phase.AttemptAsync("GET_BLOBS", () => GetBlobAsync(member, sheet, ct));
                phase.VerifySql();
            });
            await measurements.MeasureAsync($"unchanged revision ({pollers.Length} concurrent)", ["GET_REVISION"], async phase =>
            {
                for (int i = 0; i < rounds; i++)
                    await Task.WhenAll(pollers.Select(member => phase.AttemptAsync("GET_REVISION",
                        () => PollAsync(member, revision, [], ct))));
                phase.VerifySql();
            });
            await Task.WhenAll(pollers.Select(member => GetBlobAsync(member, sheet, ct)));
            await measurements.MeasureAsync($"workbook blob ({pollers.Length} concurrent)", ["GET_BLOBS"], async phase =>
            {
                for (int i = 0; i < rounds; i++)
                    await Task.WhenAll(pollers.Select(member => phase.AttemptAsync("GET_BLOBS",
                        () => GetBlobAsync(member, sheet, ct))));
                phase.VerifySql();
            });
            var beforeWrites = await ReadLatestPageWriteAsync(connect, head.ResourceId, ct);
            await measurements.MeasureAsync("isolated accepted UPDATE", ["UPDATE"], async phase =>
            {
                for (int i = 0; i < IsolatedUpdates; i++)
                {
                    int writer = i % writers.Length;
                    var proposal = Toggle(parts[writer]);
                    var reply = await phase.AttemptAsync("UPDATE", () => UpdateAsync(writers[writer], revision, proposal, ct));
                    revision = reply.Revision!;
                    parts[writer] = proposal;
                }
                phase.VerifySql();
            });
            var isolatedWrite = await ReadLatestPageWriteAsync(connect, head.ResourceId, ct);
            isolatedWrite.Verify(beforeWrites, IsolatedUpdates);

            var mixedBase = revision;
            foreach (var writer in writers) await PollAsync(writer, mixedBase, [], ct);
            int[] initialWins = new int[writers.Length];
            await measurements.MeasureAsync($"mixed ({rounds} rounds, {pollers.Length} polls + two competing writers each)",
                ["GET_REVISION", "UPDATE"], async phase =>
                {
                    for (int i = 0; i < rounds; i++)
                    {
                        var proposals = parts.Select(Toggle).ToArray();
                        var result = await RunMixedRoundAsync(phase, pollers, writers, revision, proposals, ct);
                        initialWins[result.Winner]++;
                        revision = result.Revision;
                        parts = proposals;
                    }
                    phase.VerifySql();
                });
            var mixedWrite = await ReadLatestPageWriteAsync(connect, head.ResourceId, ct);
            mixedWrite.Verify(isolatedWrite, rounds * writers.Length);
            Console.WriteLine($"  mixed first-attempt wins by host={initialWins[0]}/{initialWins[1]} | rebased retry attempts={rounds}, all accepted");

            foreach (var member in members)
            {
                var reply = await PollAsync(member, mixedBase, parts, ct, maxAdvance: rounds * writers.Length);
                Check(reply.Revision == revision && reply.Blobs.Count == parts.Select(p => p.BlobReference).Distinct().Count()
                    && ReadRevision(reply.Control.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")) == saved,
                    "The final overlay or saved workbook revision diverged.");
            }
            Console.WriteLine($"Verified revision {revision.SequenceNumber} and both revision-stream parts for all members. Published revision remains {saved.SequenceNumber}.");

            Part Toggle(Part part) => alternatives.Single(candidate =>
                candidate.BlobReference != part.BlobReference) with { Key = part.Key };
        }
        finally
        {
            keys.Delete(recursive: true);
        }
    }

    private static async Task FillReplayQueuesAsync(List<Member> members, Revision revision, Part part, HttpClient primary,
        HttpClient secondary, CancellationToken ct)
    {
        var replays = new List<(Member Member, byte[] Body)>(members.Count);
        foreach (var member in members)
        {
            var oldest = UpdateBody(member, revision, part);
            replays.Add((member, oldest));
            for (int i = 0; i < ReceiptsPerMember; i++)
            {
                // A populated, unchanged dictionary records a distinct receipt without adding revision history.
                var update = i == 0 ? oldest : UpdateBody(member, revision, part);
                var reply = await SendAsync(member.Host, member, "UPDATE", update, ct);
                AssertAccepted(reply, revision);
            }
        }

        foreach (var (member, update) in replays)
        {
            var peer = member.Host == primary ? secondary : primary;
            var reply = await SendAsync(peer, member, "UPDATE", update, ct);
            AssertAccepted(reply, revision, replay: true);
        }
    }

    private static async Task<(Revision Revision, int Winner)> RunMixedRoundAsync(Phase phase, Member[] pollers,
        Member[] writers, Revision revision, Part[] proposals, CancellationToken ct)
    {
        var writes = writers.Select((member, i) => phase.AttemptAsync("UPDATE",
            () => UpdateAsync(member, revision, proposals[i], ct, allowConflict: true), result => !result.Accepted)).ToArray();
        var reads = Task.WhenAll(pollers.Select(member => phase.AttemptAsync("GET_REVISION",
            () => PollAsync(member, revision, proposals, ct))));
        try
        {
            var results = await Task.WhenAll(writes);
            Check(results.Count(result => result.Accepted) == 1, "Exactly one writer must advance the shared base revision.");
            int winner = results[0].Accepted ? 0 : 1;
            var accepted = results[winner].Revision!;
            int loser = 1 - winner;
            Check(results[loser].Revision is null || results[loser].Revision == accepted,
                "The declined UPDATE did not identify the accepted revision.");
            var retry = await phase.AttemptAsync("UPDATE", () => UpdateAsync(writers[loser], accepted, proposals[loser], ct));
            return (retry.Revision!, winner);
        }
        finally
        {
            await reads;
        }
    }

    private static async Task<(bool Accepted, Revision? Revision)> UpdateAsync(Member member, Revision revision,
        Part proposal, CancellationToken ct, bool allowConflict = false)
    {
        var reply = await SendAsync(member.Host, member, "UPDATE", UpdateBody(member, revision, proposal), ct, proposal, allowConflict);
        if (allowConflict && reply.Status == HttpStatusCode.Conflict) return (false, null);

        var next = revision with { SequenceNumber = checked(revision.SequenceNumber + 1) };
        if (allowConflict && !reply.Control.GetProperty("ChangeAccepted").GetBoolean())
        {
            Check(!reply.Control.GetProperty("UpdateSkippedDueToReplay").GetBoolean() && reply.Revision == next
                && reply.Blobs.Count == 0, "Invalid stale-base UPDATE reply.");
            return (false, next);
        }

        AssertAccepted(reply, next);
        return (true, next);
    }

    private static void AssertAccepted(Reply reply, Revision expected, bool replay = false) =>
        Check(reply.Control.GetProperty("ChangeAccepted").GetBoolean()
            && reply.Control.GetProperty("UpdateSkippedDueToReplay").GetBoolean() == replay
            && reply.Revision == expected && reply.Blobs.Count == 0, "Unexpected accepted UPDATE reply.");

    private static async Task<Reply> PollAsync(Member member, Revision baseline, Part[] possibleChanges, CancellationToken ct,
        int? maxAdvance = null)
    {
        var reply = await SendAsync(member.Host, member, "GET_REVISION", PollBody(baseline), ct);
        var revision = reply.Revision;
        long advances = revision.SequenceNumber - baseline.SequenceNumber;
        var items = reply.Control.GetProperty("RevisionContent").GetProperty("Items");
        Check(revision.OCSSessionId == baseline.OCSSessionId && revision.RevisionStreamType == baseline.RevisionStreamType
            && reply.Control.GetProperty("RevisionContentFormat").GetInt32() == 1
            && advances >= 0 && advances <= (maxAdvance ?? possibleChanges.Length)
            && items.GetArrayLength() == Math.Min(advances, possibleChanges.Length), "Invalid revision overlay.");

        var keys = new HashSet<string>(StringComparer.Ordinal);
        var blobs = new HashSet<string>(StringComparer.Ordinal);
        foreach (var item in items.EnumerateArray())
        {
            string key = item.GetProperty("Key").GetString()!;
            var expected = possibleChanges.SingleOrDefault(p => p.Key == key);
            Check(expected is not null && keys.Add(key), "An overlay returned an unexpected or duplicate part.");
            var actual = ReadPart(reply, item, key);
            Check(actual.BlobReference == expected!.BlobReference && actual.Attributes == expected.Attributes
                && actual.Payload.AsSpan().SequenceEqual(expected.Payload), "An overlay returned the wrong revision stream.");
            blobs.Add(actual.BlobReference);
        }
        Check(blobs.SetEquals(reply.Blobs.Keys), "Unexpected blobs in the revision overlay.");
        return reply;
    }

    private static Part ReadPart(Reply reply, string key) => ReadPart(reply,
        reply.Control.GetProperty("RevisionContent").GetProperty("Items").EnumerateArray()
            .Single(item => item.GetProperty("Key").ValueEquals(key)), key);

    private static Part ReadPart(Reply reply, JsonElement item, string key)
    {
        var value = item.GetProperty("Value").EnumerateArray().Single();
        string reference = value.GetProperty("BlobReference").GetString()!;
        if (!reply.Blobs.TryGetValue(reference, out var payload) || payload.Length != value.GetProperty("BlobSize").GetInt64())
            throw new InvalidOperationException($"Missing or truncated blob for {key}.");
        return new(key, reference, value.GetProperty("Attributes").GetString()!, payload);
    }

    private static async Task<bool> GetBlobAsync(Member member, Part part, CancellationToken ct)
    {
        var control = JsonSerializer.SerializeToUtf8Bytes(new { Blobs = new[] { part.BlobReference } });
        var reply = await SendAsync(member.Host, member, "GET_BLOBS", control, ct);
        Check(reply.Blobs.Count == 1 && reply.Blobs.TryGetValue(part.BlobReference, out var payload)
            && payload.AsSpan().SequenceEqual(part.Payload), "GET_BLOBS returned a different workbook blob.");
        return true;
    }

    private static async Task<DocumentHead> CreateWorkbookAsync(CellBridgeDocumentService documents, StorageProvider provider,
        CancellationToken ct)
    {
        var owner = new CellBridgeActor(Identity(Actor(0)), CanCreate: true);
        var head = await documents.CreateAsync("/shared/ocs-load.xlsx", MinimalXlsx.Create(), owner, ct)
            ?? throw new InvalidOperationException("Could not create the load workbook.");
        var grants = head.Security.Grants.SetItems(Enumerable.Range(1, Members - 1).Select(i =>
            new KeyValuePair<string, DocumentAccess>(Actor(i), DocumentAccess.Read | DocumentAccess.Write)));
        var admission = new DocumentActorAdmission(owner.Identity, head.ResourceId, head.LifecycleGeneration,
            head.Security.AuthorizationPolicy, DocumentAccess.Read | DocumentAccess.Write)
        {
            StateVersion = head.StateVersion, AuthorityGeneration = head.AuthorityGeneration,
        };
        var result = await provider.Documents.ExecuteControlAsync(new DocumentControlCommand.SetPermissions(head.ResourceId,
            admission, head.Security with { Grants = grants }, head.AuthorityGeneration), ct);
        Check(result.Changed, $"Could not grant workbook access ({result.ErrorCode}).");
        return head;
    }

    private static string Actor(int index) => FormattableString.Invariant($"bench:ocs-{index:D2}");
    private static SubjectIdentity Identity(string actor) => new(actor, actor, actor);

    private static async Task<WebApplication> StartHostAsync(StorageProvider provider, Measurements measurements,
        DirectoryInfo keys, string redis, CancellationToken ct)
    {
        var builder = WebApplication.CreateBuilder(new WebApplicationOptions { EnvironmentName = "Production" });
        builder.WebHost.UseUrls("http://127.0.0.1:0");
        builder.Logging.ClearProviders().AddSimpleConsole().SetMinimumLevel(LogLevel.Error);
        builder.Services.AddAuthentication("bench").AddScheme<AuthenticationSchemeOptions, BenchmarkAuthentication>("bench", _ => { });
        builder.Services.AddDataProtection().PersistKeysToFileSystem(keys).SetApplicationName("CellBridge.OCS.Load");
        builder.Services.AddCellBridge(provider, multipleInstances: true, configure: options =>
        {
            options.PublicOrigin = Origin;
            options.OfficeRealTimeRedisConnectionString = redis;
            options.OfficeRealTimeRedisNamespace = "ocs-load";
            // Admit every member on this host so the load reaches the room.
            options.MaxConcurrentRequests = Members / 2;
        });

        var app = builder.Build();
        try
        {
            // Fixed loopback listeners model the two backends behind a single HTTPS origin.
            app.Use((context, next) =>
            {
                context.Request.Scheme = "https";
                return measurements.InvokeAsync(context, next);
            });
            app.UseAuthentication();
            app.UseAuthorization();
            app.MapCellBridge();
            await app.StartAsync(ct);
            return app;
        }
        catch
        {
            await app.DisposeAsync();
            throw;
        }
    }

    private static HttpClient CreateClient(WebApplication host)
    {
        var address = host.Services.GetRequiredService<IServer>().Features.Get<IServerAddressesFeature>()!.Addresses.Single();
        return new HttpClient(new SocketsHttpHandler { UseProxy = false, AllowAutoRedirect = false })
        {
            BaseAddress = new Uri(address),
            Timeout = TimeSpan.FromSeconds(60),
        };
    }

    private sealed class BenchmarkAuthentication(IOptionsMonitor<AuthenticationSchemeOptions> options, ILoggerFactory logger,
        UrlEncoder encoder) : AuthenticationHandler<AuthenticationSchemeOptions>(options, logger, encoder)
    {
        protected override Task<AuthenticateResult> HandleAuthenticateAsync()
        {
            if (!Request.Headers.TryGetValue(ActorHeader, out var actor) || actor.Count != 1)
                return Task.FromResult(AuthenticateResult.NoResult());
            var identity = Identity(actor.ToString());
            return Task.FromResult(AuthenticateResult.Success(new(new ClaimsPrincipal(new ClaimsIdentity(
            [
                new(CellBridgeActor.SubjectClaim, identity.Subject),
                new(ClaimTypes.Name, identity.Login),
                new(CellBridgeActor.DisplayNameClaim, identity.DisplayName),
            ], Scheme.Name)), Scheme.Name)));
        }
    }

    private static void Check(bool success, string message)
    {
        if (!success) throw new InvalidOperationException(message);
    }
}
