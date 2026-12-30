using System.Data.Common;
using System.Diagnostics;
using Microsoft.AspNetCore.Http;
using Npgsql;

internal static partial class OcsLoadDiagnostic
{
    private sealed class Measurements
    {
        private readonly AsyncLocal<Operation?> request = new();
        private Phase? phase;

        public async Task InvokeAsync(HttpContext context, RequestDelegate next)
        {
            var active = Volatile.Read(ref phase);
            if (active is null || !active.Operations.TryGetValue(context.Request.Headers["MOCSI-Override"].ToString(), out var operation))
            {
                await next(context);
                return;
            }

            request.Value = operation;
            try { await next(context); }
            finally { request.Value = null; }
        }

        public async Task MeasureAsync(string name, string[] operations, Func<Phase, Task> run)
        {
            var active = new Phase(operations);
            Volatile.Write(ref phase, active);
            long allocated = GC.GetTotalAllocatedBytes(precise: true);
            long start = Stopwatch.GetTimestamp();
            try { await run(active); }
            finally
            {
                var elapsed = Stopwatch.GetElapsedTime(start);
                long bytes = GC.GetTotalAllocatedBytes(precise: true) - allocated;
                Volatile.Write(ref phase, null);
                active.Write(name, elapsed, bytes);
            }
        }

        public void CountSql()
        {
            if (request.Value is { } operation) Interlocked.Increment(ref operation.SqlCommands);
        }
    }

    private sealed class Phase(string[] operations)
    {
        public Dictionary<string, Operation> Operations { get; } = operations.ToDictionary(name => name, _ => new Operation());

        public async Task<T> AttemptAsync<T>(string operation, Func<Task<T>> send, Func<T, bool>? declined = null)
        {
            var stats = Operations[operation];
            long start = Stopwatch.GetTimestamp();
            try
            {
                var reply = await send();
                stats.Record(start, declined?.Invoke(reply) == true ? Outcome.Conflict : Outcome.Success);
                return reply;
            }
            catch
            {
                stats.Record(start, Outcome.Error);
                throw;
            }
        }

        public void VerifySql() =>
            Check(Operations.Values.All(op => op.SqlCommands > 0), "No database commands were observed for a measured operation.");

        public void Write(string name, TimeSpan elapsed, long allocated)
        {
            int attempts = Operations.Values.Sum(op => op.Attempts);
            Console.WriteLine(FormattableString.Invariant(
                $"  {name} | elapsed={elapsed.TotalSeconds:F2}s | process allocated={Average(allocated, attempts):F0} B/attempt"));
            foreach (var (nameOfOp, op) in Operations)
            {
                if (op.Attempts == 0) continue;
                op.Samples.Sort();
                double p95 = op.Samples[(int)Math.Ceiling(op.Attempts * 0.95) - 1];
                Console.WriteLine(FormattableString.Invariant(
                    $"    {nameOfOp,-12} | ok={op.Successes} conflicts needing retry={op.Conflicts} errors={op.Errors} | p50={DiagnosticMeasurements.Median(op.Samples):F2}ms p95={p95:F2}ms | SQL={Average(op.SqlCommands, op.Attempts):F2} commands/attempt ({op.SqlCommands} total)"));
            }

            static double Average(long total, int divisor) => divisor == 0 ? double.NaN : total / (double)divisor;
        }
    }

    private enum Outcome { Success, Conflict, Error }

    private sealed class Operation
    {
        public readonly List<double> Samples = [];
        public long SqlCommands;
        public int Successes, Conflicts, Errors;
        public int Attempts => Samples.Count;

        public void Record(long start, Outcome outcome)
        {
            double elapsed = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
            lock (Samples)
            {
                Samples.Add(elapsed);
                switch (outcome)
                {
                    case Outcome.Success: Successes++; break;
                    case Outcome.Conflict: Conflicts++; break;
                    case Outcome.Error: Errors++; break;
                }
            }
        }
    }

    private sealed record PageWrite(long Version, long DataBytes, long ReceiptBytes)
    {
        public void Verify(PageWrite before, int acceptedUpdates) =>
            Check(Version - before.Version == acceptedUpdates && DataBytes > 0 && ReceiptBytes > 0,
                "Committed room versions or collaboration page writes did not agree with the accepted UPDATE replies.");
    }

    private static async Task<PageWrite> ReadLatestPageWriteAsync(Func<DbConnection> connect, Guid id, CancellationToken ct)
    {
        // The latest transaction's pages have not been overwritten by later edits.
        // Include headers, data pages and both receipt layouts. Null tombstones contribute zero bytes.
        await using var connection = connect();
        await connection.OpenAsync(ct);
        await using var command = connection.CreateCommand();
        command.CommandText = connection is NpgsqlConnection
            ? """
              SELECT r."Version", COALESCE(SUM(octet_length(p."Data")), 0),
                     COALESCE(SUM(CASE WHEN p."Key" LIKE 'r:%' THEN octet_length(p."Data") ELSE 0 END), 0)
              FROM cellbridge_repository_collaboration r
              LEFT JOIN cellbridge_repository_collaboration_pages p
                  ON p."ResourceId" = r."ResourceId" AND p."Version" = r."Version"
              WHERE r."ResourceId" = @resource
              GROUP BY r."Version";
              """
            : """
              SELECT r.[Version], COALESCE(SUM(CAST(DATALENGTH(p.[Data]) AS bigint)), 0),
                     COALESCE(SUM(CASE WHEN p.[Key] LIKE 'r:%' THEN CAST(DATALENGTH(p.[Data]) AS bigint) ELSE 0 END), 0)
              FROM cellbridge_documents.repository_collaboration r
              LEFT JOIN cellbridge_documents.repository_collaboration_pages p
                  ON p.[ResourceId] = r.[ResourceId] AND p.[Version] = r.[Version]
              WHERE r.[ResourceId] = @resource
              GROUP BY r.[Version];
              """;
        var resource = command.CreateParameter();
        resource.ParameterName = "@resource";
        resource.Value = id;
        command.Parameters.Add(resource);
        await using var reader = await command.ExecuteReaderAsync(ct);
        Check(await reader.ReadAsync(ct), "The workbook has no committed collaboration room.");
        return new(reader.GetInt64(0), reader.GetInt64(1), reader.GetInt64(2));
    }

    private static NpgsqlDataSource TracedPostgreSql(string connectionString)
    {
        var builder = new NpgsqlDataSourceBuilder(connectionString);
        builder.ConfigureTracing(tracing => tracing
            .ConfigureCommandEnrichmentCallback((activity, _) => activity.SetTag("bench.ocs.sql", true))
            .ConfigureBatchEnrichmentCallback((activity, _) => activity.SetTag("bench.ocs.sql", true)));
        return builder.Build();
    }

    private static ActivityListener ListenToPostgreSql(Measurements measurements)
    {
        var listener = new ActivityListener
        {
            ShouldListenTo = source => source.Name == "Npgsql",
            Sample = (ref ActivityCreationOptions<ActivityContext> _) => ActivitySamplingResult.AllData,
            ActivityStopped = activity =>
            {
                if (activity.GetTagItem("bench.ocs.sql") is true) measurements.CountSql();
            },
        };
        ActivitySource.AddActivityListener(listener);
        return listener;
    }

    private sealed class SqlServerCommandListener : IDisposable, IObserver<DiagnosticListener>,
        IObserver<KeyValuePair<string, object?>>
    {
        private const string CommandBefore = "Microsoft.Data.SqlClient.WriteCommandBefore";
        private readonly Measurements measurements;
        private readonly IDisposable subscription;
        private readonly List<IDisposable> listeners = [];

        public SqlServerCommandListener(Measurements measurements)
        {
            this.measurements = measurements;
            subscription = DiagnosticListener.AllListeners.Subscribe(this);
        }

        public void OnNext(DiagnosticListener listener)
        {
            if (listener.Name == "SqlClientDiagnosticListener")
                listeners.Add(listener.Subscribe(this, name => name == CommandBefore));
        }

        public void OnNext(KeyValuePair<string, object?> item)
        {
            if (item.Key == CommandBefore) measurements.CountSql();
        }

        public void OnError(Exception error) { }
        public void OnCompleted() { }

        public void Dispose()
        {
            subscription.Dispose();
            foreach (var listener in listeners) listener.Dispose();
        }
    }
}
