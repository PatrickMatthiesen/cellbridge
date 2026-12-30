using BenchmarkDotNet.Running;
using CellBridge.TestInfrastructure;

if (args.Length > 0 && args[0] == "--load-test")
    return await CellBridgeLoadTests.RunAsync(args[1..]);

if (args.Length > 0 && args[0] == "--ocs-load")
    return await OcsLoadDiagnostic.RunAsync(args[1..]);

// Build with dotnet build -c Release benchmark/CellBridge.Benchmarks.
// Run a single suite in a fresh process for comparable process-lifetime peak RSS:
// dotnet run -c Release --no-build --project benchmark/CellBridge.Benchmarks -- --perf-suite macro
// Replace macro with onenote, web, lists-pg, or lists-sql. Lists runs both providers.
// dotnet run -c Release --no-build --project benchmark/CellBridge.Benchmarks -- --change-feed pg
// Use sql for SQL Server. Both entry points default to all, with cumulative peak RSS.
// Database cases start disposable Aspire containers and require a working Docker runtime.
if (args.Length > 0 && args[0] == "--change-feed")
{
    return await ChangeFeedDiagnostics.RunAsync(args[1..]);
}

if (args.Length > 0 && args[0] == "--perf-suite")
{
    return await FormatAndCollaborationDiagnostics.RunAsync(args[1..]);
}

var inspect = args.Any(argument => argument is "--list" or "--help" or "-h");
if (inspect) return RunBenchmarks(args);

// Keep Aspire's health checks and telemetry out of measured child processes.
await using var environment = await PostgreSqlEnvironment.StartAsync(initializeListsRuntime: true);
var childEnvironment = new Dictionary<string, string?>
{
    [BenchmarkConnections.Documents] = environment.ConnectionString,
    [BenchmarkConnections.ListsAdmin] = environment.ListsConnectionString,
    [BenchmarkConnections.ListsRuntime] = environment.ListsRuntimeConnectionString,
};
var previous = childEnvironment.Keys.ToDictionary(name => name, Environment.GetEnvironmentVariable);
try
{
    foreach (var (name, value) in childEnvironment) Environment.SetEnvironmentVariable(name, value);
    return RunBenchmarks(args);
}
finally
{
    foreach (var (name, value) in previous) Environment.SetEnvironmentVariable(name, value);
}

static int RunBenchmarks(string[] args)
{
    var summaries = BenchmarkSwitcher.FromAssemblies([
        typeof(AllocationBenchmarks).Assembly,
        typeof(PostgreSqlPagingBenchmarks).Assembly,
        typeof(PostgreSqlContentReadBenchmarks).Assembly,
    ]).Run(args.Length == 0 ? ["--filter", "*"] : args).ToArray();

    return args.Any(argument => argument is "--list" or "--help" or "-h") ? 0 :
        summaries.Length == 0 || summaries.Any(summary => summary.HasCriticalValidationErrors ||
            summary.Reports.Length == 0 || summary.Reports.Any(report => !report.Success)) ? 1 : 0;
}
