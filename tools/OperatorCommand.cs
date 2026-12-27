using System.Data.Common;
using System.Text.Json;

// Only operator-authored diagnostics may include details. Provider exceptions can
// contain connection strings, SQL, file contents or account information.
internal sealed class UsageException(string message) : Exception(message);
internal sealed class OperatorException(string message) : Exception(message);

internal static class OperatorCommand
{
    internal static async Task<int> RunAsync(string[] args, string usage, Func<Task> run,
        string[]? commands = null, bool requireCommand = true)
    {
        if (args is ["--help" or "-h"] ||
            args is [var command, "--help" or "-h"] && commands?.Contains(command) == true)
        {
            Console.WriteLine(usage);
            return 0;
        }

        try
        {
            if (requireCommand && commands is not null && (args.Length == 0 || !commands.Contains(args[0])))
                throw new UsageException(args.Length == 0 ? "Supply a command." : "Unknown command.");
            await run();
            return 0;
        }
        catch (UsageException error)
        {
            Console.Error.WriteLine(error.Message);
            Console.Error.WriteLine(usage);
            return 2;
        }
        catch (Exception error)
        {
            Console.Error.WriteLine(error switch
            {
                OperatorException => error.Message,
                DbException or TimeoutException => "Database operation failed. Check the connection, schema and operator permissions.",
                FileNotFoundException or DirectoryNotFoundException => "File or directory not found. Check the supplied paths.",
                UnauthorizedAccessException => "Access denied. Check the operator permissions.",
                JsonException => "Invalid JSON. Check the input format.",
                IOException io => DescribeIOException(io),
                _ => "Operation failed. Check the configuration, input data and schema. See --help.",
            });
            return 1;
        }
    }

    // Lists.Setup also links this file and has no document storage dependency.
    // Use fixed diagnostics even when a provider includes sensitive details in an error.
    internal static string DescribeIOException(IOException error) => error.GetType().FullName switch
    {
        "CellBridge.Storage.Abstractions.RecoveryConflictException" => error.Message switch
        {
            "Recovery requires expired editor sessions and leases. Preserve the archive and retry after expiry." =>
                "Active editor sessions or leases block recovery. Wait for them to expire, then import the same archive.",
            "Recovery destination must be empty, including retired identities and recovery receipts." or
            "Recovery requires an empty normalized document namespace and receipt ledger." or
            "Recovery requires an empty destination, including retired identities and recovery receipts." =>
                "Recovery destination is not empty. Choose an empty destination without retired identities or recovery receipts.",
            _ => "Recovery conflict. Check the trusted context, destination identities and recovery receipts.",
        },
        "CellBridge.Storage.Abstractions.StorageCorruptionException" =>
            "Storage integrity check failed. Verify the archive and stored content before retrying.",
        "CellBridge.Storage.Abstractions.StorageQuotaExceededException" =>
            "Storage quota exceeded. Check storage and recovery limits against the input size and retained history.",
        "CellBridge.Storage.Abstractions.StorageUnavailableException" when error.Message.Contains("outcome is unknown", StringComparison.Ordinal) =>
            "Commit outcome is unknown. Preserve the original input and verify the operation receipt before retrying.",
        "CellBridge.Storage.Abstractions.StorageUnavailableException" =>
            "Storage unavailable. Check the connection, storage schema and provider configuration.",
        _ => "Could not read or write the data. Check paths and permissions.",
    };

    internal static Dictionary<string, string> Parse(string[] args, string[] required, params string[] optional)
    {
        var values = new Dictionary<string, string>(StringComparer.Ordinal);
        for (int i = 1; i < args.Length; i += 2)
        {
            if (!args[i].StartsWith("--", StringComparison.Ordinal))
                throw new UsageException("Pass options as --name value.");
            var key = args[i][2..];
            if (!required.Contains(key) && !optional.Contains(key))
                throw new UsageException("Unknown option for " + args[0] + ".");
            if (i + 1 == args.Length || string.IsNullOrWhiteSpace(args[i + 1]) ||
                args[i + 1].StartsWith("--", StringComparison.Ordinal) || args[i + 1] == "-h")
                throw new UsageException($"Missing value for --{key}.");
            if (!values.TryAdd(key, args[i + 1]))
                throw new UsageException($"Duplicate option --{key}.");
        }
        foreach (var key in required)
            if (!values.ContainsKey(key))
                throw new UsageException($"Missing --{key}.");
        return values;
    }
}
