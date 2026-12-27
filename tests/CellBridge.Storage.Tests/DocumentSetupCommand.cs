using System.Diagnostics;

namespace CellBridge.Storage.Tests;

internal static class DocumentSetupCommand
{
    internal static async Task RunAsync(Dictionary<string, string> settings, bool expectSuccess = true)
    {
        var root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../.."));
        var configuration = new DirectoryInfo(AppContext.BaseDirectory).Parent!.Name;
        var start = new ProcessStartInfo("dotnet")
        {
            UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true,
        };
        start.ArgumentList.Add(Path.Combine(root, "tools/CellBridge.Storage.Setup/bin", configuration,
            "net11.0/CellBridge.Storage.Setup.dll"));
        foreach (var key in start.Environment.Keys.Where(key =>
            key.StartsWith("Storage__", StringComparison.OrdinalIgnoreCase) ||
            key.StartsWith("ConnectionStrings__", StringComparison.OrdinalIgnoreCase)).ToArray())
            start.Environment.Remove(key);
        foreach (var (key, value) in settings) start.Environment[key] = value;

        using var process = Process.Start(start)!;
        var output = process.StandardOutput.ReadToEndAsync();
        var errors = process.StandardError.ReadToEndAsync();
        try { await process.WaitForExitAsync().WaitAsync(TimeSpan.FromSeconds(60)); }
        finally { if (!process.HasExited) process.Kill(entireProcessTree: true); }
        await Task.WhenAll(output, errors);
        Assert.Equal(expectSuccess ? 0 : 1, process.ExitCode);
        if (expectSuccess) Assert.Contains("schema version 1", await output);
    }
}
