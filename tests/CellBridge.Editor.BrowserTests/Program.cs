using System.Security.Cryptography;
using Aspire.Hosting;
using Aspire.Hosting.ApplicationModel;
using Aspire.Hosting.Dotnet;
using Aspire.Hosting.Testing;
using CellBridge.TestInfrastructure;

namespace CellBridge.Editor.BrowserTests;

internal static class Program
{
    private const string Login = "integration-writer";
    private const string Usage = "Usage: dotnet run --project tests/CellBridge.Editor.BrowserTests -- [word|excel|slides|--serve [--import-directory <path>]]";

    public static async Task<int> Main(string[] args)
    {
        if (args is ["--help"] or ["-h"])
        {
            Console.WriteLine(Usage);
            return 0;
        }

        if (args is not ([] or ["word"] or ["excel"] or ["slides"] or ["--serve"] or ["--serve", "--import-directory", _]))
        {
            Console.Error.WriteLine(Usage);
            return 2;
        }

        string[] importFiles = [];
        if (args is ["--serve", "--import-directory", var directory])
        {
            try
            {
                importFiles = GetImportFiles(directory);
            }
            catch (Exception exception) when (exception is ArgumentException or IOException or UnauthorizedAccessException)
            {
                Console.Error.WriteLine($"Invalid --import-directory path '{directory}'. {exception.Message}");
                return 2;
            }
        }

        var mode = args.FirstOrDefault();
        using var shutdown = new CancellationTokenSource();
        ConsoleCancelEventHandler cancel = (_, eventArgs) =>
        {
            eventArgs.Cancel = true;
            shutdown.Cancel();
        };
        Console.CancelKeyPress += cancel;
        try
        {
            return await RunAsync(mode, importFiles, shutdown.Token);
        }
        catch (OperationCanceledException) when (shutdown.IsCancellationRequested)
        {
            return mode == "--serve" ? 0 : 130;
        }
        catch (Exception exception)
        {
            Console.Error.WriteLine(exception);
            return 1;
        }
        finally
        {
            Console.CancelKeyPress -= cancel;
        }
    }

    private static string[] GetImportFiles(string path)
    {
        var directory = new DirectoryInfo(path);
        var ancestors = new Stack<DirectoryInfo>();
        for (DirectoryInfo? current = directory; current is not null; current = current.Parent)
            ancestors.Push(current);

        foreach (var ancestor in ancestors)
        {
            var attributes = File.GetAttributes(ancestor.FullName);
            if ((attributes & FileAttributes.ReparsePoint) != 0)
                throw new IOException($"Symbolic links and junctions are unsupported: '{ancestor.FullName}'.");
            if ((attributes & FileAttributes.Directory) == 0)
                throw new IOException($"Expected a directory at '{ancestor.FullName}'.");
        }

        return Directory.EnumerateFiles(directory.FullName, "*", new EnumerationOptions
            {
                AttributesToSkip = FileAttributes.ReparsePoint,
                IgnoreInaccessible = false,
            })
            .Where(file => !Path.GetFileName(file).StartsWith("~$", StringComparison.Ordinal)
                && Path.GetExtension(file).ToLowerInvariant() is ".docx" or ".xlsx" or ".pptx")
            .Order(StringComparer.Ordinal)
            .ToArray();
    }

    private static async Task<int> RunAsync(string? mode, string[] importFiles, CancellationToken shutdown)
    {
        using var startup = CancellationTokenSource.CreateLinkedTokenSource(shutdown);
        startup.CancelAfter(TimeSpan.FromMinutes(4));
        var token = startup.Token;
        var password = Convert.ToHexString(RandomNumberGenerator.GetBytes(24)) + "Aa1!";
        await using var builder = await PostgreSqlEnvironment.CreateBuilderAsync(token);
        builder.Configuration["Parameters:BrowserTestPassword"] = password;

        var root = Path.GetFullPath(Path.Combine(builder.AppHostDirectory, "../.."));
        var temporaryDirectory = Path.GetFullPath(builder.Configuration["Parameters:TemporaryDirectory"] ?? "artifacts/tmp", root);
        var database = builder.CreateResourceBuilder<PostgresDatabaseResource>("cellbridge");
        var initialization = builder.CreateResourceBuilder<DotnetProjectResource>("storage-init")
            .WithEnvironment("Storage__Provider", "PostgreSql");
        var webdemo = builder.CreateResourceBuilder<DotnetProjectResource>("webdemo");
        var appHost = webdemo.ApplicationBuilder;
        var adminProject = Path.Combine(root, "tools/CellBridge.Admin/CellBridge.Admin.csproj");
        var account = appHost.AddDotnetProject("test-account", adminProject,
                options => options.ExcludeLaunchProfile = true)
            .WithArgs("seed-test-user")
            .WithEnvironment("DOTNET_ENVIRONMENT", "Testing")
            .WithEnvironment("Seed__Password", appHost.AddParameter("BrowserTestPassword", secret: true))
            .WithEnvironment("Seed__UserCount", "1")
            .WithEnvironment("TMPDIR", temporaryDirectory)
            .WithEnvironment("TMP", temporaryDirectory)
            .WithEnvironment("TEMP", temporaryDirectory)
            .WithReference(database)
            .WaitForCompletion(initialization);
        var fixtureDirectory = Path.Combine(temporaryDirectory, $"browser-authoring-input-{Guid.NewGuid():N}");
        var import = appHost.AddDotnetProject("test-fixtures", adminProject,
                options => options.ExcludeLaunchProfile = true)
            .WithArgs("import-directory", "--directory", fixtureDirectory, "--owner", $"local:{Login}")
            .WithEnvironment("DOTNET_ENVIRONMENT", "Testing")
            .WithEnvironment("Storage__ContentProvider", "PostgreSql")
            .WithEnvironment("TMPDIR", temporaryDirectory)
            .WithEnvironment("TMP", temporaryDirectory)
            .WithEnvironment("TEMP", temporaryDirectory)
            .WithReference(database)
            .WaitForCompletion(account);
        webdemo.WithEnvironment("Storage__ContentProvider", "PostgreSql")
            .WithEnvironment("Storage__MultipleInstances", "false")
            .WithEnvironment("ConnectionStrings__lists", "")
            .WithEnvironment("Protocol__EnableOfficeRealTime", "false")
            .WaitForCompletion(import);

        Directory.CreateDirectory(fixtureDirectory);
        try
        {
            await BrowserRun.WriteFixturesAsync(fixtureDirectory, token);
            if (importFiles.Length > 0)
                CopyImportFiles(importFiles, fixtureDirectory, token);

            Console.WriteLine("Starting disposable WebDemo and PostgreSQL.");
            await using var application = await builder.BuildAsync(token);
            await application.StartAsync(token);
            var notifications = application.ResourceNotifications;
            await notifications.WaitForResourceAsync(import.Resource.Name,
                [KnownResourceStates.Finished, KnownResourceStates.Exited, KnownResourceStates.FailedToStart], token);
            if (!notifications.TryGetCurrentState(import.Resource.Name, out var imported) || imported.Snapshot.ExitCode != 0)
                throw new InvalidOperationException("The browser fixture import did not complete successfully.");

            await notifications.WaitForResourceHealthyAsync("webdemo", token);
            var origin = application.GetEndpoint("webdemo", "https");
            if (!origin.IsLoopback)
                throw new InvalidOperationException($"Expected a loopback WebDemo endpoint, got {origin}.");

            var library = new Uri(origin, "/library");
            if (mode == "--serve")
            {
                Console.WriteLine($"Open {library}");
                Console.WriteLine($"Login {Login}");
                Console.WriteLine($"Password {password}");
                Console.WriteLine("Press Ctrl+C to stop the site and remove its database.");
                await Task.Delay(Timeout.InfiniteTimeSpan, shutdown);
            }

            var evidenceDirectory = Path.Combine(root, "artifacts", "browser-editors", "authoring",
                $"{DateTime.UtcNow:yyyyMMdd-HHmmssfff}-{Environment.ProcessId}");
            return await BrowserRun.RunAsync(library, Login, password, mode, evidenceDirectory, shutdown);
        }
        finally
        {
            Directory.Delete(fixtureDirectory, recursive: true);
        }
    }

    private static void CopyImportFiles(string[] importFiles, string fixtureDirectory, CancellationToken cancellationToken)
    {
        var names = Directory.EnumerateFiles(fixtureDirectory)
            .Select(Path.GetFileName)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var file in importFiles)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var name = Path.GetFileName(file);
            if (!names.Add(name))
            {
                Console.WriteLine($"Skipped import '{name}' because the name is already in use.");
                continue;
            }

            File.Copy(file, Path.Combine(fixtureDirectory, name));
        }
    }
}
