using System.Diagnostics;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;
using CellBridge.TestFixtures;
using Npgsql;

namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
public sealed class PortabilityToolTests
{
    [PostgreSqlFact]
    public Task PublicCommandsExportValidateImportRetryAndPublishRestoredVersion() =>
        BudgetAndQueryTests.WithDatabase(new(), async source =>
        await BudgetAndQueryTests.WithDatabase(new(), async destination =>
        {
            using var files = new PortabilityTests.TemporaryFiles();
            var provider = new StorageProvider(new PostgreSqlStateStore(source), new PostgreSqlContentStore(source));
            var document = (await new CellBridgeDocumentService(provider).CreateAsync("/operator.docx", MinimalDocx.Create(), TestActor.Value))!;
            await File.WriteAllTextAsync(files.Path("context.json"), JsonSerializer.Serialize(PortabilityTests.Context));
            var context = new[] { "--archive", files.Path("operator.zip"), "--context", files.Path("context.json") };
            await Command("export", source.ConnectionString, context);
            await Command("validate", null, context);
            var imported = await Command("import", destination.ConnectionString, context);
            await Command("restore-version", destination.ConnectionString,
                ["--resource-id", document.ResourceId.ToString(), "--revision", "1", "--expected-revision", "1",
                 "--operation-key", "operator-recovery", "--subject", TestActor.Value.Identity.Subject]);
            var restored = (await ((IDocumentRepository)new PostgreSqlStateStore(destination)).FindAsync(new DocumentIdentity.Resource(document.ResourceId)))!;
            Assert.Equal(2UL, restored.LatestRevisionNumber);
            Assert.Equal(imported, await Command("import", destination.ConnectionString, context));
        }));

    [Theory]
    [InlineData("import")]
    [InlineData("migrate")]
    public Task FileSystemDestinationReopensCurrentAndHistoricalPackages(string command) =>
        BudgetAndQueryTests.WithDatabase(new(), async source =>
        await BudgetAndQueryTests.WithDatabase(new(), async destination =>
        {
            using var files = new PortabilityTests.TemporaryFiles();
            var provider = new StorageProvider(new PostgreSqlStateStore(source), new PostgreSqlContentStore(source));
            var service = new CellBridgeDocumentService(provider);
            var first = (await service.CreateAsync("/history.docx", MinimalDocx.Create("old"), TestActor.Value))!;
            var latest = await RevisionHistoryTests.Save(service, first, "new");
            Assert.NotEqual(first.Package.PackageDigest, latest.Package.PackageDigest);

            var root = files.Path("content");
            await File.WriteAllTextAsync(files.Path("context.json"), JsonSerializer.Serialize(PortabilityTests.Context));
            string[] args = ["--archive", files.Path("operator.zip"), "--context", files.Path("context.json")];
            if (command == "import") await Command("export", source.ConnectionString, args);
            await Command(command, destination.ConnectionString, args, root, command == "migrate" ? source.ConnectionString : null);

            var content = new PostgreSqlFileSystemContentStore(destination, root);
            var reopened = new CellBridgeDocumentService(new(new PostgreSqlStateStore(destination, validationContent: content), content));
            foreach (var revision in new ulong?[] { null, 1 })
            {
                await using var opened = await reopened.OpenDocumentAsync(new DocumentIdentity.Resource(first.ResourceId), revision, TestActor.Value);
                using var actual = new MemoryStream();
                await opened.Content.CopyToAsync(actual);
                Assert.Equal(await StorageTestDocuments.PackageAsync(provider, revision is null ? latest.Package : first.Package), actual.ToArray());
            }
        }));

    [PostgreSqlFact]
    public Task ImportExplainsActiveLeasesAndOccupiedDestinations()
        => BudgetAndQueryTests.WithDatabase(new(), async source =>
        await BudgetAndQueryTests.WithDatabase(new(), async destination =>
        {
            using var files = new PortabilityTests.TemporaryFiles();
            var provider = new StorageProvider(new PostgreSqlStateStore(source), new PostgreSqlContentStore(source));
            var service = new CellBridgeDocumentService(provider);
            var first = (await service.CreateAsync("/private.docx", MinimalDocx.Create(), TestActor.Value))!;
            Assert.True((await new SharedDocumentLocks(service).ApplyAsync(first.ResourceId, HostLockOperation.Acquire,
                "private-lock", TestActor.Value)).Success);
            await File.WriteAllTextAsync(files.Path("context.json"), JsonSerializer.Serialize(PortabilityTests.Context));
            string[] args = ["--archive", files.Path("private.zip"), "--context", files.Path("context.json")];
            await Command("export", source.ConnectionString, args);
            var blocked = await Command("import", destination.ConnectionString, args, expectFailure: true);
            Assert.Contains("expire", blocked);
            var occupied = await Command("import", source.ConnectionString, args, expectFailure: true);
            Assert.Contains("empty destination", occupied);
            Assert.DoesNotContain("private", blocked + occupied);
            Assert.DoesNotContain(files.Path(""), blocked + occupied);
        }));

    private static async Task<string> Command(string command, string? connectionString, string[] arguments,
        string? contentRoot = null, string? migrationSource = null, bool expectFailure = false)
    {
        var root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../.."));
        var configuration = new DirectoryInfo(AppContext.BaseDirectory.TrimEnd(Path.DirectorySeparatorChar)).Parent!.Name;
        var executable = Path.Combine(root, "tools/CellBridge.Storage.Portability/bin", configuration, "net11.0/CellBridge.Storage.Portability.dll");
        var start = new ProcessStartInfo("dotnet") { RedirectStandardOutput = true, RedirectStandardError = true, UseShellExecute = false };
        start.ArgumentList.Add(executable); start.ArgumentList.Add(command);
        foreach (var argument in arguments) start.ArgumentList.Add(argument);
        foreach (var key in start.Environment.Keys.Where(k => k.StartsWith("Storage__", StringComparison.OrdinalIgnoreCase) ||
            k.StartsWith("source__Storage__", StringComparison.OrdinalIgnoreCase) || k.StartsWith("destination__Storage__", StringComparison.OrdinalIgnoreCase) ||
            k.StartsWith("Recovery__", StringComparison.OrdinalIgnoreCase) || k.StartsWith("ConnectionStrings__", StringComparison.OrdinalIgnoreCase)).ToArray())
            start.Environment.Remove(key);
        if (connectionString is not null)
        {
            // NpgsqlDataSource.ConnectionString omits the password. Keep the runner's credentials private,
            // and retain only this test's disposable database name for the child process.
            static string PrivateConnection(string connection) =>
                new NpgsqlConnectionStringBuilder(Environment.GetEnvironmentVariable("ConnectionStrings__cellbridge")!)
                    { Database = new NpgsqlConnectionStringBuilder(connection).Database }.ConnectionString;
            var target = migrationSource is null ? "cellbridge" : "destination";
            start.Environment["ConnectionStrings__" + target] = PrivateConnection(connectionString);
            if (migrationSource is not null) start.Environment["ConnectionStrings__source"] = PrivateConnection(migrationSource);
            if (contentRoot is not null)
            {
                var prefix = migrationSource is null ? "Storage__" : "destination__Storage__";
                start.Environment[prefix + "ContentProvider"] = "FileSystem";
                start.Environment[prefix + "ContentRoot"] = contentRoot;
            }
        }
        using var process = Process.Start(start)!;
        var output = process.StandardOutput.ReadToEndAsync(); var errors = process.StandardError.ReadToEndAsync();
        await process.WaitForExitAsync().WaitAsync(TimeSpan.FromSeconds(30));
        if (expectFailure)
        {
            Assert.Equal(1, process.ExitCode);
            Assert.Empty(await output);
            return (await errors).Trim();
        }
        Assert.True(process.ExitCode == 0, await errors);
        return (await output).Trim();
    }
}
