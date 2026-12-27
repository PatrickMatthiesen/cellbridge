using System.Globalization;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;
using Microsoft.Extensions.Configuration;
using Npgsql;

const string usage = """
    Usage: CellBridge.Storage.Portability <command> [options]
      export|validate|import|migrate --archive PATH --context JSON-FILE
      restore-version --resource-id GUID --revision N --expected-revision N --operation-key KEY --subject SUBJECT
    validate runs offline. Set ConnectionStrings__cellbridge for export, import or restore-version.
    migrate uses ConnectionStrings__source and ConnectionStrings__destination. See docs/provider-portability.md.
    """;
return await OperatorCommand.RunAsync(args, usage, RunAsync, ["export", "validate", "import", "migrate", "restore-version"]);

async Task RunAsync()
{
    var options = args[0] == "restore-version"
        ? OperatorCommand.Parse(args, ["resource-id", "revision", "expected-revision", "operation-key", "subject"])
        : OperatorCommand.Parse(args, ["archive", "context"]);
    var configuration = new ConfigurationBuilder().AddEnvironmentVariables().Build();
    var sources = new List<NpgsqlDataSource>();
    StorageProvider Provider(string name)
    {
        var section = configuration.GetSection(name == "cellbridge" ? "Storage" : name + ":Storage");
        var limits = section.Get<StorageLimits>() ?? new();
        var connection = configuration.GetConnectionString(name) ?? throw new OperatorException($"Set ConnectionStrings__{name}.");
        var source = NpgsqlDataSource.Create(connection); sources.Add(source);
        IContentStore content = section["ContentProvider"]?.ToLowerInvariant() switch
        {
            null or "postgresql" => new PostgreSqlContentStore(source, limits.MaxObjectBytes),
            "filesystem" => new PostgreSqlFileSystemContentStore(source, section["ContentRoot"] ??
                throw new OperatorException("Filesystem recovery requires ContentRoot."), limits.MaxObjectBytes, section.GetValue("SharedContent", false)),
            _ => throw new OperatorException("Unknown recovery content provider."),
        };
        // Keep native chunk validation on the repository connection for database content.
        var state = new PostgreSqlStateStore(source, limits, validationContent: content as PostgreSqlFileSystemContentStore);
        return new(state, content, limits);
    }
    try
    {
        object result;
        if (args[0] == "restore-version")
        {
            if (!Guid.TryParse(options["resource-id"], out var id) || id == Guid.Empty)
                throw new UsageException("Supply a nonempty GUID for --resource-id.");
            if (!ulong.TryParse(options["revision"], NumberStyles.None, CultureInfo.InvariantCulture, out var revision) || revision == 0 ||
                !ulong.TryParse(options["expected-revision"], NumberStyles.None, CultureInfo.InvariantCulture, out var expected) || expected == 0)
                throw new UsageException("--revision and --expected-revision must be positive integers.");
            if (options["operation-key"].Length > 256)
                throw new UsageException("--operation-key must be at most 256 characters.");
            var provider = Provider("cellbridge");
            await provider.Documents.CheckHealthAsync();
            var subject = options["subject"];
            // Trusted operator identifies the actor; the regular restore API still enforces stored Write access.
            var restored = await new CellBridgeDocumentService(provider).RestoreRevisionAsync(id, revision, expected, options["operation-key"],
                new(new SubjectIdentity(subject, subject, subject)));
            result = new { restored.Revision.ResourceId, restored.Revision.RevisionNumber, restored.IsReplay };
        }
        else
        {
            RecoveryContext context;
            try { context = RecoveryJson.Read<RecoveryContext>(await File.ReadAllBytesAsync(options["context"])); }
            catch (StorageCorruptionException) { throw new OperatorException("Invalid recovery JSON in --context."); }
            var archive = options["archive"];
            var limits = configuration.GetSection("Storage").Get<StorageLimits>() ?? new();
            var portable = new PortableArchive(limits, configuration.GetSection("Recovery").Get<PortableRecoveryLimits>());
            result = args[0] switch
            {
                "export" => await portable.ExportAsync(Provider("cellbridge"), archive, context),
                "validate" => await portable.ValidateAsync(archive, context),
                "import" => await portable.ImportAsync(Provider("cellbridge"), archive, context),
                "migrate" => await portable.MigrateAsync(Provider("source"), Provider("destination"), archive, context),
                _ => throw new ArgumentException("Unknown command."),
            };
        }
        // Print only public IDs, counts and digests. Never connection strings, permission records or context secrets.
        Console.WriteLine(JsonSerializer.Serialize(result));
    }
    finally { foreach (var source in sources) await source.DisposeAsync(); }
}
