using Microsoft.Extensions.Hosting;

const string usage = """
    Usage: CellBridge.Lists.Setup [--Lists:Provider PostgreSql|SqlServer] [--Lists:RuntimeRole ROLE]
    Set ConnectionStrings__lists with setup credentials. ConnectionStrings__lists-admin takes precedence.
    Use Lists__RuntimeRole for a separate, restricted runtime role.
    PostgreSql is the default. Pre-create the role or set Lists__RuntimePassword to provision it.
    SqlServer requires Lists__RuntimePassword to provision and verify the runtime login.
    """;
return await OperatorCommand.RunAsync(args, usage, RunAsync);

async Task RunAsync()
{
    // Preserve the host's supported configuration switches, but reject misspellings
    // before defaulting to PostgreSQL or loading any configuration.
    string[] allowed = ["Lists:Provider", "Lists:RuntimeRole", "Lists:RuntimePassword",
        "ConnectionStrings:lists", "ConnectionStrings:lists-admin"];
    var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    for (int i = 0; i < args.Length; i++)
    {
        var option = args[i].Split('=', 2);
        bool hasPrefix = option[0].StartsWith("--", StringComparison.Ordinal);
        if (!hasPrefix && option.Length != 2)
            throw new UsageException("Pass configuration as --name value or name=value.");
        var key = hasPrefix ? option[0][2..] : option[0];
        if (!allowed.Contains(key, StringComparer.OrdinalIgnoreCase))
            throw new UsageException("Unknown Lists setup option.");
        if (!seen.Add(key))
            throw new UsageException($"Duplicate option --{key}.");
        var value = option.Length == 2 ? option[1] : ++i < args.Length ? args[i] : null;
        if (string.IsNullOrWhiteSpace(value) || value.StartsWith("--", StringComparison.Ordinal) || value == "-h")
            throw new UsageException($"Supply a value for --{key}.");
    }

    var builder = Host.CreateApplicationBuilder(args);
    await ListsInitialization.RunAsync(builder.Configuration, allowExistingRole: true);
}
