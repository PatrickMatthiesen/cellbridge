namespace CellBridge.Admin;

internal static class AdminArguments
{
    internal static readonly string[] Commands = ["create-user", "create-entra-user", "link-entra-user",
        "set-user", "grant", "set-owner", "import-directory", "seed-test-user"];

    internal const string Usage = """
        Usage: CellBridge.Admin <command> [options]
          create-user --login NAME --display-name NAME [--id ID] [--can-create true|false]
          create-entra-user --login NAME --display-name NAME --tenant-id GUID --object-id GUID [--id ID] [--can-create true|false]
          link-entra-user --subject local:ID --tenant-id GUID --object-id GUID
          set-user --subject local:ID [--enabled true|false] [--can-create true|false] [--display-name NAME]
          grant --subject local:ID --resource-id GUID --access none|read|write
          set-owner --subject local:ID --resource-id GUID
          import-directory --directory PATH --owner local:ID [--resume-directory PATH]
          seed-test-user (Testing environment only)
        Use a separate private --resume-directory to retry interrupted imports.
        Set ConnectionStrings__cellbridge with operator credentials.
        create-user reads a password line from stdin. set-user requires at least one change.
        """;

    internal static Dictionary<string, string> Parse(string[] args)
    {
        var values = args[0] switch
        {
            "create-user" => OperatorCommand.Parse(args, ["login", "display-name"], "id", "can-create"),
            "create-entra-user" => OperatorCommand.Parse(args, ["login", "display-name", "tenant-id", "object-id"], "id", "can-create"),
            "link-entra-user" => OperatorCommand.Parse(args, ["subject", "tenant-id", "object-id"]),
            "set-user" => OperatorCommand.Parse(args, ["subject"], "enabled", "can-create", "display-name"),
            "grant" => OperatorCommand.Parse(args, ["subject", "resource-id", "access"]),
            "set-owner" => OperatorCommand.Parse(args, ["subject", "resource-id"]),
            "import-directory" => OperatorCommand.Parse(args, ["directory", "owner"], "resume-directory"),
            "seed-test-user" => OperatorCommand.Parse(args, []),
            _ => throw new UsageException("Unknown Admin command."),
        };
        if (args[0] == "set-user" && values.Count == 1)
            throw new UsageException("Supply at least one of --enabled, --can-create or --display-name.");
        foreach (var (key, value) in values)
        {
            switch (key)
            {
                case "can-create" or "enabled" when !bool.TryParse(value, out _):
                    throw new UsageException($"Supply true or false for --{key}.");
                case "tenant-id" or "object-id" or "resource-id" when !Guid.TryParse(value, out var id) || id == Guid.Empty:
                    throw new UsageException($"Supply a nonempty GUID for --{key}.");
                case "owner" or "subject" when !value.StartsWith("local:", StringComparison.Ordinal) ||
                    string.IsNullOrWhiteSpace(value[6..]):
                    throw new UsageException($"Supply --{key} as local:ID.");
                case "access" when value is not ("none" or "read" or "write"):
                    throw new UsageException("Access must be none, read or write.");
            }
        }
        return values;
    }
}
