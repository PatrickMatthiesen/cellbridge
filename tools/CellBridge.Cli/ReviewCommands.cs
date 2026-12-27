using System.Globalization;
using System.Net;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.Client;
using CellBridge.Client.Word;

static class ReviewCommands
{
    internal const string Usage = """
        cellbridge --backend native word revisions list|accept|reject <document-guid-or-editor-url> --server <https-origin> [--prefix <path>] [--json]
        cellbridge --backend office word revisions list|accept|reject <document-url> [--server <origin>] [--wam] [--json]
        Accept and reject require --version <version> --source <number> --id <id>.
        """;

    internal static async Task<int> RunAsync(string? backend, string[] args, CancellationToken ct)
    {
        if (args is ["--help" or "-h"] or ["list" or "accept" or "reject", "--help" or "-h"])
        {
            Console.WriteLine(Usage);
            return 0;
        }

        bool json = args.Contains("--json", StringComparer.Ordinal);
        Result result;
        try
        {
            ct.ThrowIfCancellationRequested();
            if (backend is null)
                throw new ArgumentException("Word revisions requires --backend office or --backend native. See word revisions --help.");
            var command = Parse(backend, args);
            var mount = Environment.GetEnvironmentVariable("CELLBRIDGE_PATH_BASE") ?? "";
            result = backend == "native" ? await RunNativeAsync(command, mount, ct) : await RunOfficeAsync(command, mount, ct);
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested)
        {
            result = Cancelled();
        }
        catch (ArgumentException error)
        {
            result = new(2, "usage", error.Message);
        }
        catch (UnauthorizedAccessException)
        {
            result = new(1, "accessDenied", "The server denied sign-in or access to the Word document.");
        }
        catch (NotSupportedException)
        {
            result = new(1, "unsupported", "This Word review operation is unsupported by the backend.");
        }
        catch (HttpRequestException error) when (error.StatusCode is HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden)
        {
            result = new(1, "accessDenied", "The server denied access to the Word document.");
        }
        catch (Exception error) when (CliErrors.IsExpected(error))
        {
            result = new(1, "requestFailed", error is JsonException
                ? "The server returned invalid JSON for Word revisions." : CliErrors.Describe(error));
        }

        if (result.Message is not null)
            Console.Error.WriteLine(result.Message);
        if (json)
            Console.WriteLine(JsonSerializer.Serialize(result, JsonSerializerOptions.Web));
        else if (result.ExitCode == 0)
            PrintResult(result);
        return result.ExitCode;
    }

    private static async Task<Result> RunNativeAsync(Command command, string mount, CancellationToken ct)
    {
        using var client = new NativeWordReviewClient(command.Server!, mount, command.Prefix);
        var id = client.GetDocumentId(command.Document);
        var login = Environment.GetEnvironmentVariable("CELLBRIDGE_LOGIN");
        var password = Environment.GetEnvironmentVariable("CELLBRIDGE_PASSWORD");
        bool passwordStdin = Enabled("CELLBRIDGE_PASSWORD_STDIN");
        if (IsSharePoint || HasValue("CELLBRIDGE_BEARER_TOKEN") || HasValue("CELLBRIDGE_WLID_TICKET") ||
            Enabled("CELLBRIDGE_USE_DEFAULT_CREDENTIALS") || HasValue("CELLBRIDGE_CELLSTORAGE_ENDPOINT"))
            throw new ArgumentException("Native Word review uses WebDemo cookie sign-in. Clear the Office credential and transport settings.");
        if (passwordStdin && password is not null)
            throw new ArgumentException("Choose CELLBRIDGE_PASSWORD or CELLBRIDGE_PASSWORD_STDIN.");
        if (string.IsNullOrWhiteSpace(login))
            throw new ArgumentException("Set CELLBRIDGE_LOGIN for native Word review.");
        if (passwordStdin)
            password = await Console.In.ReadLineAsync(ct);
        if (string.IsNullOrEmpty(password))
            throw new ArgumentException("Supply a WebDemo password through CELLBRIDGE_PASSWORD or CELLBRIDGE_PASSWORD_STDIN.");

        await client.SignInAsync(login, password, ct);
        return await ExecuteAsync(client.ForDocument(id), command, ct);
    }

    private static async Task<Result> RunOfficeAsync(Command command, string mount, CancellationToken ct)
    {
        if (!TryHttpUrl(command.Document, out var document))
            throw new ArgumentException("Supply an absolute Office document URL without credentials, a query or a fragment.");
        var origin = new Uri(document.GetLeftPart(UriPartial.Authority));
        if (command.Server is { } server && server != origin)
            throw new ArgumentException("--server must match the Office document origin.");

        bool readOnlyProvider = command.Wam || IsSharePoint ||
            document.IdnHost.Equals("d.docs.live.net", StringComparison.OrdinalIgnoreCase);
        if (command.Decision.HasValue && readOnlyProvider)
            return new(1, "unsupported", "Office review writes require a CellBridge server with conditional review support.");
        ValidateOfficeCredentials();

        using var connection = await EmulatorConnection.ConnectAsync(origin, mount, ct, wam: command.Wam);
        var documentSession = await CellBridgeDocumentSession.OpenAsync(connection.Transport, document, new()
        {
            Mode = readOnlyProvider ? CellBridgeDocumentSessionMode.Reader : CellBridgeDocumentSessionMode.LazyWriter,
            EnableRealTime = false,
        }, ct);
        try
        {
            return await ExecuteAsync(new OfficeWordReviewSession(documentSession), command, ct);
        }
        finally
        {
            // A failed departure must not replace the decision result or prompt a second upload.
            try { await documentSession.DisposeAsync(); }
            catch (AggregateException)
            {
                Console.Error.WriteLine("Warning: Office session cleanup failed. Membership may remain until expiry.");
            }
        }
    }

    private static async Task<Result> ExecuteAsync(IWordReviewSession session, Command command, CancellationToken ct)
    {
        var result = command.Decision is { } decision
            ? await session.DecideAsync(command.Version!, command.Source, command.Id!, decision, ct)
            : await session.ListAsync(ct);
        int exitCode = result.Status == WordReviewStatus.Success ? 0 : ct.IsCancellationRequested ? 130 : 1;
        return new(exitCode, JsonNamingPolicy.CamelCase.ConvertName(result.Status.ToString()), result.Message,
            result.Version, result.CanReview, result.Revisions);
    }

    private static void ValidateOfficeCredentials()
    {
        bool passwordStdin = Enabled("CELLBRIDGE_PASSWORD_STDIN");
        bool cookie = HasValue("CELLBRIDGE_LOGIN") || HasValue("CELLBRIDGE_PASSWORD") || passwordStdin;
        bool bearer = HasValue("CELLBRIDGE_BEARER_TOKEN");
        bool wlid = HasValue("CELLBRIDGE_WLID_TICKET");
        bool ambient = Enabled("CELLBRIDGE_USE_DEFAULT_CREDENTIALS");
        if ((cookie ? 1 : 0) + (bearer ? 1 : 0) + (wlid ? 1 : 0) + (ambient ? 1 : 0) > 1 ||
            (passwordStdin && HasValue("CELLBRIDGE_PASSWORD")))
            throw new ArgumentException("Choose one Office credential mode and one password source.");
    }

    private static Command Parse(string backend, string[] args)
    {
        if (backend is not ("native" or "office") || args is not ["list" or "accept" or "reject", var document, ..] ||
            string.IsNullOrWhiteSpace(document) || document.StartsWith("--", StringComparison.Ordinal))
            throw new ArgumentException(Usage);

        var values = new Dictionary<string, string>(StringComparer.Ordinal);
        bool wam = false;
        bool json = false;
        for (int i = 2; i < args.Length; i++)
        {
            var option = args[i];
            switch (option)
            {
                case "--wam" when !wam:
                    wam = true;
                    break;
                case "--json" when !json:
                    json = true;
                    break;
                case "--server" or "--prefix" or "--version" or "--source" or "--id"
                    when i + 1 < args.Length && !string.IsNullOrWhiteSpace(args[i + 1]) &&
                         !args[i + 1].StartsWith("--", StringComparison.Ordinal) && values.TryAdd(option, args[i + 1]):
                    i++;
                    break;
                default:
                    throw new ArgumentException("Invalid or repeated Word review option. See word revisions --help.");
            }
        }

        var decision = args[0] switch
        {
            "accept" => WordReviewDecision.Accept,
            "reject" => WordReviewDecision.Reject,
            _ => (WordReviewDecision?)null,
        };
        var version = values.GetValueOrDefault("--version");
        var id = values.GetValueOrDefault("--id");
        var sourceText = values.GetValueOrDefault("--source");
        int source = 0;
        if (decision is not null && (version is null || id is null ||
            !int.TryParse(sourceText, NumberStyles.None, CultureInfo.InvariantCulture, out source)))
            throw new ArgumentException("Accept and reject require --version, --id and a nonnegative integer --source.");
        if (decision is null && (version is not null || sourceText is not null || id is not null))
            throw new ArgumentException("--version, --source and --id apply to accept and reject.");

        var prefix = values.GetValueOrDefault("--prefix");
        Uri? server = null;
        if (values.TryGetValue("--server", out var serverText) && !TryOrigin(serverText, out server))
            throw new ArgumentException("Supply a server origin without a path, credentials, query or fragment.");
        if (backend == "native" && (server is null || wam))
            throw new ArgumentException("Native Word review requires --server and uses WebDemo sign-in.");
        if (backend == "office" && prefix is not null)
            throw new ArgumentException("--prefix applies to native Word review.");
        return new(document, decision, version, source, id, server, prefix ?? "", wam);
    }

    private static bool TryHttpUrl(string text, out Uri uri)
    {
        if (Uri.TryCreate(text, UriKind.Absolute, out var parsed) && parsed.IsWellFormedOriginalString() &&
            parsed.Scheme is "http" or "https" && parsed.UserInfo.Length == 0 && parsed.Query.Length == 0 && parsed.Fragment.Length == 0)
        {
            uri = parsed;
            return true;
        }
        uri = null!;
        return false;
    }

    private static bool TryOrigin(string text, out Uri uri)
    {
        if (!TryHttpUrl(text, out uri))
            return false;
        int slash = text.IndexOf('/', uri.Scheme.Length + 3);
        return slash < 0 || slash == text.Length - 1;
    }

    private static void PrintResult(Result result)
    {
        Console.WriteLine($"Version {JsonSerializer.Serialize(result.Version)}");
        if (result.CanReview is false)
            Console.WriteLine("Review is unavailable for this document.");
        if (result.Revisions is null)
            return;
        if (result.CanReview is null)
            Console.WriteLine("Review permission is unknown. The server checks write access when you submit a decision.");
        foreach (var revision in result.Revisions)
            Console.WriteLine($"{revision.Source} {JsonSerializer.Serialize(revision.Id)} {JsonSerializer.Serialize(revision.Kind)} {JsonSerializer.Serialize(revision.Text)}");
    }

    private static bool IsSharePoint => Enabled("CELLBRIDGE_SHAREPOINT");
    private static bool Enabled(string name) => Environment.GetEnvironmentVariable(name) == "1";
    private static bool HasValue(string name) => !string.IsNullOrEmpty(Environment.GetEnvironmentVariable(name));

    private static Result Cancelled() => new(130, "cancelled", "Word review was cancelled.");
    private sealed record Command(string Document, WordReviewDecision? Decision, string? Version, int Source, string? Id,
        Uri? Server, string Prefix, bool Wam);

    private sealed record Result([property: JsonIgnore] int ExitCode, string Status, string? Message = null,
        string? Version = null, bool? CanReview = null, IReadOnlyList<WordTrackedChange>? Revisions = null);
}
