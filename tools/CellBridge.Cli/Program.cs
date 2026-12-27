using System.Globalization;
using System.Net;
using System.Net.Http.Headers;
using CellBridge.Client;
using CellBridge.Client.Excel;

using var stop = new CancellationTokenSource();
Console.CancelKeyPress += (_, eventArgs) =>
{
    eventArgs.Cancel = true;
    stop.Cancel();
};

try
{
    return await RunAsync(args, stop.Token);
}
catch (OperationCanceledException) when (stop.IsCancellationRequested)
{
    return 130;
}
catch (Exception error) when (CliErrors.IsExpected(error))
{
    Console.Error.WriteLine(CliErrors.Describe(error));
    return error is CliUsageException ? 2 : 1;
}

static async Task<int> RunAsync(string[] args, CancellationToken ct)
{
    string? backend = null;
    if (args is ["--backend", "native" or "office", ..])
    {
        backend = args[1];
        args = args[2..];
    }
    else if (args is ["--backend", ..])
    {
        Console.Error.WriteLine("Choose --backend office or --backend native.");
        return 2;
    }

    if (args.Length == 0 || args is ["--help" or "-h"])
    {
        PrintUsage(args.Length == 0 ? Console.Error : Console.Out);
        return args.Length == 0 ? 2 : 0;
    }

    if (args is ["word", "revisions", ..])
        return await ReviewCommands.RunAsync(backend, args[2..], ct);

    if (args is ["excel" or "powerpoint", "execute", ..])
        return await DocumentCommands.RunAsync(backend, args[0], args[2..], ct);

    if (args is ["execute", "--help" or "-h"])
    {
        DocumentCommands.PrintUsage("excel");
        DocumentCommands.PrintUsage("powerpoint");
        return 0;
    }
    if (args is ["excel" or "word" or "powerpoint" or "interactive" or "save" or "simulate" or "diagnostics", "--help" or "-h"]
        or ["diagnostics", "watch", "--help" or "-h"])
    {
        PrintCommandHelp(args[0]);
        return 0;
    }
    if (args[0] is not ("word" or "powerpoint" or "interactive" or "save" or "simulate" or "diagnostics"))
    {
        Console.Error.WriteLine(args[0] switch
        {
            "excel" => "Use excel execute. See cellbridge excel --help.",
            "execute" => "Choose excel execute or powerpoint execute. See cellbridge execute --help.",
            _ when args[0].StartsWith('-') => "Unknown option. See cellbridge --help.",
            _ => "Unknown command. See cellbridge --help.",
        });
        return 2;
    }
    if (args[0] == "diagnostics" && args is not [_, "watch", ..])
    {
        Console.Error.WriteLine("Use diagnostics watch. See cellbridge diagnostics --help.");
        return 2;
    }

    if (backend == "native")
    {
        Console.Error.WriteLine("The native backend supports word revisions, excel execute and powerpoint execute.");
        return 2;
    }

    int documentIndex = args is ["diagnostics", "watch", ..] ? 2 : 1;
    if (args.Length > documentIndex && args[documentIndex].StartsWith('-'))
        throw new CliUsageException($"Unexpected option before the document URL. See cellbridge {args[0]} --help.");
    if (args.Length <= documentIndex || !Uri.TryCreate(args[documentIndex], UriKind.Absolute, out var document) ||
        document.Scheme is not ("http" or "https") || document.UserInfo.Length != 0 ||
        document.Query.Length != 0 || document.Fragment.Length != 0)
    {
        Console.Error.WriteLine("Supply an absolute HTTPS document URL without credentials, a query or a fragment. HTTP is allowed on loopback only.");
        return 2;
    }

    var origin = new Uri(document.GetLeftPart(UriPartial.Authority));
    var mount = Environment.GetEnvironmentVariable("CELLBRIDGE_PATH_BASE") ?? "";
    switch (args)
    {
        case ["word" or "powerpoint", _, ..]:
            return await OfficeCommands.RunAsync(origin, mount, document, args[0], args[2..], ct);
        case ["simulate", _, ..] when Array.IndexOf(args, "--wam", 2) >= 0:
            Console.Error.WriteLine("Simulations do not support --wam.");
            return 2;
        case ["simulate", _, "coauthor", var workers, var scenarioSheet] when
            int.TryParse(workers, NumberStyles.None, CultureInfo.InvariantCulture, out var count) && count is >= 2 and <= 32:
            await Scenarios.CoauthorAsync(origin, mount, document, count, ParseSheet(scenarioSheet), ct);
            return 0;
        case ["simulate", _, "conflict", _, _] or ["simulate", _, "conflict", _, _, "--local-wins" or "--remote-wins"]:
            if (args[4].StartsWith('-'))
                throw new CliUsageException("Supply a cell address before any conflict options.");
            var policy = args.Length == 5 ? ExcelConflictPolicy.FailWithConflict :
                args[5] == "--local-wins" ? ExcelConflictPolicy.LocalWins : ExcelConflictPolicy.RemoteWins;
            await Scenarios.ConflictAsync(origin, mount, document, ParseSheet(args[3]), args[4], policy, ct);
            return 0;
        case ["diagnostics", "watch", _] or ["diagnostics", "watch", _, "--editor" or "--wam"] or
             ["diagnostics", "watch", _, "--editor", "--wam"] or ["diagnostics", "watch", _, "--wam", "--editor"]:
            using (var connection = await EmulatorConnection.ConnectAsync(origin, mount, ct,
                wam: Array.IndexOf(args, "--wam", 3) >= 0))
                await EmulatorCommands.WatchAsync(connection.Transport, document,
                    Array.IndexOf(args, "--editor", 3) >= 0, ct);
            return 0;
        case ["interactive", _] or ["interactive", _, "--wam"]:
            using (var connection = await EmulatorConnection.ConnectAsync(origin, mount, ct, wam: args.Length == 3))
                await EmulatorCommands.InteractiveAsync(connection.Transport, document, ct);
            return 0;
        case ["save", _, _, _, _] or ["save", _, _, _, _, "--wam"]:
            if (args[3].StartsWith('-') || args[4].StartsWith("--", StringComparison.Ordinal))
                throw new CliUsageException("Supply a cell address and JSON value before any save options.");
            var sheet = ParseSheet(args[2]);
            var value = EmulatorCommands.ParseValue(args[4]);
            using (var connection = await EmulatorConnection.ConnectAsync(origin, mount, ct, wam: args.Length == 6))
                return await EmulatorCommands.SaveAsync(connection.Transport, document, sheet, args[3], value, ct);
        default:
            Console.Error.WriteLine($"Invalid arguments or repeated option. See cellbridge {args[0]} --help.");
            return 2;
    }
}

static uint ParseSheet(string value) =>
    uint.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out uint sheet) && sheet > 0
        ? sheet : throw new CliUsageException("Supply a numeric sheet ID. The interactive sheets command lists IDs.");

static void PrintCommandHelp(string command)
{
    if (command == "excel")
    {
        DocumentCommands.PrintUsage(command);
        return;
    }
    Console.WriteLine(CommandUsage(command));
    if (command is "word" or "powerpoint")
    {
        OfficeCommands.PrintHelp(command);
        if (command == "word") Console.WriteLine(ReviewCommands.Usage);
        else DocumentCommands.PrintUsage(command);
    }
    if (command == "interactive") EmulatorCommands.PrintHelp();
}

static string CommandUsage(string command) => command switch
{
    "diagnostics" => "cellbridge [--backend office] diagnostics watch <document-url> [--editor] [--wam]",
    "interactive" => "cellbridge [--backend office] interactive <document-url> [--wam]",
    "save" => "cellbridge [--backend office] save <document-url> <sheet-id> <cell> <json-value> [--wam]",
    "simulate" => """
        cellbridge [--backend office] simulate <document-url> coauthor <accounts> <sheet-id>
        cellbridge [--backend office] simulate <document-url> conflict <sheet-id> <cell> [--local-wins|--remote-wins]
        """,
    "word" or "powerpoint" => $"cellbridge [--backend office] {command} <document-url> [--editor] [--account <number> | --wam] [--script <file|->]",
    _ => throw new ArgumentOutOfRangeException(nameof(command)),
};

static void PrintUsage(TextWriter output) => output.WriteLine($"""
    {CommandUsage("diagnostics")}
    {CommandUsage("interactive")}
    {CommandUsage("save")}
    {CommandUsage("simulate")}
    {CommandUsage("word")}
    {CommandUsage("powerpoint")}
    cellbridge --backend native|office word revisions list|accept|reject <document-url-or-guid>
        [--version V --source N --id ID] [--server URL] [--wam] [--json]
    cellbridge --backend native|office excel|powerpoint execute <document-guid-or-url>
        [--server URL] [--prefix PATH] --json

    Native Word review requires --server and accepts --prefix <path>.
    Excel and PowerPoint execute read one JSON command from stdin. Run execute --help for examples.

    Use HTTPS for remote servers. HTTP is allowed on loopback only.
    Set CELLBRIDGE_BEARER_TOKEN or CELLBRIDGE_LOGIN and CELLBRIDGE_PASSWORD.
    Set CELLBRIDGE_PASSWORD_STDIN=1 to read one password line instead.
    Scenarios and --account use numbered credentials such as CELLBRIDGE_LOGIN_1 and CELLBRIDGE_PASSWORD_1.
    Set CELLBRIDGE_PATH_BASE if CellBridge is mounted beneath the origin.
    Set CELLBRIDGE_SHAREPOINT=1 to connect to SharePoint.
    For SharePoint, supply CELLBRIDGE_BEARER_TOKEN, CELLBRIDGE_WLID_TICKET, or CELLBRIDGE_USE_DEFAULT_CREDENTIALS=1.
    --wam uses silent sign-in on Windows 10 version 2004 or later with a personal Microsoft account for https://d.docs.live.net.
    It selects SharePoint transport and requires all other credential settings to be unset.
    Set CELLBRIDGE_CELLSTORAGE_ENDPOINT to override the initial SharePoint service URI with a same-origin URI.
    Cell values use JSON strings, numbers, booleans, or null. A string beginning with '=' is a formula.
    Run scenarios on a disposable workbook. They save changes.
    Word and PowerPoint accept one command per line. Use --script - for fail-fast stdin.
    Use --editor to join Coauth on open. --account selects numbered credentials.
    Run help within a Word or PowerPoint session for commands.
    """);

sealed class EmulatorConnection : IDisposable
{
    private readonly HttpClient _http;
    public HttpCellBridgeTransport Transport { get; }

    private EmulatorConnection(HttpClient http, HttpCellBridgeTransport transport)
    {
        _http = http;
        Transport = transport;
    }

    public static async Task<EmulatorConnection> ConnectAsync(Uri origin, string mount, CancellationToken ct,
        int? account = null, bool wam = false)
    {
        var suffix = account is null ? "" : "_" + account.Value.ToString(CultureInfo.InvariantCulture);
        var bearer = Environment.GetEnvironmentVariable("CELLBRIDGE_BEARER_TOKEN" + suffix);
        var wlidTicket = Environment.GetEnvironmentVariable("CELLBRIDGE_WLID_TICKET" + suffix);
        var login = Environment.GetEnvironmentVariable("CELLBRIDGE_LOGIN" + suffix);
        var password = Environment.GetEnvironmentVariable("CELLBRIDGE_PASSWORD" + suffix);
        bool readPassword = Environment.GetEnvironmentVariable("CELLBRIDGE_PASSWORD_STDIN") == "1";
        bool sharePoint = wam || Environment.GetEnvironmentVariable("CELLBRIDGE_SHAREPOINT") == "1";
        bool useDefaultCredentials = Environment.GetEnvironmentVariable("CELLBRIDGE_USE_DEFAULT_CREDENTIALS") == "1";
        var endpointOverride = Environment.GetEnvironmentVariable("CELLBRIDGE_CELLSTORAGE_ENDPOINT");
        if (wam)
        {
            if (!IsOneDriveOrigin(origin))
                throw new ArgumentException("--wam requires an https://d.docs.live.net document URL on the default port without user information.");
            if (readPassword || useDefaultCredentials || !string.IsNullOrEmpty(login) || !string.IsNullOrEmpty(password) ||
                !string.IsNullOrEmpty(bearer) || !string.IsNullOrEmpty(wlidTicket))
                throw new ArgumentException("--wam cannot be combined with login, password, password stdin, default credentials, a bearer token, or a manual WLID ticket.");
        }

        Uri? initialEndpoint = null;
        if (sharePoint)
        {
            if (!string.IsNullOrEmpty(login) || !string.IsNullOrEmpty(password) || readPassword)
                throw new ArgumentException("SharePoint mode does not support WebDemo login or password settings.");
            int authModes = (useDefaultCredentials ? 1 : 0) + (!string.IsNullOrEmpty(bearer) ? 1 : 0) +
                (!string.IsNullOrEmpty(wlidTicket) ? 1 : 0);
            if (authModes > 1)
                throw new ArgumentException("Choose one SharePoint credential mode: default credentials, bearer token, or WLID ticket.");
            if ((!string.IsNullOrEmpty(bearer) || !string.IsNullOrEmpty(wlidTicket)) && origin.Scheme != Uri.UriSchemeHttps)
                throw new ArgumentException("SharePoint bearer tokens and WLID tickets require an HTTPS document URL.");
            if (!string.IsNullOrEmpty(wlidTicket) && wlidTicket.Any(char.IsControl))
                throw new ArgumentException("CELLBRIDGE_WLID_TICKET must not contain control characters.");
            if (useDefaultCredentials && account is not null)
                throw new ArgumentException("SharePoint default credentials use the current user. Select a numbered bearer token to use --account or scenarios.");
            if (!string.IsNullOrEmpty(endpointOverride))
            {
                if (!Uri.TryCreate(endpointOverride, UriKind.Absolute, out initialEndpoint) ||
                    (wam && (endpointOverride.Trim() != endpointOverride || !initialEndpoint.IsWellFormedOriginalString())))
                    throw new ArgumentException("CELLBRIDGE_CELLSTORAGE_ENDPOINT must be an absolute service URI.");
                if (wam && !IsOneDriveOrigin(initialEndpoint))
                    throw new ArgumentException("CELLBRIDGE_CELLSTORAGE_ENDPOINT must be on the OneDrive document origin without user information.");
            }
        }
        else if (useDefaultCredentials || !string.IsNullOrEmpty(endpointOverride) || !string.IsNullOrEmpty(wlidTicket))
        {
            throw new ArgumentException("Set CELLBRIDGE_SHAREPOINT=1 to use default credentials, a WLID ticket, or a service URI override.");
        }
        else if (!string.IsNullOrEmpty(bearer) && (!string.IsNullOrEmpty(login) || password is not null || readPassword))
        {
            throw new ArgumentException("Choose either a bearer token or WebDemo login credentials.");
        }
        else if (string.IsNullOrWhiteSpace(login) && (password is not null || readPassword))
            throw new ArgumentException($"Set CELLBRIDGE_LOGIN{suffix} to use a WebDemo password.");
        else if (account is null && password is not null && readPassword)
            throw new ArgumentException("Choose CELLBRIDGE_PASSWORD or CELLBRIDGE_PASSWORD_STDIN.");

        if (!string.IsNullOrEmpty(bearer) && bearer.Any(char.IsControl))
            throw new ArgumentException("CELLBRIDGE_BEARER_TOKEN must not contain control characters.");
        var http = new HttpClient(new OriginHandler(origin, new SocketsHttpHandler
        {
            CookieContainer = new CookieContainer(),
            AllowAutoRedirect = false,
            Credentials = useDefaultCredentials ? CredentialCache.DefaultCredentials : null,
            PooledConnectionLifetime = TimeSpan.FromMinutes(5),
        }));
        try
        {
            http.DefaultRequestHeaders.UserAgent.ParseAdd("CellBridge.Cli");
            var transport = sharePoint
                ? HttpCellBridgeTransport.ForSharePoint(http, origin, initialEndpoint)
                : new HttpCellBridgeTransport(http, origin, mount);
            if (wam)
            {
                wlidTicket = await OneDriveSignIn.GetTicketAsync(ct);
                if (string.IsNullOrWhiteSpace(wlidTicket) || wlidTicket.Any(char.IsControl))
                    throw new InvalidOperationException("Windows returned an invalid OneDrive sign-in ticket.");
            }

            if (!string.IsNullOrEmpty(bearer))
                http.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", bearer);
            else if (!string.IsNullOrEmpty(wlidTicket))
            {
                http.DefaultRequestHeaders.TryAddWithoutValidation("Authorization", "WLID1.1 " + wlidTicket);
                http.DefaultRequestHeaders.TryAddWithoutValidation("X-IDCRL_ACCEPTED", "t");
            }
            else if (!string.IsNullOrEmpty(login))
            {
                if (password is null && account is null && readPassword)
                    password = await Console.In.ReadLineAsync(ct);
                if (string.IsNullOrEmpty(password))
                    throw new ArgumentException($"Set CELLBRIDGE_PASSWORD{suffix} to sign in to WebDemo.");
                await WebDemoLogin.SignInAsync(http, origin, login, password, ct, applicationPathBase: mount);
            }
            else if (account is not null)
                throw new ArgumentException($"Configure credentials for scenario account {account}.");

            return new EmulatorConnection(http, transport);
        }
        catch
        {
            http.Dispose();
            throw;
        }
    }

    private static bool IsOneDriveOrigin(Uri uri) =>
        uri.Scheme == Uri.UriSchemeHttps && uri.IdnHost == "d.docs.live.net" &&
        uri.IsDefaultPort && uri.UserInfo.Length == 0;

    private sealed class OriginHandler(Uri origin, HttpMessageHandler inner) : DelegatingHandler(inner)
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            if (request.RequestUri is not { IsAbsoluteUri: true } uri || !IsSameOrigin(uri))
                throw new HttpRequestException("The Office request must stay on the configured origin.");

            var response = await base.SendAsync(request, ct).ConfigureAwait(false);
            if ((int)response.StatusCode is >= 300 and < 400 && response.Headers.Location is { } location &&
                (!Uri.TryCreate(uri, location, out var destination) || !IsSameOrigin(destination)))
            {
                response.Dispose();
                throw new HttpRequestException("The Office server redirected the request outside its configured origin.");
            }

            return response;
        }

        private bool IsSameOrigin(Uri uri)
        {
            // RTC uses a WebSocket on the same host and port as the HTTP session.
            var scheme = uri.Scheme switch
            {
                "ws" => "http",
                "wss" => "https",
                _ => uri.Scheme,
            };
            return scheme == origin.Scheme && uri.Port == origin.Port &&
                string.Equals(uri.IdnHost, origin.IdnHost, StringComparison.OrdinalIgnoreCase) && uri.UserInfo.Length == 0;
        }
    }

    public void Dispose() => _http.Dispose();
}
