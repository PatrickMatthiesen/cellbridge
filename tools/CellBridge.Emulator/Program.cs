using System.Globalization;
using System.Net;
using System.Net.Http.Headers;
using System.Text.Json;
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
catch (Exception error) when (error is ArgumentException or FormatException or InvalidOperationException or
    UnauthorizedAccessException or InvalidDataException or IOException or HttpRequestException or JsonException)
{
    Console.Error.WriteLine(error.Message);
    return 1;
}

static async Task<int> RunAsync(string[] args, CancellationToken ct)
{
    if (args.Length == 0 || args is ["--help" or "-h"])
    {
        PrintUsage();
        return args.Length == 0 ? 2 : 0;
    }

    if (args.Length < 2 || !Uri.TryCreate(args[1], UriKind.Absolute, out var document) ||
        document.Scheme is not ("http" or "https") || document.UserInfo.Length != 0 ||
        document.Query.Length != 0 || document.Fragment.Length != 0)
        throw new ArgumentException("Supply the absolute HTTP(S) document URL as the second argument.");

    var origin = new Uri(document.GetLeftPart(UriPartial.Authority));
    var mount = Environment.GetEnvironmentVariable("CELLBRIDGE_PATH_BASE") ?? "";
    switch (args)
    {
        case ["word" or "powerpoint", _, ..]:
            return await OfficeCommands.RunAsync(origin, mount, document, args[0], args[2..], ct);
        case ["scenario", _, _, _, _, _, ..] when Array.IndexOf(args, "--wam", 5) >= 0:
            throw new ArgumentException("Scenarios do not support --wam.");
        case ["scenario", _, "coauthor", var workers, var scenarioSheet] when
            int.TryParse(workers, NumberStyles.None, CultureInfo.InvariantCulture, out var count) && count is >= 2 and <= 32:
            await Scenarios.CoauthorAsync(origin, mount, document, count, ParseSheet(scenarioSheet), ct);
            return 0;
        case ["scenario", _, "conflict", _, _] or ["scenario", _, "conflict", _, _, "--local-wins" or "--remote-wins"]:
            var policy = args.Length == 5 ? ExcelConflictPolicy.FailWithConflict :
                args[5] == "--local-wins" ? ExcelConflictPolicy.LocalWins : ExcelConflictPolicy.RemoteWins;
            await Scenarios.ConflictAsync(origin, mount, document, ParseSheet(args[3]), args[4], policy, ct);
            return 0;
        case ["watch", _] or ["watch", _, "--editor" or "--wam"] or
             ["watch", _, "--editor", "--wam"] or ["watch", _, "--wam", "--editor"]:
            using (var connection = await EmulatorConnection.ConnectAsync(origin, mount, ct,
                wam: Array.IndexOf(args, "--wam", 2) >= 0))
                await EmulatorCommands.WatchAsync(connection.Transport, document,
                    Array.IndexOf(args, "--editor", 2) >= 0, ct);
            return 0;
        case ["interactive", _] or ["interactive", _, "--wam"]:
            using (var connection = await EmulatorConnection.ConnectAsync(origin, mount, ct, wam: args.Length == 3))
                await EmulatorCommands.InteractiveAsync(connection.Transport, document, ct);
            return 0;
        case ["save", _, _, _, _] or ["save", _, _, _, _, "--wam"]:
            using (var connection = await EmulatorConnection.ConnectAsync(origin, mount, ct, wam: args.Length == 6))
                return await EmulatorCommands.SaveAsync(connection.Transport, document, ParseSheet(args[2]), args[3],
                    EmulatorCommands.ParseValue(args[4]), ct);
        default:
            PrintUsage();
            return 2;
    }
}

static uint ParseSheet(string value) =>
    uint.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out uint sheet) && sheet > 0
        ? sheet : throw new ArgumentException("Supply a numeric sheet ID. The interactive sheets command lists IDs.");

static void PrintUsage() => Console.WriteLine("""
    CellBridge.Emulator watch <document-url> [--editor] [--wam]
    CellBridge.Emulator interactive <document-url> [--wam]
    CellBridge.Emulator save <document-url> <sheet-id> <cell> <json-value> [--wam]
    CellBridge.Emulator scenario <document-url> coauthor <accounts> <sheet-id>
    CellBridge.Emulator scenario <document-url> conflict <sheet-id> <cell> [--local-wins|--remote-wins]
    CellBridge.Emulator word <document-url> [--editor] [--account <number> | --wam] [--script <file|->]
    CellBridge.Emulator powerpoint <document-url> [--editor] [--account <number> | --wam] [--script <file|->]

    Set CELLBRIDGE_BEARER_TOKEN or CELLBRIDGE_LOGIN and CELLBRIDGE_PASSWORD.
    Set CELLBRIDGE_PASSWORD_STDIN=1 to read one password line instead.
    Scenarios and --account use numbered credentials such as CELLBRIDGE_LOGIN_1 and CELLBRIDGE_PASSWORD_1.
    Set CELLBRIDGE_PATH_BASE if CellBridge is mounted beneath the origin.
    Set CELLBRIDGE_SHAREPOINT=1 to connect to SharePoint.
    For SharePoint, supply CELLBRIDGE_BEARER_TOKEN, CELLBRIDGE_WLID_TICKET, or CELLBRIDGE_USE_DEFAULT_CREDENTIALS=1.
    --wam uses silent Windows sign-in with a personal Microsoft account for https://d.docs.live.net.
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

        var http = new HttpClient(new HttpClientHandler
        {
            CookieContainer = new CookieContainer(),
            AllowAutoRedirect = false,
            UseDefaultCredentials = useDefaultCredentials,
        });
        try
        {
            http.DefaultRequestHeaders.UserAgent.ParseAdd("CellBridge.Emulator");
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
                if (password is null)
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
        string.Equals(uri.GetLeftPart(UriPartial.Authority), "https://d.docs.live.net", StringComparison.OrdinalIgnoreCase);

    public void Dispose() => _http.Dispose();
}
