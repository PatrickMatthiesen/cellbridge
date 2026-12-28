using System.Net;
using System.Runtime.ExceptionServices;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Xml;
using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.Client.Excel;
using CellBridge.Client.PowerPoint;
using DocumentFormat.OpenXml.Packaging;

static class DocumentCommands
{
    private const string LostOfficeResponse =
        "The upload may have succeeded. Reopen the file and inspect it before submitting another edit.";

    private static readonly JsonSerializerOptions OperationsJson = new(JsonSerializerOptions.Web)
    {
        AllowDuplicateProperties = false,
        RespectRequiredConstructorParameters = true,
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,
        Converters = { new JsonStringEnumConverter(JsonNamingPolicy.CamelCase, allowIntegerValues: false) },
    };

    internal static async Task<int> RunAsync(string? backend, string app, string[] args, CancellationToken ct)
    {
        if (args is ["--help" or "-h"])
        {
            PrintUsage(app);
            return 0;
        }

        bool json = args.Contains("--json", StringComparer.Ordinal);
        try
        {
            var target = Parse(backend, args);
            if (Enabled("CELLBRIDGE_PASSWORD_STDIN"))
                throw new ArgumentException("Execute reads its command from stdin. Use CELLBRIDGE_PASSWORD for WebDemo sign-in.");
            var mount = Environment.GetEnvironmentVariable("CELLBRIDGE_PATH_BASE") ?? "";
            if (app == "excel")
            {
                var result = await ExecuteAsync<ExcelDocumentCommand, ExcelDocumentResult>(target, mount,
                    static (client, document) => client.ForWorkbook(document).ExecuteAsync,
                    static document => new ExcelWorkbookSession(document).ExecuteAsync, ct);
                if (target.DocumentUrl is not null && result.Status == ExcelDocumentStatus.OutcomeUnknown)
                    result = result with { Message = LostOfficeResponse };
                return PrintResult(result, result.Status == ExcelDocumentStatus.Success,
                    result.Status == ExcelDocumentStatus.InvalidCommand, result.Message, ct);
            }

            var slides = await ExecuteAsync<PowerPointDocumentCommand, PowerPointDocumentResult>(target, mount,
                static (client, document) => client.ForPresentation(document).ExecuteAsync,
                CreateOfficePresentationSession, ct);
            if (target.DocumentUrl is not null && slides.Status == PowerPointDocumentStatus.OutcomeUnknown)
                slides = slides with { Message = LostOfficeResponse };
            return PrintResult(slides, slides.Status == PowerPointDocumentStatus.Success,
                slides.Status == PowerPointDocumentStatus.InvalidCommand, slides.Message, ct);
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested)
        {
            return PrintFailure(json, 130, "requestFailed", "The operation was cancelled.");
        }
        catch (ArgumentException error)
        {
            return PrintFailure(json, 2, "invalidCommand", error.Message);
        }
        catch (JsonException)
        {
            return PrintFailure(json, 1, "requestFailed", "The server returned invalid JSON for the document operation.");
        }
        catch (NotSupportedException)
        {
            return PrintFailure(json, 1, "unsupported", "The backend does not support this operation.");
        }
        catch (Exception error) when (error is UnauthorizedAccessException ||
            error is HttpRequestException { StatusCode: HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden } ||
            error is CellBridgeProtocolException protocol && (protocol.ErrorCode is "FileUnauthorizedAccess" or "AccessDenied" ||
                protocol.ErrorCode == $"HResult {CellBridgeAuthorization.AccessDeniedHResult}"))
        {
            return PrintFailure(json, 1, "accessDenied", "The server denied sign-in or document access.");
        }
        catch (Exception error) when (error is HttpRequestException { StatusCode: HttpStatusCode.NotFound } ||
            error is CellBridgeProtocolException { ErrorCode: "FileNotExistsOrCannotBeCreated" or "FileNotFound" })
        {
            return PrintFailure(json, 1, "notFound", "The requested document or operation endpoint was not found.");
        }
        catch (Exception error) when (CliErrors.IsExpected(error))
        {
            return PrintFailure(json, 1, "requestFailed", CliErrors.Describe(error));
        }
    }

    private static async Task<TResult> ExecuteAsync<TCommand, TResult>(Target target, string mount,
        Func<NativeDocumentClient, string, Func<TCommand, CancellationToken, Task<TResult>>> nativeSession,
        Func<CellBridgeDocumentSession, Func<TCommand, CancellationToken, Task<TResult>>> officeSession,
        CancellationToken ct) where TCommand : class
    {
        TCommand command;
        try
        {
            command = await JsonSerializer.DeserializeAsync<TCommand>(Console.OpenStandardInput(), OperationsJson, ct)
                ?? throw new JsonException();
        }
        catch (JsonException)
        {
            throw new CliUsageException("Stdin must contain one valid JSON command with an explicit operation.");
        }
        if (target.DocumentUrl is null)
        {
            using var client = new NativeDocumentClient(target.Origin, mount, target.Prefix);
            var execute = nativeSession(client, target.Document);
            var (login, password) = NativeCredentials();
            await client.SignInAsync(login, password, ct);
            return await execute(command, ct);
        }

        using var connection = await EmulatorConnection.ConnectAsync(target.Origin, mount, ct);
        var document = await OpenOfficeAsync(connection.Transport, target.DocumentUrl, ct);
        try
        {
            return await officeSession(document)(command, ct);
        }
        finally { await EmulatorCommands.LeaveSessionAsync(document); }
    }

    private static Func<PowerPointDocumentCommand, CancellationToken, Task<PowerPointDocumentResult>>
        CreateOfficePresentationSession(CellBridgeDocumentSession document)
    {
        try
        {
            return new PowerPointPresentationSession(document).ExecuteAsync;
        }
        catch (Exception error) when (error is InvalidDataException or OpenXmlPackageException or XmlException or
            ArgumentException or FormatException or OverflowException or NotSupportedException or InvalidOperationException)
        {
            var result = new PowerPointDocumentResult(PowerPointDocumentStatus.Unsupported,
                "The command cannot process this PowerPoint presentation.");
            return (_, _) => Task.FromResult(result);
        }
    }

    private static async Task<CellBridgeDocumentSession> OpenOfficeAsync(HttpCellBridgeTransport transport,
        Uri document, CancellationToken ct)
    {
        try
        {
            return await CellBridgeDocumentSession.OpenAsync(transport, document, new()
            {
                Mode = CellBridgeDocumentSessionMode.LazyWriter,
                EnableRealTime = false,
            }, ct);
        }
        catch (AggregateException error) when (error.InnerExceptions.Count == 2)
        {
            // OpenAsync combines the open error with a subsequent cleanup failure.
            Console.Error.WriteLine("Office session cleanup failed. Membership may remain until expiry.");
            ExceptionDispatchInfo.Throw(error.InnerExceptions[0]);
            throw;
        }
    }

    private static (string Login, string Password) NativeCredentials()
    {
        if (Enabled("CELLBRIDGE_SHAREPOINT") || Enabled("CELLBRIDGE_USE_DEFAULT_CREDENTIALS") ||
            HasValue("CELLBRIDGE_BEARER_TOKEN") || HasValue("CELLBRIDGE_WLID_TICKET") || HasValue("CELLBRIDGE_CELLSTORAGE_ENDPOINT"))
            throw new ArgumentException("Native execute uses WebDemo cookie sign-in. Clear the Office credential and transport settings.");
        var login = Environment.GetEnvironmentVariable("CELLBRIDGE_LOGIN");
        var password = Environment.GetEnvironmentVariable("CELLBRIDGE_PASSWORD");
        if (string.IsNullOrWhiteSpace(login) || string.IsNullOrEmpty(password))
            throw new ArgumentException("Set CELLBRIDGE_LOGIN and CELLBRIDGE_PASSWORD for native execute.");
        return (login, password);
    }

    private static Target Parse(string? backend, string[] args)
    {
        if (backend is null)
            throw new ArgumentException("Choose --backend office or --backend native for execute.");
        if (args is not [var document, ..] || string.IsNullOrWhiteSpace(document) || document.StartsWith("--", StringComparison.Ordinal))
            throw new ArgumentException("Supply a document GUID or URL. See execute --help.");

        var options = new Dictionary<string, string>(StringComparer.Ordinal);
        for (int i = 1; i < args.Length; i++)
        {
            var option = args[i];
            if (option == "--json" && options.TryAdd(option, ""))
                continue;
            if (option is "--server" or "--prefix" && i + 1 < args.Length &&
                !string.IsNullOrWhiteSpace(args[i + 1]) && !args[i + 1].StartsWith("--", StringComparison.Ordinal) &&
                options.TryAdd(option, args[i + 1]))
            {
                i++;
                continue;
            }
            throw new ArgumentException("Invalid or repeated execute option. See execute --help.");
        }
        if (!options.ContainsKey("--json"))
            throw new ArgumentException("Execute requires --json.");

        Uri? server = null;
        if (options.TryGetValue("--server", out var serverText))
        {
            server = ParseUrl(serverText);
            int slash = serverText.IndexOf('/', server.Scheme.Length + 3);
            if (slash >= 0 && slash < serverText.Length - 1)
                throw new ArgumentException("Supply --server as an origin without a path.");
        }

        var prefix = options.GetValueOrDefault("--prefix");
        if (backend == "office" && prefix is not null)
            throw new ArgumentException("--prefix applies to native editor routes.");
        if (backend == "native" && Guid.TryParse(document, out var id))
        {
            if (id == Guid.Empty || server is null)
                throw new ArgumentException("Supply a nonempty native document GUID with --server.");
            return new(document, server, prefix ?? "");
        }

        var url = ParseUrl(document);
        var origin = new Uri(url.GetLeftPart(UriPartial.Authority));
        if (server is not null && server != origin)
            throw new ArgumentException("--server must match the document URL origin.");
        return new(document, server ?? origin, prefix ?? "", backend == "office" ? url : null);
    }

    private static Uri ParseUrl(string value)
    {
        if (Uri.TryCreate(value, UriKind.Absolute, out var uri) && uri.IsWellFormedOriginalString() &&
            uri.Scheme is "http" or "https" && uri.UserInfo.Length == 0 && uri.Query.Length == 0 && uri.Fragment.Length == 0)
            return uri;
        throw new ArgumentException("Supply an absolute HTTPS URL without credentials, a query or a fragment. HTTP is allowed on loopback only.");
    }

    private static bool Enabled(string name) => Environment.GetEnvironmentVariable(name) == "1";
    private static bool HasValue(string name) => !string.IsNullOrEmpty(Environment.GetEnvironmentVariable(name));

    private static int PrintResult<TResult>(TResult result, bool success, bool invalidCommand, string? message, CancellationToken ct)
    {
        Console.WriteLine(JsonSerializer.Serialize(result, OperationsJson));
        if (message is not null)
            Console.Error.WriteLine(message);
        if (success)
            return 0;
        if (ct.IsCancellationRequested)
            return 130;
        return invalidCommand ? 2 : 1;
    }

    private static int PrintFailure(bool json, int exitCode, string status, string message)
    {
        Console.Error.WriteLine(message);
        if (json)
            Console.WriteLine(JsonSerializer.Serialize(new { status, message }, OperationsJson));
        return exitCode;
    }

    internal static void PrintUsage(string app)
    {
        Console.WriteLine($"""
            cellbridge --backend native|office {app} execute <document-guid-or-url> [--server <origin>] [--prefix <path>] --json

            Read one JSON command from stdin and write one JSON result to stdout. Close stdin after the command.
            Writes require the version from a read on the same backend and document.
            Office requires the direct document URL. Native accepts an HTTPS editor URL or a GUID with --server.
            Use --prefix for a native editor route group and CELLBRIDGE_PATH_BASE for the application path.
            Native uses CELLBRIDGE_LOGIN and CELLBRIDGE_PASSWORD. Use CELLBRIDGE_PASSWORD for Office cookie sign-in.
            """);
        Console.WriteLine(app == "excel" ? """

            Example commands

            {"operation":"listSheets"}
            {"operation":"readRange","sheetId":1,"range":"A1:B2"}
            {"operation":"setCells","version":"VERSION","sheets":[{"sheetId":1,"edits":[{"address":"B2","value":{"type":"number","rawValue":"42"}}]}]}
            {"operation":"clearRange","version":"VERSION","sheetId":1,"range":"A1:B2"}
            {"operation":"addSheet","version":"VERSION","sheetName":"Totals"}
            """ : """

            Example commands

            {"operation":"listSlides"}
            {"operation":"readSlide","slideId":256}
            {"operation":"setShapeText","version":"VERSION","slideId":256,"shapeId":2,"text":"New title"}
            {"operation":"setSlideNotes","version":"VERSION","slideId":256,"text":"Review draft"}
            {"operation":"addSlide","version":"VERSION","layoutFromSlideId":256}
            {"operation":"deleteSlide","version":"VERSION","slideId":256}
            """);
    }

    private sealed record Target(string Document, Uri Origin, string Prefix, Uri? DocumentUrl = null);
}
