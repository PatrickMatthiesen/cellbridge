using System.Net;
using System.Net.Http.Headers;
using System.Net.Http.Json;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.Client.Excel;
using CellBridge.Client.PowerPoint;

namespace CellBridge.Client;

/// <summary>Executes typed Excel and PowerPoint operations over the native editor API with WebDemo cookie authentication.</summary>
public sealed class NativeDocumentClient : IDisposable
{
    private const string InvalidCommandMessage = "Supply the fields for the operation and the exact document version for a write.";
    private static readonly JsonSerializerOptions OperationsJson = new(JsonSerializerOptions.Web)
    {
        AllowDuplicateProperties = false,
        RespectRequiredConstructorParameters = true,
        Converters = { new JsonStringEnumConverter(JsonNamingPolicy.CamelCase, allowIntegerValues: false) },
    };

    private readonly NativeEditorHttp _http;

    public NativeDocumentClient(Uri server, string applicationPathBase = "", string editorPrefix = "")
        : this(server, applicationPathBase, editorPrefix, null) { }

    internal NativeDocumentClient(Uri server, string applicationPathBase, string editorPrefix, HttpMessageHandler? handler) =>
        _http = new(server, applicationPathBase, editorPrefix, handler);

    public Task SignInAsync(string login, string password, CancellationToken cancellationToken = default) =>
        _http.SignInAsync(login, password, cancellationToken);

    /// <summary>Binds a workbook session to this client's sign-in and lifetime.</summary>
    public IExcelDocumentSession ForWorkbook(Guid document) =>
        new WorkbookSession(this, _http.DocumentEndpoint("workbooks", document, "operations"));

    /// <summary>Accepts a GUID or a workbook editor URL on the configured origin and route.</summary>
    public IExcelDocumentSession ForWorkbook(string document) =>
        ForWorkbook(_http.GetDocumentId(document, "workbooks", "workbook"));

    /// <summary>Binds a presentation session to this client's sign-in and lifetime.</summary>
    public IPowerPointDocumentSession ForPresentation(Guid document) =>
        new PresentationSession(this, _http.DocumentEndpoint("slides", document, "operations"));

    /// <summary>Accepts a GUID or a presentation editor URL on the configured origin and route.</summary>
    public IPowerPointDocumentSession ForPresentation(string document) =>
        ForPresentation(_http.GetDocumentId(document, "slides", "presentation"));

    private async Task<TResult> ExecuteAsync<TCommand, TResult>(Uri uri, TCommand command, string? validationError, bool isWrite,
        string? version, Func<Failure, TResult> errorResult, Func<TResult, (bool Success, string? Version)> outcome,
        CancellationToken cancellationToken) where TResult : class
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (validationError is not null)
            return errorResult(new(Status.InvalidCommand, validationError));

        ByteArrayContent content;
        try
        {
            content = new ByteArrayContent(JsonSerializer.SerializeToUtf8Bytes(command, OperationsJson));
        }
        catch (JsonException)
        {
            return errorResult(InvalidCommand());
        }

        using var request = new HttpRequestMessage(HttpMethod.Post, uri) { Content = content };
        content.Headers.ContentType = new MediaTypeHeaderValue("application/json");
        bool writeStarted = false;
        try
        {
            using var preflight = new HttpRequestMessage(HttpMethod.Get, uri);
            using var metadata = await _http.SendAsync(preflight, cancellationToken).ConfigureAwait(false);
            if (!metadata.IsSuccessStatusCode)
                return errorResult(HttpFailure(metadata.StatusCode, false));

            var snapshot = await metadata.Content.ReadFromJsonAsync<Snapshot>(OperationsJson, cancellationToken).ConfigureAwait(false);
            if (snapshot is null || string.IsNullOrWhiteSpace(snapshot.Version) || !NativeEditorHttp.IsValidCsrfToken(snapshot.CsrfToken))
                throw new JsonException("Invalid native editor metadata.");

            if (isWrite && !snapshot.CanEdit)
                return errorResult(new(Status.AccessDenied, "The native editor denied write access.", snapshot.Version, false));
            if (version is not null && !string.Equals(version, snapshot.Version, StringComparison.Ordinal))
                return errorResult(Stale(snapshot.Version, snapshot.CanEdit));

            request.Headers.Add(NativeEditorHttp.CsrfHeader, snapshot.CsrfToken);
            cancellationToken.ThrowIfCancellationRequested();
            writeStarted = isWrite;
            using var response = await _http.SendAsync(request, cancellationToken).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
                return errorResult(HttpFailure(response.StatusCode, isWrite));

            var result = await response.Content.ReadFromJsonAsync<TResult>(OperationsJson, cancellationToken).ConfigureAwait(false)
                ?? throw new JsonException("Missing native editor result.");
            var (success, resultVersion) = outcome(result);
            if (success && string.IsNullOrWhiteSpace(resultVersion))
                throw new JsonException("Missing native editor version.");
            if (success && !isWrite && version is not null && !string.Equals(version, resultVersion, StringComparison.Ordinal))
                return errorResult(Stale(resultVersion));
            return result;
        }
        catch (Exception error) when (error is HttpRequestException or JsonException or IOException or InvalidDataException or
            OperationCanceledException or InvalidOperationException)
        {
            if (writeStarted)
                return errorResult(OutcomeUnknown());
            cancellationToken.ThrowIfCancellationRequested();
            return errorResult(new(Status.RequestFailed, "Could not read the native editor response."));
        }
    }

    private static Failure HttpFailure(HttpStatusCode code, bool isWrite) => code switch
    {
        HttpStatusCode.Conflict or HttpStatusCode.PreconditionFailed or HttpStatusCode.Locked => Stale(),
        HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden =>
            new(Status.AccessDenied, "The native editor denied access."),
        HttpStatusCode.NotFound => new(Status.NotFound, "The document or native operations endpoint was not found."),
        HttpStatusCode.MethodNotAllowed or HttpStatusCode.UnsupportedMediaType or HttpStatusCode.UnprocessableEntity or
            HttpStatusCode.NotImplemented => new(Status.Unsupported, "The native editor does not support this operation."),
        HttpStatusCode.BadRequest => InvalidCommand(),
        _ when isWrite && ((int)code >= 500 || (int)code is >= 300 and < 400 || code == HttpStatusCode.RequestTimeout) =>
            OutcomeUnknown(),
        _ => new(Status.RequestFailed, $"The native editor returned HTTP {(int)code}."),
    };

    private static Failure InvalidCommand() =>
        new(Status.InvalidCommand, InvalidCommandMessage);

    private static Failure Stale(string? version = null, bool? canEdit = null) =>
        new(Status.Conflict, "The document changed or is locked. Read it again before retrying.", version, canEdit);

    private static Failure OutcomeUnknown() =>
        new(Status.OutcomeUnknown, "The write outcome is unknown. Read the document before attempting another write.");

    public void Dispose() => _http.Dispose();

    private sealed class WorkbookSession(NativeDocumentClient client, Uri uri) : IExcelDocumentSession
    {
        public Task<ExcelDocumentResult> ExecuteAsync(ExcelDocumentCommand command, CancellationToken cancellationToken = default)
        {
            ArgumentNullException.ThrowIfNull(command);
            return client.ExecuteAsync<ExcelDocumentCommand, ExcelDocumentResult>(uri, command,
                command.IsValid() ? null : InvalidCommandMessage, command.IsWrite,
                command.Version, ErrorResult, result => (result.Status == ExcelDocumentStatus.Success, result.Version),
                cancellationToken);
        }

        private static ExcelDocumentResult ErrorResult(Failure failure) => new(failure.Status switch
        {
            Status.AccessDenied => ExcelDocumentStatus.AccessDenied,
            Status.Conflict => ExcelDocumentStatus.Conflict,
            Status.InvalidCommand => ExcelDocumentStatus.InvalidCommand,
            Status.NotFound => ExcelDocumentStatus.NotFound,
            Status.OutcomeUnknown => ExcelDocumentStatus.OutcomeUnknown,
            Status.Unsupported => ExcelDocumentStatus.Unsupported,
            _ => ExcelDocumentStatus.RequestFailed,
        }, failure.Message, failure.Version, failure.CanEdit);
    }

    private sealed class PresentationSession(NativeDocumentClient client, Uri uri) : IPowerPointDocumentSession
    {
        public Task<PowerPointDocumentResult> ExecuteAsync(PowerPointDocumentCommand command, CancellationToken cancellationToken = default)
        {
            ArgumentNullException.ThrowIfNull(command);
            return client.ExecuteAsync<PowerPointDocumentCommand, PowerPointDocumentResult>(uri, command,
                PowerPointDocumentPackage.Validate(command), !PowerPointDocumentPackage.IsRead(command.Operation),
                command.Version, ErrorResult, result => (result.Status == PowerPointDocumentStatus.Success, result.Version),
                cancellationToken);
        }

        private static PowerPointDocumentResult ErrorResult(Failure failure) => new(failure.Status switch
        {
            Status.AccessDenied => PowerPointDocumentStatus.AccessDenied,
            Status.Conflict => PowerPointDocumentStatus.Conflict,
            Status.InvalidCommand => PowerPointDocumentStatus.InvalidCommand,
            Status.NotFound => PowerPointDocumentStatus.NotFound,
            Status.OutcomeUnknown => PowerPointDocumentStatus.OutcomeUnknown,
            Status.Unsupported => PowerPointDocumentStatus.Unsupported,
            _ => PowerPointDocumentStatus.RequestFailed,
        }, failure.Message, failure.Version, failure.CanEdit);
    }

    private enum Status { AccessDenied, Conflict, InvalidCommand, NotFound, OutcomeUnknown, RequestFailed, Unsupported }
    private sealed record Failure(Status Status, string Message, string? Version = null, bool? CanEdit = null);
    private sealed record Snapshot(string Version, bool CanEdit, string CsrfToken);
}
