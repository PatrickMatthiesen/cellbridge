using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.Client.Excel;
using CellBridge.Client.PowerPoint;
using CellBridge.Client.Word;

namespace CellBridge.Client;

/// <summary>Executes Word review, Excel and PowerPoint operations over the native editor API with WebDemo cookie authentication.</summary>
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

    /// <summary>Creates a client for an HTTPS or development loopback origin.</summary>
    /// <remarks>The client owns the optional handler. It must preserve cookies and disable automatic redirects and retries.</remarks>
    public NativeDocumentClient(Uri server, string applicationPathBase = "", string editorPrefix = "",
        HttpMessageHandler? handler = null) =>
        _http = new(server, applicationPathBase, editorPrefix, handler);

    public Task SignInAsync(string login, string password, CancellationToken cancellationToken = default) =>
        _http.SignInAsync(login, password, cancellationToken);

    /// <summary>Binds Word review to the same sign-in and lifetime as workbook and presentation sessions.</summary>
    public IWordReviewSession ForWordReview(Guid document) => NativeWordReviewClient.ForDocument(_http, document);

    /// <summary>Accepts a GUID or a Word editor URL on the configured origin and route.</summary>
    public IWordReviewSession ForWordReview(string document) =>
        ForWordReview(_http.GetDocumentId(document, "word", "Word"));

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

    private async Task<TResult> ExecuteAsync<TCommand, TResult>(NativeEditorHttp.Preflight<Snapshot> session,
        TCommand command, string? validationError, bool isWrite, string? version, Func<Failure, TResult> errorResult,
        Func<TResult, (bool Success, string? Version, bool? CanEdit)> outcome,
        CancellationToken cancellationToken) where TResult : class
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (validationError is not null)
            return errorResult(new(Status.InvalidCommand, validationError));

        using var request = new HttpRequestMessage(HttpMethod.Post, session.Uri)
        {
            Content = JsonContent.Create(command, options: OperationsJson),
        };
        try
        {
            await request.Content.LoadIntoBufferAsync(16 * 1024 * 1024, cancellationToken).ConfigureAwait(false);
        }
        catch (HttpRequestException)
        {
            return errorResult(new(Status.InvalidCommand, "The native editor command exceeds 16 MiB."));
        }
        catch (JsonException)
        {
            return errorResult(InvalidCommand());
        }

        using var operation = _http.BeginOperation();
        bool writeStarted = false;
        string stage = "metadata";
        try
        {
            var snapshot = session.Take(out var ticket);
            if (snapshot is null || isWrite && (snapshot.Version != version || snapshot.CanEdit != true))
            {
                using var preflight = new HttpRequestMessage(HttpMethod.Get, session.Uri);
                using var metadata = await _http.SendAsync(preflight, cancellationToken, 64 * 1024).ConfigureAwait(false);
                if (!metadata.IsSuccessStatusCode)
                    return errorResult(HttpFailure(metadata.StatusCode, false));

                snapshot = await metadata.Content.ReadFromJsonAsync<Snapshot>(OperationsJson, cancellationToken).ConfigureAwait(false);
                if (snapshot is null || string.IsNullOrWhiteSpace(snapshot.Version) || !NativeEditorHttp.IsValidCsrfToken(snapshot.CsrfToken))
                    throw new JsonException("Invalid native editor metadata.");

                if (isWrite && snapshot.CanEdit != true)
                    return errorResult(new(Status.AccessDenied, "The native editor denied write access.", snapshot.Version, false));
                if (version is not null && version != snapshot.Version)
                    return errorResult(Stale(snapshot.Version, snapshot.CanEdit));
            }

            stage = "operation";
            request.Headers.Add(NativeEditorHttp.CsrfHeader, snapshot.CsrfToken);
            cancellationToken.ThrowIfCancellationRequested();
            writeStarted = isWrite;
            using var response = await _http.SendAsync(request, cancellationToken).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
                return errorResult(HttpFailure(response.StatusCode, isWrite));

            var result = await response.Content.ReadFromJsonAsync<TResult>(OperationsJson, cancellationToken).ConfigureAwait(false)
                ?? throw new JsonException("Missing native editor result.");
            var (success, resultVersion, canEdit) = outcome(result);
            if (success && string.IsNullOrWhiteSpace(resultVersion))
                throw new JsonException("Missing native editor version.");
            if (success && !isWrite && version is not null && !string.Equals(version, resultVersion, StringComparison.Ordinal))
                return errorResult(Stale(resultVersion, canEdit));
            if (success)
                session.Save(ticket, new(resultVersion!, canEdit, snapshot.CsrfToken));
            return result;
        }
        catch (Exception error) when (error is HttpRequestException or JsonException or IOException or InvalidDataException or
            OperationCanceledException or InvalidOperationException)
        {
            if (writeStarted)
                return errorResult(OutcomeUnknown(NativeEditorHttp.Describe(error)));
            cancellationToken.ThrowIfCancellationRequested();
            return errorResult(new(Status.RequestFailed, $"Native editor {stage} failed. {NativeEditorHttp.Describe(error)}"));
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
        HttpStatusCode.BadRequest => new(Status.InvalidCommand,
            "The server rejected the command or request token. Check the fields and read the document again."),
        _ when isWrite && ((int)code >= 500 || (int)code is >= 300 and < 400 || code == HttpStatusCode.RequestTimeout) =>
            OutcomeUnknown($"HTTP {(int)code}."),
        _ => new(Status.RequestFailed, $"The native editor returned HTTP {(int)code}."),
    };

    private static Failure InvalidCommand() =>
        new(Status.InvalidCommand, InvalidCommandMessage);

    private static Failure Stale(string? version = null, bool? canEdit = null) =>
        new(Status.Conflict, "The document changed or is locked. Read it again before retrying.", version, canEdit);

    private static Failure OutcomeUnknown(string reason) =>
        new(Status.OutcomeUnknown, $"{reason} The write outcome is unknown. Read the document before attempting another write.");

    public void Dispose() => _http.Dispose();

    private sealed class WorkbookSession(NativeDocumentClient client, Uri uri) : IExcelDocumentSession
    {
        private readonly NativeEditorHttp.Preflight<Snapshot> _session = new(client._http, uri);

        public Task<ExcelDocumentResult> ExecuteAsync(ExcelDocumentCommand command, CancellationToken cancellationToken = default)
        {
            ArgumentNullException.ThrowIfNull(command);
            return client.ExecuteAsync<ExcelDocumentCommand, ExcelDocumentResult>(_session, command,
                command.IsValid() ? null : InvalidCommandMessage, command.IsWrite,
                command.Version, ErrorResult, result => (result.Status == ExcelDocumentStatus.Success, result.Version, result.CanEdit),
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
        private readonly NativeEditorHttp.Preflight<Snapshot> _session = new(client._http, uri);

        public Task<PowerPointDocumentResult> ExecuteAsync(PowerPointDocumentCommand command, CancellationToken cancellationToken = default)
        {
            ArgumentNullException.ThrowIfNull(command);
            return client.ExecuteAsync<PowerPointDocumentCommand, PowerPointDocumentResult>(_session, command,
                PowerPointDocumentPackage.Validate(command), !PowerPointDocumentPackage.IsRead(command.Operation),
                command.Version, ErrorResult, result => (result.Status == PowerPointDocumentStatus.Success, result.Version, result.CanEdit),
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
    private sealed record Snapshot(string Version, bool? CanEdit, string CsrfToken);
}
