using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace CellBridge.Client.Word;

public sealed record NativeWordReviewSnapshot(string Version, bool CanReview, IReadOnlyList<WordTrackedChange> Revisions);

public sealed class NativeWordReviewException : IOException
{
    internal NativeWordReviewException(WordReviewStatus status, string message, string? version = null)
        : base(message)
    {
        Status = status;
        Version = version;
    }

    public WordReviewStatus Status { get; }
    public string? Version { get; }
}

/// <summary>Reviews Word revisions over the native editor API with WebDemo cookie authentication.</summary>
public sealed class NativeWordReviewClient : IDisposable
{
    private const string CsrfHeader = "X-CellBridge-CSRF";
    private static readonly JsonSerializerOptions ReviewJson = new(JsonSerializerOptions.Web)
    {
        RespectRequiredConstructorParameters = true,
    };
    private readonly HttpClient _http;
    private readonly Uri _origin;
    private readonly string _mount;
    private readonly string _routeBase;

    public NativeWordReviewClient(Uri server, string applicationPathBase = "", string editorPrefix = "")
        : this(server, applicationPathBase, editorPrefix, CreateHandler()) { }

    internal NativeWordReviewClient(Uri server, string applicationPathBase, string editorPrefix, HttpMessageHandler handler)
    {
        _origin = ValidateOrigin(server);
        _mount = applicationPathBase;
        _routeBase = HttpCellBridgeTransport.EncodeMount(applicationPathBase) + HttpCellBridgeTransport.EncodeMount(editorPrefix);
        _http = new HttpClient(handler);
    }

    private static Uri ValidateOrigin(Uri server)
    {
        ArgumentNullException.ThrowIfNull(server);
        if (server.IsAbsoluteUri && server.IsWellFormedOriginalString() && server.Scheme == Uri.UriSchemeHttps &&
            server.UserInfo.Length == 0 && server.Query.Length == 0 && server.Fragment.Length == 0)
        {
            int slash = server.OriginalString.IndexOf('/', "https://".Length);
            if (slash < 0 || slash == server.OriginalString.Length - 1)
                return server;
        }

        throw new ArgumentException("Supply a configured HTTPS server origin without a path, credentials, query or fragment.", nameof(server));
    }

    private static HttpClientHandler CreateHandler() => new()
    {
        AllowAutoRedirect = false,
        CookieContainer = new CookieContainer(),
        UseDefaultCredentials = false,
    };

    public Task SignInAsync(string login, string password, CancellationToken cancellationToken = default) =>
        WebDemoLogin.SignInAsync(_http, _origin, login, password, cancellationToken, _mount);

    /// <summary>Binds the shared review API to a document. The session uses this client's sign-in and lifetime.</summary>
    public IWordReviewSession ForDocument(Guid document)
    {
        ValidateDocumentId(document);
        return new DocumentSession(this, document);
    }

    /// <summary>Accepts a GUID or a Word editor URL on this client's configured route.</summary>
    public Guid GetDocumentId(string document)
    {
        if (Guid.TryParse(document, out var id) && id != Guid.Empty)
            return id;

        var pagePrefix = _routeBase + "/word/";
        if (Uri.TryCreate(document, UriKind.Absolute, out var uri) && uri.IsWellFormedOriginalString() &&
            uri.UserInfo.Length == 0 && uri.Query.Length == 0 && uri.Fragment.Length == 0 &&
            uri.GetLeftPart(UriPartial.Authority).Equals(_origin.GetLeftPart(UriPartial.Authority), StringComparison.OrdinalIgnoreCase) &&
            uri.AbsolutePath.StartsWith(pagePrefix, StringComparison.Ordinal) &&
            Guid.TryParseExact(uri.AbsolutePath[pagePrefix.Length..], "D", out id) && id != Guid.Empty)
            return id;

        throw new ArgumentException("Supply a document GUID or a Word editor URL on the configured native server and route.", nameof(document));
    }

    public async Task<NativeWordReviewSnapshot> ListAsync(Guid document, CancellationToken cancellationToken = default) =>
        (await ReadAsync(GetReviewUri(document), cancellationToken).ConfigureAwait(false)).Snapshot;

    /// <summary>Applies one decision to the exact supplied version. An uncertain outcome requires a fresh read.</summary>
    public async Task<NativeWordReviewSnapshot> ReviewAsync(Guid document, string version, int source, string id,
        WordReviewDecision decision, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(version);
        ArgumentException.ThrowIfNullOrWhiteSpace(id);
        ArgumentOutOfRangeException.ThrowIfNegative(source);
        var action = decision switch
        {
            WordReviewDecision.Accept => "accept",
            WordReviewDecision.Reject => "reject",
            _ => throw new ArgumentOutOfRangeException(nameof(decision)),
        };
        var uri = GetReviewUri(document);
        var current = await ReadAsync(uri, cancellationToken).ConfigureAwait(false);
        if (!string.Equals(version, current.Snapshot.Version, StringComparison.Ordinal))
            throw new NativeWordReviewException(WordReviewStatus.Conflict,
                "The Word document version changed. List revisions again before reviewing.", current.Snapshot.Version);

        var change = current.Snapshot.Revisions.FirstOrDefault(revision => revision.Source == source && revision.Id == id);
        if (change is null)
            throw new NativeWordReviewException(WordReviewStatus.NotFound, "The requested Word revision was not found.");
        if (!current.Snapshot.CanReview || !change.CanReview)
            throw new NativeWordReviewException(WordReviewStatus.Unsupported, "The requested Word revision cannot be reviewed.");
        if (string.IsNullOrWhiteSpace(current.CsrfToken) || current.CsrfToken.Any(char.IsControl))
            throw new NativeWordReviewException(WordReviewStatus.RequestFailed, "The native editor did not issue a valid CSRF token.");

        using var request = new HttpRequestMessage(HttpMethod.Post, uri)
        {
            Content = JsonContent.Create(new { version, source, id, decision = action }),
        };
        request.Headers.Add(CsrfHeader, current.CsrfToken);
        cancellationToken.ThrowIfCancellationRequested();
        var saved = await SendAsync(request, cancellationToken).ConfigureAwait(false);
        if (string.Equals(version, saved.Version, StringComparison.Ordinal))
            throw OutcomeUnknown();
        return saved.Snapshot;
    }

    private Uri GetReviewUri(Guid document)
    {
        ValidateDocumentId(document);
        return new Uri(_origin, $"{_routeBase}/api/word/{document:D}/revisions");
    }

    private static void ValidateDocumentId(Guid document)
    {
        if (document == Guid.Empty)
            throw new ArgumentException("Supply a nonempty document GUID.", nameof(document));
    }

    private async Task<ReviewResponse> ReadAsync(Uri uri, CancellationToken cancellationToken)
    {
        using var request = new HttpRequestMessage(HttpMethod.Get, uri);
        return await SendAsync(request, cancellationToken).ConfigureAwait(false);
    }

    private async Task<ReviewResponse> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        bool write = request.Method == HttpMethod.Post;
        try
        {
            request.Headers.Accept.ParseAdd("application/json");
            using var response = await _http.SendAsync(request, cancellationToken).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
                throw HttpFailure(response.StatusCode, write);

            var data = await response.Content.ReadFromJsonAsync<ReviewResponse>(ReviewJson, cancellationToken).ConfigureAwait(false);
            if (data is null || string.IsNullOrWhiteSpace(data.Version) || data.Revisions is null ||
                data.Revisions.Any(revision => revision is null || string.IsNullOrWhiteSpace(revision.Id) ||
                    revision.Source < 0 || revision.Start < 0 || revision.Length < 0 ||
                    revision.Kind is null || revision.Text is null || revision.Author is null))
                throw new JsonException("Invalid native Word review response.");
            return data;
        }
        catch (Exception error) when (error is HttpRequestException or JsonException or OperationCanceledException or InvalidOperationException ||
            error is IOException and not NativeWordReviewException)
        {
            if (write)
                throw OutcomeUnknown();
            cancellationToken.ThrowIfCancellationRequested();
            throw new NativeWordReviewException(WordReviewStatus.RequestFailed, "Could not read the native Word revisions.");
        }
    }

    private static NativeWordReviewException HttpFailure(HttpStatusCode code, bool write) => code switch
    {
        HttpStatusCode.Conflict or HttpStatusCode.PreconditionFailed or HttpStatusCode.Locked =>
            new(WordReviewStatus.Conflict, "The Word document changed or is locked. List revisions again before reviewing."),
        HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden =>
            new(WordReviewStatus.AccessDenied, "The native editor denied access to Word revisions."),
        HttpStatusCode.NotFound => new(WordReviewStatus.NotFound, "The Word document or revision endpoint was not found."),
        HttpStatusCode.MethodNotAllowed or HttpStatusCode.UnsupportedMediaType or HttpStatusCode.UnprocessableEntity or HttpStatusCode.NotImplemented =>
            new(WordReviewStatus.Unsupported, "The native editor does not support this Word review operation."),
        _ when write && ((int)code >= 500 || (int)code is >= 300 and < 400 || code == HttpStatusCode.RequestTimeout) => OutcomeUnknown(),
        _ => new(WordReviewStatus.RequestFailed, $"The native editor returned HTTP {(int)code}."),
    };

    private static NativeWordReviewException OutcomeUnknown() => new(WordReviewStatus.OutcomeUnknown,
        "The review outcome is unknown. List revisions before attempting another review.");

    public void Dispose() => _http.Dispose();

    private sealed class DocumentSession(NativeWordReviewClient client, Guid document) : IWordReviewSession
    {
        public Task<WordReviewResult> ListAsync(CancellationToken cancellationToken) =>
            ReadResultAsync(() => client.ListAsync(document, cancellationToken));

        public Task<WordReviewResult> DecideAsync(string version, int source, string id, WordReviewDecision decision,
            CancellationToken cancellationToken) =>
            ReadResultAsync(() => client.ReviewAsync(document, version, source, id, decision, cancellationToken));

        private static async Task<WordReviewResult> ReadResultAsync(Func<Task<NativeWordReviewSnapshot>> operation)
        {
            try
            {
                var result = await operation().ConfigureAwait(false);
                return new(WordReviewStatus.Success, Version: result.Version, CanReview: result.CanReview,
                    Revisions: result.Revisions);
            }
            catch (NativeWordReviewException error)
            {
                return new(error.Status, error.Message, error.Version);
            }
        }
    }

    private sealed class ReviewResponse
    {
        [JsonRequired] public string Version { get; init; } = null!;
        [JsonRequired] public bool CanReview { get; init; }
        [JsonRequired] public WordTrackedChange[] Revisions { get; init; } = null!;
        public string? CsrfToken { get; init; }

        public NativeWordReviewSnapshot Snapshot => new(Version, CanReview, Revisions);
    }
}
