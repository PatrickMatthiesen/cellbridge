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
    private static readonly JsonSerializerOptions ReviewJson = new(JsonSerializerOptions.Web)
    {
        RespectRequiredConstructorParameters = true,
        AllowDuplicateProperties = false,
    };
    private readonly NativeEditorHttp _http;

    private NativeEditorHttp.Preflight<ReviewMetadata>? _last;

    /// <summary>Creates a client for an HTTPS or development loopback origin.</summary>
    /// <remarks>The client owns the optional handler. It must preserve cookies and disable automatic redirects and retries.</remarks>
    public NativeWordReviewClient(Uri server, string applicationPathBase = "", string editorPrefix = "",
        HttpMessageHandler? handler = null) =>
        _http = new(server, applicationPathBase, editorPrefix, handler);

    public Task SignInAsync(string login, string password, CancellationToken cancellationToken = default) =>
        _http.SignInAsync(login, password, cancellationToken);

    /// <summary>Binds the shared review API to a document. The session uses this client's sign-in and lifetime.</summary>
    public IWordReviewSession ForDocument(Guid document) => ForDocument(_http, document);

    internal static IWordReviewSession ForDocument(NativeEditorHttp http, Guid document) =>
        new DocumentSession(http, new(http, http.DocumentEndpoint("word", document, "revisions")));

    /// <summary>Accepts a GUID or a Word editor URL on this client's configured route.</summary>
    public Guid GetDocumentId(string document) => _http.GetDocumentId(document, "word", "Word");

    private NativeEditorHttp.Preflight<ReviewMetadata> Session(Guid document)
    {
        var uri = _http.DocumentEndpoint("word", document, "revisions");
        var last = Volatile.Read(ref _last);
        if (last?.Uri == uri)
            return last;
        var next = new NativeEditorHttp.Preflight<ReviewMetadata>(_http, uri);
        Volatile.Write(ref _last, next);
        return next;
    }

    public Task<NativeWordReviewSnapshot> ListAsync(Guid document, CancellationToken cancellationToken = default) =>
        ListAsync(_http, Session(document), cancellationToken);

    private static async Task<NativeWordReviewSnapshot> ListAsync(NativeEditorHttp http,
        NativeEditorHttp.Preflight<ReviewMetadata> session, CancellationToken cancellationToken)
    {
        using var operation = http.BeginOperation();
        session.Take(out var ticket);
        var current = await ReadAsync(http, session.Uri, cancellationToken).ConfigureAwait(false);
        if (NativeEditorHttp.IsValidCsrfToken(current.CsrfToken))
            session.Save(ticket, current.Metadata);
        return current.Snapshot;
    }

    /// <summary>Applies one decision to the exact supplied version. An uncertain outcome requires a fresh read.</summary>
    public Task<NativeWordReviewSnapshot> ReviewAsync(Guid document, string version, int source, string id,
        WordReviewDecision decision, CancellationToken cancellationToken = default) =>
        ReviewAsync(_http, Session(document), version, source, id, decision, cancellationToken);

    private static async Task<NativeWordReviewSnapshot> ReviewAsync(NativeEditorHttp http,
        NativeEditorHttp.Preflight<ReviewMetadata> session, string version, int source, string id,
        WordReviewDecision decision, CancellationToken cancellationToken)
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
        cancellationToken.ThrowIfCancellationRequested();
        using var operation = http.BeginOperation();
        var uri = session.Uri;
        var current = session.Take(out var ticket);
        var target = current?.FindTarget(source, id) ?? -1;
        // A permission change need not change the document version.
        if (current is null || current.Version != version || !current.CanReview ||
            target >= 0 && !current.Targets[target].CanReview)
        {
            current = (await ReadAsync(http, uri, cancellationToken).ConfigureAwait(false)).Metadata;
            target = current.FindTarget(source, id);
        }
        if (!string.Equals(version, current.Version, StringComparison.Ordinal))
            throw new NativeWordReviewException(WordReviewStatus.Conflict,
                "The Word document version changed. List revisions again before reviewing.", current.Version);

        if (target < 0)
            throw new NativeWordReviewException(WordReviewStatus.NotFound, "The requested Word revision was not found.");
        if (!current.CanReview || !current.Targets[target].CanReview)
            throw new NativeWordReviewException(WordReviewStatus.Unsupported, "The requested Word revision cannot be reviewed.");
        if (!NativeEditorHttp.IsValidCsrfToken(current.CsrfToken))
            throw new NativeWordReviewException(WordReviewStatus.RequestFailed, "The native editor did not issue a valid CSRF token.");

        using var request = new HttpRequestMessage(HttpMethod.Post, uri)
        {
            Content = JsonContent.Create(new { version, source, id, decision = action }),
        };
        request.Headers.Add(NativeEditorHttp.CsrfHeader, current.CsrfToken);
        cancellationToken.ThrowIfCancellationRequested();
        try
        {
            await request.Content.LoadIntoBufferAsync(2 * 1024 * 1024, cancellationToken).ConfigureAwait(false);
        }
        catch (HttpRequestException)
        {
            throw new NativeWordReviewException(WordReviewStatus.RequestFailed, "The Word review command exceeds 2 MiB.");
        }
        var saved = await SendAsync(http, request, cancellationToken).ConfigureAwait(false);
        if (string.Equals(version, saved.Version, StringComparison.Ordinal))
            throw OutcomeUnknown();
        if (NativeEditorHttp.IsValidCsrfToken(saved.CsrfToken))
            session.Save(ticket, saved.Metadata);
        return saved.Snapshot;
    }

    private static async Task<ReviewResponse> ReadAsync(NativeEditorHttp http, Uri uri, CancellationToken cancellationToken)
    {
        using var request = new HttpRequestMessage(HttpMethod.Get, uri);
        return await SendAsync(http, request, cancellationToken).ConfigureAwait(false);
    }

    private static async Task<ReviewResponse> SendAsync(NativeEditorHttp http, HttpRequestMessage request,
        CancellationToken cancellationToken)
    {
        bool write = request.Method == HttpMethod.Post;
        try
        {
            using var response = await http.SendAsync(request, cancellationToken).ConfigureAwait(false);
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
                throw OutcomeUnknown(NativeEditorHttp.Describe(error));
            cancellationToken.ThrowIfCancellationRequested();
            throw new NativeWordReviewException(WordReviewStatus.RequestFailed, $"Could not read Word revisions. {NativeEditorHttp.Describe(error)}");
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
        _ when write && ((int)code >= 500 || (int)code is >= 300 and < 400 || code == HttpStatusCode.RequestTimeout) => OutcomeUnknown($"HTTP {(int)code}."),
        _ => new(WordReviewStatus.RequestFailed, $"The native editor returned HTTP {(int)code}."),
    };

    private static NativeWordReviewException OutcomeUnknown(string reason = "The server returned the previous version.") =>
        new(WordReviewStatus.OutcomeUnknown, $"{reason} The review outcome is unknown. List revisions before attempting another review.");

    public void Dispose() => _http.Dispose();

    private sealed class DocumentSession(NativeEditorHttp http, NativeEditorHttp.Preflight<ReviewMetadata> session) : IWordReviewSession
    {
        public Task<WordReviewResult> ListAsync(CancellationToken cancellationToken) =>
            ReadResultAsync(() => NativeWordReviewClient.ListAsync(http, session, cancellationToken));

        public Task<WordReviewResult> DecideAsync(string version, int source, string id, WordReviewDecision decision,
            CancellationToken cancellationToken) =>
            ReadResultAsync(() => ReviewAsync(http, session, version, source, id, decision, cancellationToken));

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

    // Retain identifiers and capability flags, without keeping the revision text and authors alive.
    private sealed record ReviewMetadata(string Version, bool CanReview, string? CsrfToken,
        (int Source, string Id, bool CanReview)[] Targets)
    {
        internal int FindTarget(int source, string id) =>
            Array.FindIndex(Targets, item => item.Source == source && item.Id == id);
    }

    private sealed class ReviewResponse
    {
        [JsonRequired] public string Version { get; init; } = null!;
        [JsonRequired] public bool CanReview { get; init; }
        [JsonRequired] public WordTrackedChange[] Revisions { get; init; } = null!;
        public string? CsrfToken { get; init; }

        public NativeWordReviewSnapshot Snapshot => new(Version, CanReview, Revisions);
        public ReviewMetadata Metadata => new(Version, CanReview, CsrfToken,
            Array.ConvertAll(Revisions, item => (item.Source, item.Id, item.CanReview)));
    }
}
