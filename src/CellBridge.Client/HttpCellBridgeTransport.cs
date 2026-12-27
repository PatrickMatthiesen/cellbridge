using System.Collections.Concurrent;
using System.Diagnostics.CodeAnalysis;
using System.Net;
using System.Net.Http.Headers;
using System.Text;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;

namespace CellBridge.Client;

/// <summary>Executes SOAP and MTOM requests through a caller-owned HTTP client.</summary>
/// <remarks>Configure authentication on the HTTP client or provide a fresh bearer token for each
/// SOAP, negotiation and WebSocket upgrade request. Disable automatic redirects on the handler
/// to keep authenticated requests and real-time tickets on the configured origin.</remarks>
public sealed class HttpCellBridgeTransport : ICellBridgeClientTransport
{
    private const string ServicePath = "/_vti_bin/cellstorage.svc";
    private const string ServiceSuffix = "/CellStorageService";
    private const long DefaultMaxResponseBytes = 192L * 1024 * 1024;

    private readonly HttpClient _client;
    private readonly Uri _origin;
    private readonly Func<CancellationToken, ValueTask<string>>? _bearerTokenProvider;
    private readonly Uri? _initialEndpoint;
    private readonly ConcurrentDictionary<Uri, Uri>? _sharePointEndpoints;
    private readonly string _sharePointServicePath = ServicePath;
    private readonly long _maxResponseBytes;
    private enum ConditionalReview { Unsupported, Supported, RetryOnly }
    private volatile ConditionalReview _conditionalReview;

    /// <summary>Whether the current CellBridge endpoint advertised conditional review writes.</summary>
    public bool SupportsConditionalReview => _conditionalReview == ConditionalReview.Supported;

    internal bool CanRetryConditionalReview => _conditionalReview == ConditionalReview.RetryOnly;

    public HttpCellBridgeTransport(HttpClient client, Uri publicOrigin, string applicationPathBase = "",
        long maxResponseBytes = DefaultMaxResponseBytes, Func<CancellationToken, ValueTask<string>>? bearerTokenProvider = null)
        : this(client, publicOrigin, maxResponseBytes, bearerTokenProvider)
    {
        _initialEndpoint = new Uri(_origin, EncodeMount(applicationPathBase) + ServicePath);
    }

    /// <summary>Creates a SharePoint SOAP 1.1 MTOM transport for the specified origin.</summary>
    /// <param name="client">The caller-owned client. Its handler must disable automatic redirects.</param>
    /// <param name="publicOrigin">The origin of all document and service URLs.</param>
    /// <param name="initialEndpoint">An optional full service URI to use before SharePoint returns its canonical web URL.</param>
    /// <param name="maxResponseBytes">The maximum buffered response size.</param>
    /// <param name="bearerTokenProvider">Optional provider of the raw access token for each HTTP request.</param>
    public static HttpCellBridgeTransport ForSharePoint(HttpClient client, Uri publicOrigin, Uri? initialEndpoint = null,
        long maxResponseBytes = DefaultMaxResponseBytes, Func<CancellationToken, ValueTask<string>>? bearerTokenProvider = null) =>
        new(client, publicOrigin, maxResponseBytes, bearerTokenProvider, initialEndpoint);

    private HttpCellBridgeTransport(HttpClient client, Uri publicOrigin, long maxResponseBytes,
        Func<CancellationToken, ValueTask<string>>? bearerTokenProvider, Uri? initialEndpoint)
        : this(client, publicOrigin, maxResponseBytes, bearerTokenProvider)
    {
        if (initialEndpoint is not null && !IsSameOriginUrl(initialEndpoint))
            throw new ArgumentException("The initial SharePoint service URI must be absolute, on the document origin, " +
                "and without credentials, a query or a fragment.", nameof(initialEndpoint));

        _initialEndpoint = initialEndpoint;
        if (initialEndpoint?.AbsolutePath.TrimEnd('/').EndsWith(ServiceSuffix, StringComparison.OrdinalIgnoreCase) == true ||
            (initialEndpoint is null && _origin.IdnHost.Equals("d.docs.live.net", StringComparison.OrdinalIgnoreCase)))
            _sharePointServicePath += ServiceSuffix;
        _sharePointEndpoints = new();
    }

    private HttpCellBridgeTransport(HttpClient client, Uri publicOrigin, long maxResponseBytes,
        Func<CancellationToken, ValueTask<string>>? bearerTokenProvider)
    {
        ArgumentNullException.ThrowIfNull(client);
        ValidateOrigin(publicOrigin);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxResponseBytes);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(maxResponseBytes, Array.MaxLength);
        _client = client;
        _bearerTokenProvider = bearerTokenProvider;
        _origin = publicOrigin;
        _maxResponseBytes = maxResponseBytes;
    }

    internal static void ValidateOrigin(Uri origin)
    {
        ArgumentNullException.ThrowIfNull(origin);
        if (origin.IsAbsoluteUri && origin.IsWellFormedOriginalString() &&
            (origin.Scheme == "https" || origin.Scheme == "http" && (origin.IdnHost == "localhost" ||
                IPAddress.TryParse(origin.IdnHost, out var address) && IPAddress.IsLoopback(address))) &&
            origin.UserInfo.Length == 0 && origin.Query.Length == 0 && origin.Fragment.Length == 0)
        {
            int slash = origin.OriginalString.IndexOf('/', origin.Scheme.Length + 3);
            if (slash < 0 || slash == origin.OriginalString.Length - 1)
                return;
        }
        throw new ArgumentException("Supply an HTTPS origin without a path, credentials, query or fragment. HTTP is allowed on loopback only.", nameof(origin));
    }

    internal static async Task<HttpResponseMessage> SendBoundedAsync(HttpClient client, HttpRequestMessage request,
        int maxResponseBytes, CancellationToken cancellationToken, Uri? allowedRedirect = null)
    {
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        deadline.CancelAfter(client.Timeout);
        var uri = request.RequestUri;
        var response = await client.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, deadline.Token)
            .ConfigureAwait(false);
        try
        {
            if (response.RequestMessage?.RequestUri is { } final && final != uri && final != allowedRedirect)
                throw new HttpRequestException("The server redirected the request. Disable automatic redirects.");
            if (response.IsSuccessStatusCode)
                await response.Content.LoadIntoBufferAsync(maxResponseBytes, deadline.Token).ConfigureAwait(false);
            return response;
        }
        catch
        {
            response.Dispose();
            throw;
        }
    }

    internal static string EncodeMount(string applicationPathBase)
    {
        var segments = applicationPathBase.Split('/');
        if (applicationPathBase.Length != 0 &&
            (segments[0].Length != 0 || segments.Skip(1).Any(segment =>
                segment.Length == 0 || segment is "." or ".." || segment.Any(c => char.IsControl(c) || c is '\\' or '?' or '#'))))
            throw new ArgumentException("A decoded application mount path without a trailing slash is required.", nameof(applicationPathBase));

        return string.Join('/', segments.Select(Uri.EscapeDataString));
    }

    public Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request,
        CancellationToken cancellationToken = default) => ExecuteAsync(request, cancellationToken, null);

    internal async Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request,
        CancellationToken cancellationToken, Action? onDispatch)
    {
        ArgumentNullException.ThrowIfNull(request);
        var documents = _sharePointEndpoints is null ? null : GetSharePointDocuments(request);
        var endpoint = documents is null ? _initialEndpoint! : GetSharePointEndpoint(documents);
        using var message = new HttpRequestMessage(HttpMethod.Post, endpoint);
        if (documents is not null)
        {
            message.Content = new MtomContent(request.PrepareMtomMessage(CellStorageRequest.Soap11Namespace, IsPutChanges));
        }
        else if (request.Requests.SelectMany(file => file.SubRequests).Any(sub => sub.SubRequestDataBinaryMemory.HasValue))
        {
            message.Content = new MtomContent(request.PrepareMtomMessage());
        }
        else
        {
            message.Content = new StringContent(request.ToSoapEnvelope(), Encoding.UTF8);
            message.Content.Headers.ContentType = MediaTypeHeaderValue.Parse(request.SoapContentType);
        }
        message.Headers.TryAddWithoutValidation("SOAPAction", $"\"{CellStorageRequest.ExecuteAction}\"");

        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        deadline.CancelAfter(_client.Timeout);
        var ct = deadline.Token;
        try
        {
            using var response = await SendAuthorizedAsync(message, ct, onDispatch).ConfigureAwait(false);
            // The handler can mutate the request URI when following a redirect. Compare
            // with the original endpoint before trusting or retaining its capability.
            var target = response.RequestMessage?.RequestUri;
            bool denied = response.StatusCode is HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden;
            bool transient = response.StatusCode is HttpStatusCode.RequestTimeout or HttpStatusCode.TooManyRequests ||
                (int)response.StatusCode >= 500;
            if (documents is null && target == endpoint &&
                response.IsSuccessStatusCode && response.Headers.TryGetValues("X-CellBridge-Review", out var capabilities) &&
                capabilities.SequenceEqual(["conditional-v1"]))
                _conditionalReview = ConditionalReview.Supported;
            else if ((denied || transient) && _conditionalReview != ConditionalReview.Unsupported &&
                (target ?? message.RequestUri) == endpoint)
                _conditionalReview = ConditionalReview.RetryOnly;
            else
                _conditionalReview = ConditionalReview.Unsupported;
            if (response.RequestMessage?.RequestUri is { } finalUri && !IsSameOriginUrl(finalUri))
                throw new HttpRequestException("The Office request was redirected outside its configured origin.");
            if ((int)response.StatusCode is >= 300 and < 400)
                throw new HttpRequestException("The Office service returned an HTTP redirect. Check the service origin and sign-in.", null, response.StatusCode);
            // A CellBridge authorization rejection precedes dispatch, even with an XML error body.
            if (response.StatusCode == HttpStatusCode.RequestEntityTooLarge || documents is null && denied)
                EnsureSuccess(response);
            var contentType = response.Content.Headers.ContentType;
            if (contentType?.MediaType?.ToLowerInvariant() is not ("text/xml" or "application/soap+xml" or "multipart/related"))
            {
                EnsureSuccess(response);
                throw new InvalidDataException("The server did not return SOAP or MTOM. Check the service path and sign-in.");
            }

            var bytes = await ReadBodyAsync(response.Content, ct).ConfigureAwait(false);
            var parsed = CellStorageResponseParser.Parse(bytes, contentType.ToString(), request);
            if (parsed.Fault is null)
            {
                EnsureSuccess(response);
                if (documents is not null && parsed.VersionErrorCode is null or "Success")
                    UpdateSharePointEndpoints(request, documents, parsed);
            }
            return new(parsed, []);
        }
        catch (OperationCanceledException error) when (!cancellationToken.IsCancellationRequested)
        {
            throw new HttpRequestException("The CellBridge request timed out.", error);
        }
    }

    private async Task<byte[]> ReadBodyAsync(HttpContent content, CancellationToken cancellationToken)
    {
        if (content.Headers.ContentLength is not { } length)
        {
            await content.LoadIntoBufferAsync(_maxResponseBytes, cancellationToken).ConfigureAwait(false);
            return await content.ReadAsByteArrayAsync(cancellationToken).ConfigureAwait(false);
        }
        if (length > _maxResponseBytes)
            throw new HttpRequestException(HttpRequestError.ConfigurationLimitExceeded,
                $"The Office response exceeds the configured limit of {_maxResponseBytes} bytes.");

        // SOAP and MTOM responses normally supply a length. Write directly into the parser's
        // buffer. The fixed-capacity stream also rejects a body longer than advertised.
        var bytes = new byte[(int)length];
        using var buffer = new MemoryStream(bytes, writable: true);
        try
        {
            await content.CopyToAsync(buffer, cancellationToken).ConfigureAwait(false);
        }
        catch (NotSupportedException)
        {
            throw new HttpRequestException("The Office response exceeded its declared length.");
        }
        if (buffer.Position != length)
            throw new HttpRequestException("The Office response ended before its declared length.");
        return bytes;
    }

    private static void EnsureSuccess(HttpResponseMessage response)
    {
        if (response.IsSuccessStatusCode)
            return;
        var hint = response.StatusCode switch
        {
            HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden => " Check sign-in and document permissions.",
            HttpStatusCode.NotFound => " Check the service path.",
            HttpStatusCode.RequestEntityTooLarge => " The request exceeds the server limit.",
            _ => "",
        };
        throw new HttpRequestException($"The Office service returned HTTP {(int)response.StatusCode}.{hint}", null, response.StatusCode);
    }

    internal async Task<HttpResponseMessage> SendAuthorizedAsync(HttpRequestMessage request, CancellationToken cancellationToken,
        Action? onDispatch = null)
    {
        if (_bearerTokenProvider is not null)
        {
            cancellationToken.ThrowIfCancellationRequested();
            string token;
            try
            {
                token = await _bearerTokenProvider(cancellationToken).ConfigureAwait(false);
            }
            catch (Exception error) when (error is not OperationCanceledException)
            {
                throw new HttpRequestException("Could not obtain an Office bearer token. Check the token provider.");
            }
            if (string.IsNullOrEmpty(token) || token.Any(c => c is <= ' ' or > '~'))
                throw new HttpRequestException("The Office bearer token provider returned an invalid token.");
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        }
        cancellationToken.ThrowIfCancellationRequested();
        onDispatch?.Invoke();
        return await _client.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, cancellationToken).ConfigureAwait(false);
    }

    private Uri[] GetSharePointDocuments(CellStorageRequest request)
    {
        if (request.Requests.Count == 0)
            throw new InvalidDataException("RequestCollection must contain at least one Request element.");

        var documents = new Uri[request.Requests.Count];
        for (int index = 0; index < documents.Length; index++)
        {
            if (!TryGetSameOriginUrl(request.Requests[index].Url, out var document))
                throw new InvalidDataException("Each SharePoint document URL must be absolute and on the configured origin.");
            documents[index] = document;
        }
        return documents;
    }

    private Uri GetSharePointEndpoint(Uri[] documents)
    {
        var routes = _sharePointEndpoints!;
        if (routes.TryGetValue(documents[0], out var endpoint) &&
            documents.All(document => routes.TryGetValue(document, out var route) && route == endpoint))
            return endpoint;
        return _initialEndpoint ?? AppendServicePath(documents[0]);
    }

    private void UpdateSharePointEndpoints(CellStorageRequest request, Uri[] documents, CellStorageResponse response)
    {
        if (response.WebUrl.Length == 0)
            return;
        if (!TryGetSameOriginUrl(response.WebUrl, response.WebUrlIsEncoded, out var web))
            throw new InvalidDataException("The canonical SharePoint WebUrl must be absolute and on the configured origin.");

        var endpoint = AppendServicePath(web);
        var routes = _sharePointEndpoints!;
        foreach (var document in documents)
            routes[document] = endpoint;

        // The session may use the canonical file URL on its next request.
        var tokens = request.Requests.Select(file => file.RequestToken).ToHashSet();
        foreach (var file in response.Responses)
        {
            if (file.RequestToken is { } token && tokens.Contains(token) &&
                TryGetSameOriginUrl(file.Url, file.UrlIsEncoded, out var canonical))
                routes[canonical] = endpoint;
        }
    }

    private Uri AppendServicePath(Uri uri) => new(uri.GetLeftPart(UriPartial.Path).TrimEnd('/') + _sharePointServicePath);

    private bool TryGetSameOriginUrl(string value, [NotNullWhen(true)] out Uri? uri) =>
        TryGetSameOriginUrl(value, isEncoded: true, out uri);

    private bool TryGetSameOriginUrl(string value, bool isEncoded, [NotNullWhen(true)] out Uri? uri) =>
        TryParseProtocolUri(null, value, isEncoded, out uri) && IsSameOriginUrl(uri);

    internal static bool TryParseProtocolUri(Uri? baseUri, string value, bool isEncoded, [NotNullWhen(true)] out Uri? uri)
    {
        uri = null;
        if (string.IsNullOrWhiteSpace(value))
            return false;
        if (isEncoded)
            return baseUri is null ? Uri.TryCreate(value, UriKind.Absolute, out uri) : Uri.TryCreate(baseUri, value, out uri);

        int schemeEnd = value.IndexOf("://", StringComparison.Ordinal);
        if (schemeEnd >= 0)
        {
            int pathStart = value.IndexOf('/', schemeEnd + 3);
            string encoded = pathStart < 0 ? value : value[..pathStart] + EncodePathSegments(value[pathStart..]);
            return Uri.TryCreate(encoded, UriKind.Absolute, out uri);
        }

        if (baseUri is null)
            return false;
        int firstSlash = value.IndexOf('/');
        int firstColon = value.IndexOf(':');
        if (firstColon >= 0 && (firstSlash < 0 || firstColon < firstSlash))
            return false;
        return Uri.TryCreate(baseUri, EncodePathSegments(value), out uri);
    }

    private static string EncodePathSegments(string path) =>
        string.Join('/', path.Split('/').Select(Uri.EscapeDataString));

    private bool IsSameOriginUrl(Uri uri) =>
        uri.IsAbsoluteUri && uri.Scheme == _origin.Scheme && uri.IdnHost == _origin.IdnHost && uri.Port == _origin.Port &&
        uri.UserInfo.Length == 0 && uri.Query.Length == 0 && uri.Fragment.Length == 0;

    private static bool IsPutChanges(ReadOnlyMemory<byte> payload)
    {
        var reader = new BinaryReaderEx(payload);
        var request = FsshttpbCellRequest.Deserialize(reader);
        if (reader.Remaining != 0)
            throw new InvalidDataException("The binary Cell request has trailing data.");
        return request.SubRequests.Any(operation => operation.RequestType == RequestTypes.PutChanges);
    }

    public Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
        CancellationToken cancellationToken = default) =>
        ClassicSignalRChannel.TryConnectAsync(this, _client, _origin, target, cancellationToken);

    private sealed class MtomContent : HttpContent
    {
        private readonly MtomResponseMessage _message;

        public MtomContent(MtomResponseMessage message)
        {
            _message = message;
            Headers.ContentType = MediaTypeHeaderValue.Parse(message.ContentType);
        }

        protected override Task SerializeToStreamAsync(Stream stream, System.Net.TransportContext? context) =>
            _message.WriteToAsync(stream).AsTask();

        protected override Task SerializeToStreamAsync(Stream stream, System.Net.TransportContext? context,
            CancellationToken cancellationToken) => _message.WriteToAsync(stream, cancellationToken).AsTask();

        protected override bool TryComputeLength(out long length)
        {
            length = _message.ContentLength;
            return true;
        }
    }
}
