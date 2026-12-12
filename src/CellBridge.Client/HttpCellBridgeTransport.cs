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
/// <remarks>Configure authentication on the HTTP client. Disable automatic redirects on its handler
/// to keep authenticated requests and real-time tickets on the configured origin.</remarks>
public sealed class HttpCellBridgeTransport : ICellBridgeClientTransport
{
    private const string ServicePath = "/_vti_bin/cellstorage.svc";
    private const string ServiceSuffix = "/CellStorageService";
    private const long DefaultMaxResponseBytes = 192L * 1024 * 1024;

    private readonly HttpClient _client;
    private readonly Uri _origin;
    private readonly Uri? _initialEndpoint;
    private readonly ConcurrentDictionary<Uri, Uri>? _sharePointEndpoints;
    private readonly string _sharePointServicePath = ServicePath;
    private readonly long _maxResponseBytes;
    private volatile bool _supportsConditionalReview;

    /// <summary>Whether the current CellBridge endpoint advertised conditional review writes.</summary>
    public bool SupportsConditionalReview => _supportsConditionalReview;

    public HttpCellBridgeTransport(HttpClient client, Uri publicOrigin, string applicationPathBase = "",
        long maxResponseBytes = DefaultMaxResponseBytes)
        : this(client, publicOrigin, maxResponseBytes)
    {
        _initialEndpoint = new Uri(_origin, EncodeMount(applicationPathBase) + ServicePath);
    }

    /// <summary>Creates a SharePoint SOAP 1.1 MTOM transport for the specified origin.</summary>
    /// <param name="client">The caller-owned client. Its handler must disable automatic redirects.</param>
    /// <param name="publicOrigin">The origin of all document and service URLs.</param>
    /// <param name="initialEndpoint">An optional full service URI to use before SharePoint returns its canonical web URL.</param>
    /// <param name="maxResponseBytes">The maximum buffered response size.</param>
    public static HttpCellBridgeTransport ForSharePoint(HttpClient client, Uri publicOrigin, Uri? initialEndpoint = null,
        long maxResponseBytes = DefaultMaxResponseBytes) => new(client, publicOrigin, maxResponseBytes, initialEndpoint);

    private HttpCellBridgeTransport(HttpClient client, Uri publicOrigin, long maxResponseBytes, Uri? initialEndpoint)
        : this(client, publicOrigin, maxResponseBytes)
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

    private HttpCellBridgeTransport(HttpClient client, Uri publicOrigin, long maxResponseBytes)
    {
        ArgumentNullException.ThrowIfNull(client);
        ArgumentNullException.ThrowIfNull(publicOrigin);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxResponseBytes);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(maxResponseBytes, Array.MaxLength);
        if (!publicOrigin.IsAbsoluteUri || publicOrigin.Scheme is not ("http" or "https") ||
            publicOrigin.AbsolutePath != "/" || publicOrigin.UserInfo.Length != 0 ||
            publicOrigin.Query.Length != 0 || publicOrigin.Fragment.Length != 0)
            throw new ArgumentException("An HTTP(S) origin without credentials, path, query or fragment is required.", nameof(publicOrigin));

        _client = client;
        _origin = publicOrigin;
        _maxResponseBytes = maxResponseBytes;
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

    public async Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request,
        CancellationToken cancellationToken = default)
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
            using var response = await _client.SendAsync(message, HttpCompletionOption.ResponseHeadersRead, ct)
                .ConfigureAwait(false);
            _supportsConditionalReview = documents is null && response.IsSuccessStatusCode &&
                response.RequestMessage?.RequestUri == message.RequestUri &&
                response.Headers.TryGetValues("X-CellBridge-Review", out var capabilities) &&
                capabilities.SequenceEqual(["conditional-v1"]);
            if (documents is not null)
            {
                if (response.RequestMessage?.RequestUri is { } finalUri && !IsSameOriginUrl(finalUri))
                    throw new HttpRequestException("The SharePoint request was redirected outside its configured origin.");
                if ((int)response.StatusCode is >= 300 and < 400)
                    throw new HttpRequestException("The SharePoint service returned an HTTP redirect.", null, response.StatusCode);
            }
            if (response.StatusCode == HttpStatusCode.RequestEntityTooLarge)
                response.EnsureSuccessStatusCode();
            var contentType = response.Content.Headers.ContentType;
            if (contentType?.MediaType?.ToLowerInvariant() is not ("text/xml" or "application/soap+xml" or "multipart/related"))
            {
                response.EnsureSuccessStatusCode();
                throw new InvalidDataException("The server did not return a SOAP or MTOM response.");
            }

            await response.Content.LoadIntoBufferAsync(_maxResponseBytes, ct).ConfigureAwait(false);
            var bytes = await response.Content.ReadAsByteArrayAsync(ct).ConfigureAwait(false);
            var parsed = CellStorageResponseParser.Parse(bytes, contentType.ToString(), request);
            if (parsed.Fault is null)
            {
                response.EnsureSuccessStatusCode();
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
        ClassicSignalRChannel.TryConnectAsync(_client, _origin, target, cancellationToken);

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
