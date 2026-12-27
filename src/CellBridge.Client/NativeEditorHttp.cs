using System.Net;
using System.Text.Json;

namespace CellBridge.Client;

internal sealed class NativeEditorHttp : IDisposable
{
    internal const string CsrfHeader = "X-CellBridge-CSRF";
    private const int MaxResultBytes = 64 * 1024 * 1024;
    private readonly HttpClient _http;
    private readonly Uri _origin;
    private readonly string _mount;
    private readonly string _routeBase;
    private readonly Lock _login = new();
    private int _operations;
    private bool _signingIn;
    private object _identity = new();

    internal NativeEditorHttp(Uri server, string applicationPathBase, string editorPrefix, HttpMessageHandler? handler)
    {
        HttpCellBridgeTransport.ValidateOrigin(server);
        _origin = server;
        _mount = applicationPathBase;
        _routeBase = HttpCellBridgeTransport.EncodeMount(applicationPathBase) + HttpCellBridgeTransport.EncodeMount(editorPrefix);
        _http = new HttpClient(handler ?? new SocketsHttpHandler
        {
            AllowAutoRedirect = false,
            PooledConnectionLifetime = TimeSpan.FromMinutes(5),
        });
    }

    internal async Task SignInAsync(string login, string password, CancellationToken cancellationToken)
    {
        lock (_login)
        {
            if (_operations != 0 || _signingIn)
                throw new InvalidOperationException("Finish pending native editor requests before signing in.");
            _signingIn = true;
            _identity = new();
        }
        try
        {
            await WebDemoLogin.SignInAsync(_http, _origin, login, password, cancellationToken, _mount).ConfigureAwait(false);
        }
        finally
        {
            lock (_login)
                _signingIn = false;
        }
    }

    // Keep an account switch out of the interval between a preflight and its POST.
    internal Operation BeginOperation()
    {
        lock (_login)
        {
            if (_signingIn)
                throw new InvalidOperationException("Wait for sign-in to complete before using the native editor.");
            _operations++;
            return new(this);
        }
    }

    internal readonly struct Operation(NativeEditorHttp client) : IDisposable
    {
        public void Dispose()
        {
            lock (client._login)
                client._operations--;
        }
    }

    // The bound session holds at most one preflight. Only validated successes repopulate it.
    internal sealed class Preflight<T>(NativeEditorHttp client, Uri uri) where T : class
    {
        private object? _identity;
        private long _generation;
        private T? _value;
        internal Uri Uri => uri;
        internal readonly record struct Ticket(object Identity, long Generation);

        internal T? Take(out Ticket ticket)
        {
            lock (client._login)
            {
                ticket = new(client._identity, ++_generation);
                var value = _identity == ticket.Identity ? _value : null;
                _value = null;
                return value;
            }
        }

        internal void Save(Ticket ticket, T value)
        {
            lock (client._login)
            {
                // A later operation consumes the slot even when it fails. An older response
                // cannot refill it or carry a token across a cookie change on another session.
                if (ticket.Generation != _generation || ticket.Identity != client._identity)
                    return;
                _identity = ticket.Identity;
                _value = value;
            }
        }
    }

    internal Uri DocumentEndpoint(string section, Guid document, string operation)
    {
        ValidateDocumentId(document);
        return new Uri(_origin, $"{_routeBase}/api/{section}/{document:D}/{operation}");
    }

    internal Guid GetDocumentId(string document, string section, string editor)
    {
        if (Guid.TryParse(document, out var id) && id != Guid.Empty)
            return id;

        var pagePrefix = $"{_routeBase}/{section}/";
        if (Uri.TryCreate(document, UriKind.Absolute, out var uri) && uri.IsWellFormedOriginalString() &&
            uri.UserInfo.Length == 0 && uri.Query.Length == 0 && uri.Fragment.Length == 0 &&
            uri.GetLeftPart(UriPartial.Authority).Equals(_origin.GetLeftPart(UriPartial.Authority), StringComparison.OrdinalIgnoreCase) &&
            uri.AbsolutePath.StartsWith(pagePrefix, StringComparison.Ordinal) &&
            Guid.TryParseExact(uri.AbsolutePath[pagePrefix.Length..], "D", out id) && id != Guid.Empty)
            return id;

        throw new ArgumentException($"Supply a document GUID or a {editor} editor URL on the configured native server and route.", nameof(document));
    }

    internal static void ValidateDocumentId(Guid document)
    {
        if (document == Guid.Empty)
            throw new ArgumentException("Supply a nonempty document GUID.", nameof(document));
    }

    internal static bool IsValidCsrfToken(string? token) =>
        token is { Length: > 0 and <= 8192 } && token.All(c => char.IsAsciiLetterOrDigit(c) || c is '-' or '_');

    internal async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken,
        int maxResponseBytes = MaxResultBytes)
    {
        request.Headers.Accept.ParseAdd("application/json");
        var response = await HttpCellBridgeTransport.SendBoundedAsync(_http, request, maxResponseBytes, cancellationToken)
            .ConfigureAwait(false);
        if (response.Headers.Contains("Set-Cookie") ||
            response.StatusCode is HttpStatusCode.BadRequest or HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden)
        {
            lock (_login)
                _identity = new();
        }
        return response;
    }

    internal static string Describe(Exception error) => error switch
    {
        JsonException => "The server returned invalid JSON or missing fields.",
        OperationCanceledException => "The request was canceled or timed out.",
        HttpRequestException { HttpRequestError: HttpRequestError.ConfigurationLimitExceeded } =>
            "The response exceeded the size limit.",
        HttpRequestException http => $"HTTP request failed ({http.HttpRequestError}).",
        _ => "The server response could not be read.",
    };

    public void Dispose() => _http.Dispose();
}
