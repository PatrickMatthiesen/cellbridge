using System.Net;

namespace CellBridge.Client;

internal sealed class NativeEditorHttp : IDisposable
{
    internal const string CsrfHeader = "X-CellBridge-CSRF";
    private readonly HttpClient _http;
    private readonly Uri _origin;
    private readonly string _mount;
    private readonly string _routeBase;

    internal NativeEditorHttp(Uri server, string applicationPathBase, string editorPrefix, HttpMessageHandler? handler)
    {
        _origin = ValidateOrigin(server);
        _mount = applicationPathBase;
        _routeBase = HttpCellBridgeTransport.EncodeMount(applicationPathBase) + HttpCellBridgeTransport.EncodeMount(editorPrefix);
        _http = new HttpClient(handler ?? new HttpClientHandler
        {
            AllowAutoRedirect = false,
            CookieContainer = new CookieContainer(),
            UseDefaultCredentials = false,
        });
    }

    internal Task SignInAsync(string login, string password, CancellationToken cancellationToken) =>
        WebDemoLogin.SignInAsync(_http, _origin, login, password, cancellationToken, _mount);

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
        !string.IsNullOrWhiteSpace(token) && !token.Any(char.IsControl);

    internal Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        request.Headers.Accept.ParseAdd("application/json");
        return _http.SendAsync(request, cancellationToken);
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

    public void Dispose() => _http.Dispose();
}
