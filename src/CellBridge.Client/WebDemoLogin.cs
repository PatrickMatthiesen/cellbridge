using System.Net;
using System.Text.RegularExpressions;

namespace CellBridge.Client;

/// <summary>Signs in to WebDemo with the same antiforgery form as its browser login.</summary>
public static partial class WebDemoLogin
{
    private const int MaxLoginBytes = 1024 * 1024;

    /// <summary>Uses a caller-owned HTTP client configured with cookies and automatic redirects disabled.</summary>
    public static async Task SignInAsync(HttpClient client, Uri origin, string login, string password,
        CancellationToken cancellationToken = default, string applicationPathBase = "")
    {
        ArgumentNullException.ThrowIfNull(client);
        HttpCellBridgeTransport.ValidateOrigin(origin);
        var mount = HttpCellBridgeTransport.EncodeMount(applicationPathBase);
        var loginPage = new Uri(origin, mount + "/auth/login");
        var complete = new Uri(origin, mount + "/auth/complete");
        using var page = new HttpRequestMessage(HttpMethod.Get, loginPage);
        using var loginResponse = await HttpCellBridgeTransport.SendBoundedAsync(client, page, MaxLoginBytes, cancellationToken)
            .ConfigureAwait(false);
        if (!loginResponse.IsSuccessStatusCode)
            throw new HttpRequestException($"WebDemo login page returned HTTP {(int)loginResponse.StatusCode}. Check the application path.",
                null, loginResponse.StatusCode);
        var html = await loginResponse.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
        var match = AntiforgeryToken().Match(html);
        if (!match.Success)
            throw new InvalidDataException("The WebDemo login page did not issue an antiforgery token.");

        using var form = new FormUrlEncodedContent(new Dictionary<string, string>
        {
            ["login"] = login,
            ["password"] = password,
            ["__RequestVerificationToken"] = WebUtility.HtmlDecode(match.Groups[1].Value),
            ["returnUrl"] = complete.AbsolutePath,
        });
        using var submit = new HttpRequestMessage(HttpMethod.Post, loginPage) { Content = form };
        using var response = await HttpCellBridgeTransport.SendBoundedAsync(client, submit, MaxLoginBytes, cancellationToken, complete)
            .ConfigureAwait(false);
        if (response.IsSuccessStatusCode && response.RequestMessage?.RequestUri == complete)
            return;
        if (response.StatusCode is HttpStatusCode.Found or HttpStatusCode.SeeOther &&
            response.Headers.Location is { } location && new Uri(loginPage, location) == complete)
        {
            using var verify = new HttpRequestMessage(HttpMethod.Get, complete);
            using var check = await HttpCellBridgeTransport.SendBoundedAsync(client, verify, MaxLoginBytes, cancellationToken)
                .ConfigureAwait(false);
            if (check.IsSuccessStatusCode && check.RequestMessage?.RequestUri == complete)
                return;
            throw new UnauthorizedAccessException($"WebDemo sign-in verification failed (HTTP {(int)check.StatusCode}). Check cookie storage.");
        }
        throw new UnauthorizedAccessException($"WebDemo did not complete sign-in (HTTP {(int)response.StatusCode}).");
    }

    [GeneratedRegex("name=\"__RequestVerificationToken\"[^>]*value=\"([^\"]+)\"", RegexOptions.CultureInvariant)]
    private static partial Regex AntiforgeryToken();
}
