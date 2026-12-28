using System.Globalization;
using System.Net;
using System.Net.Http.Json;
using System.Security.Claims;
using System.Text.RegularExpressions;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Client;
using CellBridge.Storage.InMemory;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;

namespace CellBridge.WebDemo.Tests;

internal sealed class BrowserEditorFixture(WebApplication app) : IAsyncDisposable
{
    public IServiceProvider Services => app.Services;
    public CellBridgeDocumentService Service => app.Services.GetRequiredService<CellBridgeDocumentService>();

    public InProcessCellBridgeTransport CreateTransport(CellBridgeActor actor) =>
        new(app.Services.GetRequiredService<CellBridgeRequestProcessor>(), "https://localhost", actor,
            connector: app.Services.GetRequiredService<CellBridgeInProcessHost>().CreateRealTimeConnector(actor));

    public static async Task<BrowserEditorFixture> StartAsync(Action<IServiceCollection>? configureServices = null,
        bool enableOfficeRealTime = true, Action<WebApplication>? configureEndpoints = null)
    {
        var builder = WebApplication.CreateBuilder(new WebApplicationOptions
        {
            ApplicationName = typeof(WebDemoEndpoints).Assembly.FullName,
            EnvironmentName = "Development",
        });
        builder.WebHost.UseTestServer();
        builder.Logging.ClearProviders();
        var content = new InMemoryContentStore();
        builder.Services.AddCellBridge(new(new InMemoryDocumentRepository(content), content), requireDurability: false,
            configure: options => options.EnableOfficeRealTime = enableOfficeRealTime);
        builder.Services.AddSingleton(new AuthenticationOrigin("https://localhost"));
        builder.Services.AddAuthentication("test-cookie").AddCookie("test-cookie");
        builder.Services.AddAntiforgery(options => options.HeaderName = AuthenticationServices.AntiforgeryHeader);
        configureServices?.Invoke(builder.Services);
        builder.Services.AddWebDemo();

        var app = builder.Build();
        app.UseRouting();
        app.UseAuthentication();
        app.UseAuthorization();
        app.UseAntiforgery();
        app.MapCellBridge();
        app.MapWebDemo();
        configureEndpoints?.Invoke(app);
        app.MapGet("/test-sign-in/{subject}", async (HttpContext context, string subject, bool canCreate, string? displayName,
            long? expiresAtUnixSeconds) =>
        {
            var claims = new List<Claim> { new(CellBridgeActor.SubjectClaim, subject), new(ClaimTypes.Name, subject) };
            if (canCreate) claims.Add(new(CellBridgeActor.CreateClaim, "true"));
            if (displayName is not null) claims.Add(new(CellBridgeActor.DisplayNameClaim, displayName));
            if (expiresAtUnixSeconds is { } expiry) claims.Add(new("exp", expiry.ToString(CultureInfo.InvariantCulture)));
            await context.SignInAsync("test-cookie", new ClaimsPrincipal(new ClaimsIdentity(claims, "test-cookie")));
            return Results.Ok();
        });
        await app.StartAsync();
        return new(app);
    }

    public HttpClient CreateClient() =>
        new(new CookieHandler(app.GetTestServer().CreateHandler())) { BaseAddress = new("https://localhost") };

    public async Task<HttpClient> SignInAsync(string subject, bool canCreate = true, string? displayName = null,
        DateTimeOffset? expiresAt = null)
    {
        var client = CreateClient();
        var path = $"/test-sign-in/{subject}?canCreate={canCreate}";
        if (displayName is not null) path += $"&displayName={Uri.EscapeDataString(displayName)}";
        if (expiresAt is { } expiry)
            path += $"&expiresAtUnixSeconds={expiry.ToUnixTimeSeconds().ToString(CultureInfo.InvariantCulture)}";
        using var response = await client.GetAsync(path);
        response.EnsureSuccessStatusCode();
        return client;
    }

    public static async Task<(Guid Id, string Download)> CreateDocumentAsync(HttpClient client, string name, string type)
    {
        var token = await ReadLibraryCsrfTokenAsync(client);
        using var request = new HttpRequestMessage(HttpMethod.Post, "/api/documents")
        {
            Content = JsonContent.Create(new { name, type }),
        };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, token);
        using var created = await client.SendAsync(request);
        Assert.Equal(HttpStatusCode.Created, created.StatusCode);
        var location = created.Headers.Location?.OriginalString;
        Assert.Equal($"/shared/{Uri.EscapeDataString(name)}", location);
        var document = Assert.Single((await client.GetFromJsonAsync<DocumentListing[]>("/api/documents"))!);
        Assert.Equal(name, document.Name);
        Assert.NotEqual(Guid.Empty, document.ResourceId);
        return (document.ResourceId, $"{location}?download=true");
    }

    public static async Task<string> ReadLibraryCsrfTokenAsync(HttpClient client)
    {
        var library = await client.GetStringAsync("/library");
        var token = WebUtility.HtmlDecode(Regex.Match(library,
            "name=\"__RequestVerificationToken\"[^>]*value=\"([^\"]+)\"").Groups[1].Value);
        Assert.False(string.IsNullOrWhiteSpace(token));
        return token;
    }

    public ValueTask DisposeAsync() => app.DisposeAsync();

    private sealed class CookieHandler(HttpMessageHandler inner) : DelegatingHandler(inner)
    {
        private readonly CookieContainer cookies = new();

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var cookie = cookies.GetCookieHeader(request.RequestUri!);
            if (cookie.Length > 0) request.Headers.TryAddWithoutValidation("Cookie", cookie);
            var response = await base.SendAsync(request, cancellationToken);
            if (response.Headers.TryGetValues("Set-Cookie", out var values))
                foreach (var value in values) cookies.SetCookies(request.RequestUri!, value);
            return response;
        }
    }
}
