using System.Net;
using System.Net.Http.Json;
using System.Security.Claims;
using System.Text.RegularExpressions;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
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
    public CellBridgeDocumentService Service => app.Services.GetRequiredService<CellBridgeDocumentService>();

    public static async Task<BrowserEditorFixture> StartAsync()
    {
        var builder = WebApplication.CreateBuilder(new WebApplicationOptions
        {
            ApplicationName = typeof(WebDemoEndpoints).Assembly.FullName,
            EnvironmentName = "Development",
        });
        builder.WebHost.UseTestServer();
        builder.Logging.ClearProviders();
        var content = new InMemoryContentStore();
        builder.Services.AddCellBridge(new(new InMemoryDocumentRepository(content), content), requireDurability: false);
        builder.Services.AddSingleton(new AuthenticationOrigin("https://localhost"));
        builder.Services.AddAuthentication("test-cookie").AddCookie("test-cookie");
        builder.Services.AddAntiforgery(options => options.HeaderName = AuthenticationServices.AntiforgeryHeader);
        builder.Services.AddWebDemo();

        var app = builder.Build();
        app.UseRouting();
        app.UseAuthentication();
        app.UseAuthorization();
        app.UseAntiforgery();
        app.MapCellBridge();
        app.MapWebDemo();
        app.MapGet("/test-sign-in/{subject}", async (HttpContext context, string subject, bool canCreate) =>
        {
            var claims = new List<Claim> { new(CellBridgeActor.SubjectClaim, subject), new(ClaimTypes.Name, subject) };
            if (canCreate) claims.Add(new(CellBridgeActor.CreateClaim, "true"));
            await context.SignInAsync("test-cookie", new ClaimsPrincipal(new ClaimsIdentity(claims, "test-cookie")));
            return Results.Ok();
        });
        await app.StartAsync();
        return new(app);
    }

    public HttpClient CreateClient() =>
        new(new CookieHandler(app.GetTestServer().CreateHandler())) { BaseAddress = new("https://localhost") };

    public async Task<HttpClient> SignInAsync(string subject, bool canCreate = true)
    {
        var client = CreateClient();
        using var response = await client.GetAsync($"/test-sign-in/{subject}?canCreate={canCreate}");
        response.EnsureSuccessStatusCode();
        return client;
    }

    public static async Task<(Guid Id, string Download)> CreateDocumentAsync(HttpClient client, string name, string type)
    {
        var library = await client.GetStringAsync("/library");
        var token = WebUtility.HtmlDecode(Regex.Match(library,
            "name=\"__RequestVerificationToken\"[^>]*value=\"([^\"]+)\"").Groups[1].Value);
        Assert.False(string.IsNullOrWhiteSpace(token));
        using var request = new HttpRequestMessage(HttpMethod.Post, "/api/documents")
        {
            Content = JsonContent.Create(new { name, type }),
        };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, token);
        using var created = await client.SendAsync(request);
        Assert.Equal(HttpStatusCode.Created, created.StatusCode);
        var location = created.Headers.Location?.OriginalString;
        Assert.Equal($"/shared/{name}", location);
        var document = Assert.Single((await client.GetFromJsonAsync<DocumentListing[]>("/api/documents"))!);
        Assert.Equal(name, document.Name);
        Assert.NotEqual(Guid.Empty, document.ResourceId);
        return (document.ResourceId, $"{location}?download=true");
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
