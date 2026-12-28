using System.Text.Encodings.Web;
using CellBridge.AspNetCore;
using Microsoft.AspNetCore.Antiforgery;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Http.Features;
using Microsoft.AspNetCore.Http.Timeouts;
using Microsoft.AspNetCore.Identity;
using Microsoft.AspNetCore.RateLimiting;
using Microsoft.AspNetCore.Routing;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Options;

namespace CellBridge.Authentication;

public static class AuthenticationEndpoints
{
    /// <summary>Maps the sample sign-in endpoints, optionally replacing only the login page HTML.</summary>
    public static IEndpointRouteBuilder MapCellBridgeAuthentication(this IEndpointRouteBuilder app,
        Func<LoginPageContext, string>? renderLoginPage = null)
    {
        var settings = app.ServiceProvider.GetRequiredService<IOptions<AuthenticationPageOptions>>().Value;
        app.MapGet("/auth/login", (HttpContext context, IAntiforgery antiforgery, IOptions<AuthenticationPageOptions> options) =>
        {
            context.Response.Headers.CacheControl = "no-store";
            var returnUrl = LocalReturnUrl(context.Request.Query["returnUrl"]);
            if (!settings.EnablePasswordLogin)
                return Results.LocalRedirect(context.Request.PathBase + "/auth/entra?returnUrl=" + Uri.EscapeDataString(returnUrl));
            var tokens = antiforgery.GetAndStoreTokens(context);
            var page = new LoginPageContext(options.Value.ApplicationName, tokens, returnUrl,
                context.Request.Query.ContainsKey("failed"));
            var html = renderLoginPage is not null
                ? renderLoginPage(page)
                : LoginPage.Render(page, options.Value.EntraLoginEnabled);
            return Results.Content(html, "text/html");
        }).AllowAnonymous();
        if (settings.EntraLoginEnabled)
        {
            app.MapGet("/auth/entra/status", async (HttpContext context, ICellBridgeEntraAudienceProvider audience) =>
            {
                context.Response.Headers.CacheControl = "no-store";
                try
                {
                    var snapshot = await audience.GetAsync(context.RequestAborted);
                    return Results.Json(new
                    {
                        available = true,
                        supportedAccountTypes = snapshot.Audience.ToString(),
                        lastRefreshedUtc = snapshot.RetrievedAt,
                    });
                }
                catch (EntraAudienceUnavailableException error)
                {
                    return Results.Json(new { available = false, error = error.ErrorCode },
                        statusCode: StatusCodes.Status503ServiceUnavailable);
                }
            }).AllowAnonymous();
            app.MapGet("/auth/entra", (HttpContext context) =>
            {
                context.Response.Headers.CacheControl = "no-store";
                var properties = new AuthenticationProperties
                {
                    RedirectUri = LocalReturnUrl(context.Request.Query["returnUrl"]),
                };
                return Results.Challenge(properties, [BrowserEntraAuthentication.OidcScheme]);
            }).AllowAnonymous();
        }
        if (settings.EnablePasswordLogin)
            app.MapPost("/auth/login", PasswordLoginAsync).AllowAnonymous()
                .RequireRateLimiting(AuthenticationServices.LoginRateLimitPolicy)
                .WithRequestTimeout(TimeSpan.FromSeconds(30));
        app.MapGet("/auth/complete", (HttpContext context, IOptions<AuthenticationPageOptions> options) =>
        {
            context.Response.Headers.CacheControl = "no-store";
            return context.User.Identity?.IsAuthenticated == true
                ? Results.Content($"<!doctype html><title>Signed in</title><p>Signed in to {HtmlEncoder.Default.Encode(options.Value.ApplicationName)}.</p><a href=\"/library\">Open the library</a>", "text/html")
                : Results.Unauthorized();
        }).AllowAnonymous();
        app.MapPost("/auth/logout", async (HttpContext context, IAntiforgery antiforgery, SignInManager<CellBridgeUser> signIn) =>
        {
            try { await antiforgery.ValidateRequestAsync(context); }
            catch (AntiforgeryValidationException) { return Results.BadRequest(); }
            await signIn.SignOutAsync();
            if (!settings.EnablePasswordLogin)
            {
                context.Response.Headers.CacheControl = "no-store";
                var href = HtmlEncoder.Default.Encode(context.Request.PathBase + "/auth/login?returnUrl=%2Flibrary");
                return Results.Content($"<!doctype html><title>Signed out</title><p>Signed out of CellBridge.</p><a href=\"{href}\">Sign in again</a>", "text/html");
            }
            return Results.LocalRedirect("/auth/login?returnUrl=%2Flibrary");
        }).RequireAuthorization();
        return app;
    }

    private static async Task<IResult> PasswordLoginAsync(HttpContext context, IAntiforgery antiforgery,
        SignInManager<CellBridgeUser> signIn)
    {
        context.Response.Headers.CacheControl = "no-store";
        if (!context.Request.HasFormContentType ||
            context.Request.ContentType?.StartsWith("application/x-www-form-urlencoded",
                StringComparison.OrdinalIgnoreCase) is not true ||
            context.Request.ContentLength > 16 * 1024)
            return Results.BadRequest();
        IFormCollection form;
        try
        {
            form = await context.Request.ReadFormAsync(new FormOptions
            {
                ValueCountLimit = 16,
                KeyLengthLimit = 256,
                ValueLengthLimit = 4096,
            }, context.RequestAborted);
            await antiforgery.ValidateRequestAsync(context);
        }
        catch (AntiforgeryValidationException) { return Results.BadRequest(); }
        catch (InvalidDataException) { return Results.BadRequest(); }
        var returnUrl = LocalReturnUrl(form["returnUrl"]);
        var login = form["login"].ToString();
        var password = form["password"].ToString();
        if (login.Length > 256 || password.Length > 1024) return Results.BadRequest();
        var result = await signIn.PasswordSignInAsync(login, password, isPersistent: false, lockoutOnFailure: true);
        return result.Succeeded ? Results.LocalRedirect(returnUrl)
            : Results.LocalRedirect("/auth/login?failed=1&returnUrl=" + Uri.EscapeDataString(returnUrl));
    }

    public static string LocalReturnUrl(string? value) => !string.IsNullOrWhiteSpace(value) &&
        value.StartsWith('/') && !value.StartsWith("//") && !value.Contains('\\') &&
        !value.Any(char.IsControl) ? value : "/auth/complete";
}
