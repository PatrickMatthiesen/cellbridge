using System.Security.Claims;
using CellBridge.AspNetCore;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.Mcp.AspNetCore;

internal static class McpTransportAuthorization
{
    internal static async Task ValidateConfigurationAsync(IServiceProvider services, CellBridgeMcpOptions options)
    {
        var schemes = services.GetRequiredService<IAuthenticationSchemeProvider>();
        if (await schemes.GetSchemeAsync(options.BearerScheme) is null)
            throw new InvalidOperationException($"The MCP bearer scheme '{options.BearerScheme}' is not registered.");
        if (options.AuthorizationPolicy is { } name)
            await GetPolicyAsync(services.GetRequiredService<IAuthorizationPolicyProvider>(), name, options.BearerScheme);
    }

    private static async Task<AuthorizationPolicy> GetPolicyAsync(IAuthorizationPolicyProvider provider,
        string name, string bearerScheme)
    {
        var policy = await provider.GetPolicyAsync(name)
            ?? throw new InvalidOperationException($"The MCP authorization policy '{name}' is not registered.");
        if (policy.AuthenticationSchemes.Any(scheme => scheme != bearerScheme))
            throw new InvalidOperationException($"The MCP authorization policy '{name}' must use the selected bearer scheme '{bearerScheme}'.");
        return policy;
    }

    public static async ValueTask<object?> InvokeAsync(EndpointFilterInvocationContext invocation,
        EndpointFilterDelegate next)
    {
        var context = invocation.HttpContext;
        var request = context.Request;
        var expectedOrigin = McpProtectedResource.GetOrigin(context);
        if (!McpProtectedResource.IsAllowedOrigin(context, expectedOrigin))
            return Results.StatusCode(StatusCodes.Status403Forbidden);
        if (expectedOrigin is null) return Results.BadRequest();

        var result = await context.AuthenticateAsync(McpBearerAuthentication.SchemeName);
        if (!result.Succeeded || result.Principal is not { } principal)
            return Results.Challenge(authenticationSchemes: [McpBearerAuthentication.SchemeName]);

        // Use the selected bearer principal even when the application has other authentication schemes.
        context.User = principal;
        if (CellBridgeActor.FromPrincipal(principal) is not { } caller)
            return Results.StatusCode(StatusCodes.Status403Forbidden);

        var policyProvider = context.RequestServices.GetRequiredService<IAuthorizationPolicyProvider>();
        var authorizationService = context.RequestServices.GetRequiredService<IAuthorizationService>();
        var defaultPolicy = await policyProvider.GetDefaultPolicyAsync();
        var defaultAuthorization = await authorizationService.AuthorizeAsync(principal, context, defaultPolicy.Requirements);
        if (!defaultAuthorization.Succeeded)
            return Results.Forbid(authenticationSchemes: [McpBearerAuthentication.SchemeName]);

        var options = context.RequestServices.GetRequiredService<CellBridgeMcpOptions>();
        if (options.AuthorizationPolicy is { } policyName)
        {
            var policy = await GetPolicyAsync(policyProvider, policyName, options.BearerScheme);
            var authorization = await authorizationService.AuthorizeAsync(principal, context, policy.Requirements);
            if (!authorization.Succeeded)
                return Results.Forbid(authenticationSchemes: [McpBearerAuthentication.SchemeName]);
        }

        var sessions = context.RequestServices.GetRequiredService<McpTransportSessions>();
        McpTransportSessions.PendingSession? reservation = null;
        string? sessionId = null;
        if (request.Headers.TryGetValue(McpTransportSessions.Header, out var ids))
        {
            if (ids.Count != 1 || string.IsNullOrEmpty(ids[0]))
                return Results.BadRequest();

            sessionId = ids[0];
            if (!sessions.IsOwnedBy(sessionId!, caller.Identity.Subject))
                return Results.NotFound();
        }
        else
        {
            if (!HttpMethods.IsPost(request.Method)) return Results.BadRequest();
            reservation = sessions.Reserve(caller.Identity.Subject);
            if (reservation is null) return Results.StatusCode(StatusCodes.Status429TooManyRequests);
            context.Features.Set(reservation);
        }

        using (reservation)
        {
            var expiration = McpBearerAuthentication.GetExpiration(result);
            context.Features.Set(new McpRequestAuthentication(caller.Identity.Subject, expiration, sessionId));
            var previousCancellation = context.RequestAborted;
            var timeProvider = context.RequestServices.GetRequiredService<TimeProvider>();
            var remaining = expiration - timeProvider.GetUtcNow();
            if (remaining <= TimeSpan.Zero)
                return Results.Challenge(authenticationSchemes: [McpBearerAuthentication.SchemeName]);
            // Timer delays use a 32-bit millisecond interval. Longer-lived credentials
            // are checked at admission on each request.
            if (remaining is null || remaining.Value.TotalMilliseconds > uint.MaxValue - 1)
                return await InvokeTransportAsync();

            using var expirationTimer = new CancellationTokenSource(remaining.Value, timeProvider);
            using var cancellation = CancellationTokenSource.CreateLinkedTokenSource(previousCancellation, expirationTimer.Token);
            context.RequestAborted = cancellation.Token;
            try
            {
                return await InvokeTransportAsync();
            }
            catch (OperationCanceledException) when (expirationTimer.IsCancellationRequested && !previousCancellation.IsCancellationRequested)
            {
                if (!context.Response.HasStarted)
                    return Results.Challenge(authenticationSchemes: [McpBearerAuthentication.SchemeName]);
                return Results.Empty;
            }
            finally
            {
                context.RequestAborted = previousCancellation;
            }
        }

        async ValueTask<object?> InvokeTransportAsync()
        {
            // Let the SDK validate any existing identifier, including an empty one.
            if (principal.Identities.Any(identity => identity.IsAuthenticated &&
                (identity.FindFirst(ClaimTypes.NameIdentifier) is not null ||
                 identity.FindFirst("sub") is not null || identity.FindFirst(ClaimTypes.Upn) is not null)))
                return await next(invocation);

            // Use the same identity and subject claim lookup as CellBridgeActor.FromPrincipal.
            var subjectIdentity = principal.Identities.FirstOrDefault(identity => identity.IsAuthenticated &&
                identity.HasClaim(claim => claim.Type == CellBridgeActor.SubjectClaim));
            if (subjectIdentity?.FindFirst(CellBridgeActor.SubjectClaim) is not { } subject ||
                subject.Value != caller.Identity.Subject)
                return await next(invocation);

            var sdkIdentity = subjectIdentity.Clone();
            sdkIdentity.AddClaim(new Claim(ClaimTypes.NameIdentifier, subject.Value, subject.ValueType,
                subject.Issuer, subject.OriginalIssuer));
            var previousUser = context.User;
            context.User = new ClaimsPrincipal(principal.Identities.Select(identity =>
                ReferenceEquals(identity, subjectIdentity) ? sdkIdentity : identity));
            try
            {
                return await next(invocation);
            }
            finally
            {
                context.User = previousUser;
            }
        }
    }
}
