using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Routing;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.AspNetCore;

/// <summary>Maps the opt-in, authenticated document change feed.</summary>
public static class DocumentChangesEndpoint
{
    private const int MaximumCursorLength = 4096;
    private static readonly TimeSpan CursorLifetime = TimeSpan.FromHours(24);

    /// <summary>Maps GET /api/documents/{resourceId}/changes. Register ASP.NET Core Data Protection before building the host.</summary>
    /// <param name="endpoints">The application or route group that exposes the document feed.</param>
    /// <param name="audience">A stable identifier. Use distinct audiences for independent feeds sharing Data Protection keys.</param>
    public static IEndpointRouteBuilder MapCellBridgeDocumentChanges(this IEndpointRouteBuilder endpoints,
        string audience = "documents")
    {
        ArgumentNullException.ThrowIfNull(endpoints);
        ArgumentException.ThrowIfNullOrWhiteSpace(audience);
        endpoints.MapGet("/api/documents/{resourceId:guid}/changes", (Guid resourceId, HttpContext context,
            CellBridgeDocumentService service) => ReadAsync(resourceId, context, service, audience)).RequireAuthorization();
        return endpoints;
    }

    private static async Task<IResult> ReadAsync(Guid resourceId, HttpContext context,
        CellBridgeDocumentService service, string audience)
    {
        context.Response.Headers.CacheControl = "private, no-store";
        var actor = CellBridgeActor.FromPrincipal(context.User);
        if (actor is null) return Results.Unauthorized();

        var originalToken = context.RequestAborted;
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(originalToken);
        deadline.CancelAfter(context.RequestServices.GetRequiredService<CellBridgeOptions>().RequestTimeout);
        try
        {
            var admitted = await context.RequestServices.GetRequiredService<ProtocolRequestAdmission>()
                .AcquireAsync(actor.Identity.Subject, deadline.Token);
            using var lease = admitted.Lease;
            if (lease is null)
            {
                context.Response.Headers.RetryAfter = "1";
                return Results.StatusCode(admitted.RejectionStatus);
            }

            context.RequestAborted = deadline.Token;
            var query = context.Request.Query;
            if (query.Keys.Any(key => key is not ("limit" or "cursor"))) return Results.BadRequest();
            var limit = CellBridgeDocumentService.DefaultDocumentChangeLimit;
            if (query.TryGetValue("limit", out var limits) && (limits.Count != 1 ||
                !int.TryParse(limits[0], NumberStyles.None, CultureInfo.InvariantCulture, out limit) ||
                limit is < 1 or > CellBridgeDocumentService.MaximumDocumentChangeLimit))
                return Results.BadRequest();

            var protector = CreateCursorProtector(context.RequestServices.GetRequiredService<IDataProtectionProvider>(),
                audience, context.Request.PathBase.Value ?? "", actor.Identity.Subject, resourceId);
            DocumentChangeCheckpoint? checkpoint = null;
            if (query.TryGetValue("cursor", out var cursors))
            {
                if (cursors.Count != 1 || cursors[0] is not { Length: > 0 and <= MaximumCursorLength } cursor)
                    return Results.BadRequest();
                try { checkpoint = JsonSerializer.Deserialize<DocumentChangeCheckpoint>(protector.Unprotect(cursor)); }
                catch (CryptographicException) { return Results.BadRequest(); }
                catch (FormatException) { return Results.BadRequest(); }
                catch (JsonException) { return Results.BadRequest(); }
                if (checkpoint is null) return Results.BadRequest();
            }

            DocumentChangePage page;
            try { page = await service.ReadDocumentChangesAsync(resourceId, actor, checkpoint, limit, deadline.Token); }
            catch (ArgumentException error) when (error.ParamName == nameof(checkpoint)) { return Results.BadRequest(); }
            catch (KeyNotFoundException) { return Results.NotFound(); }
            catch (UnauthorizedAccessException) { return Results.NotFound(); }

            return Results.Json(new
            {
                changes = page.Changes.Select(change => new
                {
                    kind = change.Kind == DocumentChangeKind.Saved ? "saved" : "invalidated",
                    revision = change.Revision?.ToString(CultureInfo.InvariantCulture),
                    createdUtc = change.CreatedUtc,
                }),
                cursor = page.Checkpoint is { } next ? protector.Protect(JsonSerializer.Serialize(next), CursorLifetime) : null,
                hasMore = page.HasMore,
                resetRequired = page.ResetRequired,
            }, JsonSerializerOptions.Web);
        }
        catch (OperationCanceledException) when (deadline.IsCancellationRequested && !originalToken.IsCancellationRequested)
        {
            return Results.StatusCode(StatusCodes.Status408RequestTimeout);
        }
        finally
        {
            context.RequestAborted = originalToken;
        }
    }

    internal static ITimeLimitedDataProtector CreateCursorProtector(IDataProtectionProvider protection, string audience,
        string pathBase, string subject, Guid resourceId) =>
        protection.CreateProtector("CellBridge.DocumentChanges.v1", audience, pathBase, subject, resourceId.ToString("D"))
            .ToTimeLimitedDataProtector();
}
