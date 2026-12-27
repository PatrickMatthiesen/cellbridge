using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Antiforgery;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.WebUtilities;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserDocumentEndpoints
{
    private const string DraftKeySuffix = "/draft-key";
    private static readonly TimeSpan DraftLifetime = TimeSpan.FromHours(24);

    private static void MapDraftKeys(RouteGroupBuilder routes, string pattern, DocumentFormat format)
    {
        var requestFormat = format with { MaxRequestBytes = 2048, RequestLimit = "2 KiB" };
        routes.MapPost(pattern + DraftKeySuffix, (Guid id, HttpContext context, CellBridgeDocumentService documents,
            IAntiforgery antiforgery, IDataProtectionProvider protection) => RunAsync(context, id, requestFormat, async actor =>
        {
            var (command, error) = await ReadJsonCommandAsync<DraftKeyRequest>(context, antiforgery, requestFormat,
                SaveJson, "Send a draft key request as JSON.");
            if (error is not null) return error;
            if (command?.Scope is not { Length: 43 } || command.Envelope is { Length: > 1024 or 0 })
                return Error(StatusCodes.Status400BadRequest, "Send a valid draft key request.");

            var ct = context.RequestAborted;
            var head = await documents.GetDocumentMetadataAsync(id, actor, ct);
            await RequireAccessAsync(documents, actor, head, DocumentAccess.Read | DocumentAccess.Write, ct);
            if (CheckDocument(head, format) is { } invalid) return invalid;

            var request = context.Request;
            var path = request.PathBase.Add(request.Path).ToUriComponent().TrimEnd('/');
            var scope = DraftScope(request, actor, head.Package, path[..^DraftKeySuffix.Length]);
            if (scope != command.Scope) return Stale(format);
            var protector = protection.CreateProtector("CellBridge.BrowserDraft.Key.v1", actor.Identity.Subject, scope)
                .ToTimeLimitedDataProtector();
            var version = Version(head.Package);

            if (command.Envelope is null)
            {
                var expires = DateTimeOffset.UtcNow + DraftLifetime;
                var key = WebEncoders.Base64UrlEncode(RandomNumberGenerator.GetBytes(32));
                return Results.Json(new { key, envelope = protector.Protect(key, expires), version,
                    expiresAt = expires.ToUnixTimeMilliseconds() }, JsonSerializerOptions.Web);
            }

            try
            {
                var key = protector.Unprotect(command.Envelope, out var expires);
                return Results.Json(new { key, version, expiresAt = expires.ToUnixTimeMilliseconds() }, JsonSerializerOptions.Web);
            }
            catch (Exception exception) when (exception is CryptographicException or FormatException)
            {
                return Error(StatusCodes.Status410Gone, "The draft key expired or is no longer available.");
            }
        }));
    }

    private static string DraftScope(HttpRequest request, CellBridgeActor actor, DocumentPackage package, string path) =>
        WebEncoders.Base64UrlEncode(SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(new
        {
            actor.Identity.Subject,
            Authority = $"{request.Scheme}://{request.Host.Value?.ToLowerInvariant()}",
            Path = path,
            package.ResourceId,
            package.LifecycleGeneration,
        })));

    [JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
    private sealed record DraftKeyRequest(string? Scope, string? Envelope);
}
