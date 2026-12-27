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
    internal const string DraftKeySuffix = "/draft-key";
    private static readonly TimeSpan DraftLifetime = TimeSpan.FromHours(24);

    private static void MapDraftKeys(RouteGroupBuilder routes, string pattern, DocumentFormat format) =>
        routes.MapPost(pattern + DraftKeySuffix, (Guid id, HttpContext context, CellBridgeDocumentService documents,
            IAntiforgery antiforgery, IDataProtectionProvider protection) => RunAsync(context, id, format, actor =>
            DraftKeyAsync(context, id, documents, antiforgery, protection, actor, format.Kind,
                head => CheckDocument(head, format), head => Version(head.Package))));

    internal static async Task<IResult> DraftKeyAsync(HttpContext context, Guid id, CellBridgeDocumentService documents,
        IAntiforgery antiforgery, IDataProtectionProvider protection, CellBridgeActor actor, string kind,
        Func<DocumentHead, IResult?> checkDocument, Func<DocumentHead, string> currentVersion)
    {
        var (command, error) = await ReadJsonCommandAsync<DraftKeyRequest>(context, antiforgery, 2048,
            () => Error(StatusCodes.Status413PayloadTooLarge, $"The {kind} change request exceeds 2 KiB."),
            SaveJson, "Send a draft key request as JSON.");
        if (error is not null) return error;
        if (command?.Scope is not { Length: 43 } || command.Envelope is { Length: > 1024 or 0 })
            return Error(StatusCodes.Status400BadRequest, "Send a valid draft key request.");

        var ct = context.RequestAborted;
        var head = await documents.GetDocumentMetadataAsync(id, actor, ct);
        const DocumentAccess edit = DocumentAccess.Read | DocumentAccess.Write;
        var scoped = actor with
        {
            AccessLimit = new(id, actor.AccessLimit?.Access ?? edit) { LifecycleGeneration = head.LifecycleGeneration },
        };
        await RequireAccessAsync(documents, scoped, head, edit, ct);
        if (checkDocument(head) is { } invalid) return invalid;

        var request = context.Request;
        var path = DraftPath(request);
        var scope = DraftScope(request, actor, head.Package, path[..^DraftKeySuffix.Length]);
        if (scope != command.Scope)
            return Error(StatusCodes.Status409Conflict, $"The {kind} changed. Reload it before saving.");
        var protector = protection.CreateProtector("CellBridge.BrowserDraft.Key.v1", actor.Identity.Subject, scope)
            .ToTimeLimitedDataProtector();
        var version = currentVersion(head);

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
    }

    internal static string DraftScope(HttpRequest request, CellBridgeActor actor, DocumentPackage package) =>
        DraftScope(request, actor, package, DraftPath(request));

    private static string DraftPath(HttpRequest request) =>
        request.PathBase.Add(request.Path).ToUriComponent().TrimEnd('/');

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
