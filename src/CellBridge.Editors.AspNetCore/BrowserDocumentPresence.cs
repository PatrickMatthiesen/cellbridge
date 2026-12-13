using System.Net;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Antiforgery;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserDocumentEndpoints
{
    private static readonly JsonSerializerOptions PresenceJson = new(JsonSerializerOptions.Web)
    {
        AllowDuplicateProperties = false,
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,
    };

    private static void MapPresence(RouteGroupBuilder routes, string pattern, DocumentFormat format, Guid mount)
    {
        format = format with { MaxRequestBytes = 512, RequestLimit = "512 bytes" };
        routes.MapPost(pattern + "/presence", (Guid id, HttpContext context, CellBridgeDocumentService documents,
            IAntiforgery antiforgery, BrowserPresenceRegistry presence) => RunAsync(context, id, format,
                actor => PresenceAsync(context, id, actor, documents, antiforgery, presence, format, mount)));
    }

    private static async Task<IResult> PresenceAsync(HttpContext context, Guid id, CellBridgeActor actor,
        CellBridgeDocumentService documents, IAntiforgery antiforgery, BrowserPresenceRegistry presence, DocumentFormat format,
        Guid mapping)
    {
        var request = context.Request;
        var ct = context.RequestAborted;
        if (!request.HasJsonContentType())
            return Error(StatusCodes.Status415UnsupportedMediaType, "Send browser presence as JSON.");
        if (request.ContentLength > format.MaxRequestBytes) return RequestTooLarge(format);
        await ValidateAntiforgeryAsync(context, antiforgery);

        var (command, requestError) = await ReadCommandAsync<PresenceRequest>(request, format, PresenceJson, ct);
        if (requestError is not null) return requestError;
        if (command?.PresenceScope is not { Length: > 0 and <= 128 } scope || string.IsNullOrWhiteSpace(scope))
            return Error(StatusCodes.Status400BadRequest, "Send a presence scope and, optionally, a tab identifier.");

        var mount = BrowserPresenceRegistry.Mount(request, mapping, trailingSegments: 4);
        var (subject, authExpiry) = BrowserCoauthor.GetRequestIdentity(context, actor);
        if (authExpiry <= presence.UtcNow) throw new UnauthorizedAccessException();

        DocumentHead head;
        DocumentAccess access;
        try
        {
            head = await documents.GetDocumentMetadataAsync(id, actor, ct);
            // Keep the access recheck tied to the generation selected by the metadata read.
            actor = actor with
            {
                AccessLimit = new(id, DocumentAccess.Read | DocumentAccess.Write)
                    { LifecycleGeneration = head.LifecycleGeneration },
            };
            access = await documents.GetAccessAsync(actor, head, ct);
            if (!access.HasFlag(DocumentAccess.Read)) throw new UnauthorizedAccessException();
        }
        catch (Exception exception) when (exception is UnauthorizedAccessException or KeyNotFoundException or
            HttpRequestException { StatusCode: HttpStatusCode.Forbidden })
        {
            presence.RemoveActor(mount, id, subject);
            throw;
        }

        if (CheckFormat(head, format) is { } wrongFormat) return wrongFormat;
        var room = new BrowserPresenceRegistry.Room(mount, id, head.LifecycleGeneration);
        if (!StringComparer.Ordinal.Equals(scope, presence.Scope(room, subject)))
            return Error(StatusCodes.Status409Conflict, $"The {format.Kind} presence scope changed. Reopen it to continue.");

        var peers = presence.Update(room, actor, command.TabId, command.Leave, authExpiry);
        var collaborators = new List<(string Name, DateTimeOffset ExpiresAt)>();
        foreach (var tabs in peers.GroupBy(peer => peer.Tab.Subject))
        {
            foreach (var peer in tabs.OrderByDescending(peer => peer.ExpiresAt))
            {
                if (peer.ExpiresAt <= presence.UtcNow) continue;
                if (!(await documents.GetAccessAsync(peer.Actor, head, ct)).HasFlag(DocumentAccess.Read))
                {
                    presence.Remove(room, peer);
                    continue;
                }

                var name = peer.Actor.Identity.DisplayName?.Trim();
                if (string.IsNullOrEmpty(name) || StringComparer.Ordinal.Equals(name, tabs.Key.Trim())) continue;
                collaborators.Add((name.Length <= 160 ? name : name[..160], peer.ExpiresAt));
                break;
            }
        }

        var now = presence.UtcNow;
        if (authExpiry <= now) throw new UnauthorizedAccessException();
        return Results.Json(new
        {
            version = Version(head.Package),
            canWrite = access.HasFlag(DocumentAccess.Write),
            collaborators = collaborators.Where(peer => peer.ExpiresAt > now).OrderBy(peer => peer.Name, StringComparer.Ordinal)
                .Select(peer => new { name = peer.Name }).ToArray(),
        }, JsonSerializerOptions.Web);
    }

    private sealed record PresenceRequest(string? PresenceScope, Guid? TabId, bool Leave);
}
