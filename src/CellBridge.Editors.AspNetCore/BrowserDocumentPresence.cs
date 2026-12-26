using System.Net;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Antiforgery;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserDocumentEndpoints
{
    private const int PresenceMessageBytes = 512;
    private static readonly JsonSerializerOptions PresenceJson = new(JsonSerializerOptions.Web)
    {
        AllowDuplicateProperties = false,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        MaxDepth = 8,
        PropertyNameCaseInsensitive = false,
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,
    };

    private static void MapPresence(IEndpointRouteBuilder routes, string pattern, DocumentFormat format, Guid mount)
    {
        format = format with { MaxRequestBytes = PresenceMessageBytes, RequestLimit = "512 bytes" };
        routes.MapPost(pattern + "/presence", (Guid id, HttpContext context, CellBridgeDocumentService documents,
            IAntiforgery antiforgery, BrowserPresenceRegistry presence) => RunAsync(context, id, format,
                actor => PresenceAsync(context, id, actor, documents, antiforgery, presence, format, mount)));

        var branch = routes.CreateApplicationBuilder();
        branch.UseWebSockets();
        branch.Run(context => PresenceLiveAsync(context, format, mount));
        routes.MapMethods(pattern + "/presence/live", ["GET", "CONNECT"], branch.Build());
    }

    private static async Task<IResult> PresenceAsync(HttpContext context, Guid id, CellBridgeActor actor,
        CellBridgeDocumentService documents, IAntiforgery antiforgery, BrowserPresenceRegistry presence, DocumentFormat format,
        Guid mapping)
    {
        var request = context.Request;
        var ct = context.RequestAborted;
        var (command, requestError) = await ReadJsonCommandAsync<PresenceRequest>(context, antiforgery, format,
            PresenceJson, "Send browser presence as JSON.");
        if (requestError is not null) return requestError;
        if (command is null || !ValidPresenceScope(command.PresenceScope))
            return Error(StatusCodes.Status400BadRequest, "Send a presence scope and, optionally, a tab identifier.");

        var location = BrowserPresenceLocation.Read(command.Location, format.Extension);
        if (command.Version is not null && !ValidPresenceVersion(command.Version) ||
            location is not null && command.Version is null)
            return Error(StatusCodes.Status400BadRequest, "Send an editor version with the presence location.");

        var mount = BrowserPresenceRegistry.Mount(request, mapping, trailingSegments: 4);
        var (subject, authExpiry) = BrowserCoauthor.GetRequestIdentity(context, actor);
        if (authExpiry <= presence.UtcNow) throw new UnauthorizedAccessException();

        DocumentHead head;
        DocumentAccess access;
        Func<CellBridgeActor, DocumentAccess>? snapshotAccess;
        try
        {
            (head, snapshotAccess) = await documents.ReadBrowserPresenceAsync(id, actor, ct);
            actor = FencePresenceActor(actor, head);
            access = snapshotAccess is null
                ? await RequireAccessAsync(documents, actor, head, DocumentAccess.Read, ct)
                : snapshotAccess(actor);
            if (!access.HasFlag(DocumentAccess.Read)) throw new UnauthorizedAccessException();
        }
        catch (Exception exception) when (PresenceAccessDenied(exception))
        {
            presence.RemoveActor(mount, id, subject);
            throw;
        }

        if (CheckFormat(head, format) is { } wrongFormat) return wrongFormat;
        var room = new BrowserPresenceRegistry.Room(mount, id, head.LifecycleGeneration);
        if (!StringComparer.Ordinal.Equals(command.PresenceScope, presence.Scope(room, subject)))
            return Error(StatusCodes.Status409Conflict, $"The {format.Kind} presence scope changed. Reopen it to continue.");

        var version = Version(head.Package);
        var position = location is null ? null : new BrowserPresenceRegistry.Position(command.Version!, location);
        var registered = presence.Update(room, actor, command.TabId, command.Leave, authExpiry,
            command.Location.ValueKind != JsonValueKind.Undefined, position, version);
        var collaborators = await ReadCollaboratorsAsync(documents, head, presence, room, subject, version, snapshotAccess, ct);
        if (authExpiry <= presence.UtcNow) throw new UnauthorizedAccessException();
        return Results.Json(new
        {
            version,
            canWrite = access.HasFlag(DocumentAccess.Write),
            collaborators,
            live = registered && presence.IsRegistered(room, new(subject, command.TabId)),
        }, PresenceJson);
    }

    private static async Task<BrowserPresenceRegistry.Collaborator[]> ReadCollaboratorsAsync(
        CellBridgeDocumentService documents, DocumentHead head, BrowserPresenceRegistry presence,
        BrowserPresenceRegistry.Room room, string subject, string version, Func<CellBridgeActor, DocumentAccess>? snapshotAccess,
        CancellationToken ct)
    {
        var peers = presence.Peers(room, subject);
        if (peers.Length == 0) return [];

        var allowed = new HashSet<BrowserPresenceRegistry.Participant>(ReferenceEqualityComparer.Instance);
        if (snapshotAccess is not null)
        {
            foreach (var peer in peers)
            {
                if (!snapshotAccess(peer.Actor).HasFlag(DocumentAccess.Read)) break;
                allowed.Add(peer);
            }
            if (allowed.Count == peers.Length) return presence.Collaborators(room, allowed, version);

            // A peer may have joined after the sender's head was read. Check all peers
            // against one head read after collecting them before removing any tabs.
            allowed.Clear();
        }

        var sharedAccess = await documents.PrepareSharedAccessRecheckAsync(head, ct);
        foreach (var peer in peers)
        {
            var peerAccess = sharedAccess is null
                ? await documents.GetAccessAsync(peer.Actor, head, ct)
                : sharedAccess(peer.Actor);
            if (peerAccess.HasFlag(DocumentAccess.Read)) allowed.Add(peer);
            else presence.Remove(room, peer);
        }

        return presence.Collaborators(room, allowed, version);
    }

    private static CellBridgeActor FencePresenceActor(CellBridgeActor actor, DocumentHead head) => actor with
    {
        AccessLimit = new(head.ResourceId, DocumentAccess.Read | DocumentAccess.Write)
            { LifecycleGeneration = head.LifecycleGeneration },
    };

    private static bool PresenceAccessDenied(Exception exception) => exception is UnauthorizedAccessException or
        KeyNotFoundException or HttpRequestException { StatusCode: HttpStatusCode.Forbidden or HttpStatusCode.NotFound };

    private static bool ValidPresenceScope(string? scope) =>
        scope is { Length: > 0 and <= 128 } && !string.IsNullOrWhiteSpace(scope);

    private static bool ValidPresenceVersion(string? version) =>
        version is { Length: > 0 and <= 128 } && !string.IsNullOrWhiteSpace(version);

    private sealed record PresenceRequest(string? PresenceScope, Guid? TabId, bool Leave, string? Version, JsonElement Location);
}
