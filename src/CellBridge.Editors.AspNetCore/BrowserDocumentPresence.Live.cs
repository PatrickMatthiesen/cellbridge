using System.Diagnostics;
using System.Net.WebSockets;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserDocumentEndpoints
{
    private static readonly TimeSpan PresenceHandshakeTimeout = TimeSpan.FromSeconds(5);
    private static readonly TimeSpan PresenceIoTimeout = TimeSpan.FromSeconds(5);
    private static readonly TimeSpan PresenceRecheckInterval = TimeSpan.FromSeconds(4);
    private static readonly byte[] PresenceHeartbeat = """{"heartbeat":true}"""u8.ToArray();
    private static readonly TimeSpan PresenceBroadcastInterval = TimeSpan.FromMilliseconds(200);
    private static readonly TimeSpan PresenceInputInterval = TimeSpan.FromMilliseconds(50);

    private static async Task PresenceLiveAsync(HttpContext context, DocumentFormat format, Guid mapping)
    {
        context.Response.Headers.CacheControl = "no-store";
        if (!context.WebSockets.IsWebSocketRequest || context.Request.QueryString.HasValue ||
            !Guid.TryParse(context.Request.RouteValues["id"]?.ToString(), out var id))
        {
            context.Response.StatusCode = StatusCodes.Status400BadRequest;
            return;
        }

        if (CellBridgeActor.FromPrincipal(context.User) is not { } actor || !SamePresenceOrigin(context.Request))
        {
            context.Response.StatusCode = StatusCodes.Status403Forbidden;
            return;
        }

        var presence = context.RequestServices.GetRequiredService<BrowserPresenceRegistry>();
        var documents = context.RequestServices.GetRequiredService<CellBridgeDocumentService>();
        var mount = BrowserPresenceRegistry.Mount(context.Request, mapping, trailingSegments: 5);
        var ct = context.RequestAborted;
        string subject;
        DateTimeOffset? authExpiry;
        try
        {
            (subject, authExpiry) = BrowserCoauthor.GetRequestIdentity(context, actor);
        }
        catch (Exception exception) when (PresenceAccessDenied(exception))
        {
            context.Response.StatusCode = StatusCodes.Status403Forbidden;
            return;
        }

        if (authExpiry <= presence.UtcNow)
        {
            context.Response.StatusCode = StatusCodes.Status403Forbidden;
            return;
        }

        if (!presence.TryBeginHandshake())
        {
            context.Response.StatusCode = StatusCodes.Status503ServiceUnavailable;
            return;
        }

        WebSocket? socket = null;
        BrowserPresenceRegistry.Connection? connection = null;
        try
        {
            using var deadline = CancellationTokenSource.CreateLinkedTokenSource(ct);
            deadline.CancelAfter(PresenceHandshakeTimeout);
            var head = await documents.GetDocumentMetadataAsync(id, actor, deadline.Token);
            if (CheckFormat(head, format) is not null)
            {
                context.Response.StatusCode = StatusCodes.Status415UnsupportedMediaType;
                return;
            }

            socket = await context.WebSockets.AcceptWebSocketAsync();
            var buffer = new byte[PresenceMessageBytes + 1];
            var handshake = await ReadPresenceMessageAsync<PresenceHandshake>(socket, buffer, deadline.Token);
            if (handshake is null || !ValidPresenceScope(handshake.PresenceScope) || handshake.TabId == Guid.Empty)
                return;

            var room = new BrowserPresenceRegistry.Room(mount, id, head.LifecycleGeneration);
            if (!StringComparer.Ordinal.Equals(handshake.PresenceScope, presence.Scope(room, subject)))
                return;

            actor = FencePresenceActor(actor, head);
            await RequireAccessAsync(documents, actor, head, DocumentAccess.Read, deadline.Token);
            if (authExpiry <= presence.UtcNow || deadline.IsCancellationRequested) return;
            connection = presence.Attach(room, new(subject, handshake.TabId), handshake.PresenceScope!);
        }
        catch (Exception exception) when (PresenceAccessDenied(exception))
        {
            if (!context.Response.HasStarted) context.Response.StatusCode = StatusCodes.Status403Forbidden;
        }
        catch (OperationCanceledException)
        {
            if (!context.Response.HasStarted) context.Response.StatusCode = StatusCodes.Status503ServiceUnavailable;
        }
        catch (Exception exception) when (exception is JsonException or WebSocketException)
        {
            // Refuse the subscription without disclosing the room or the registered tabs.
        }
        catch (Exception exception)
        {
            if (!context.Response.HasStarted) context.Response.StatusCode = StatusCodes.Status500InternalServerError;
            Logger(context).LogError(exception, "Browser presence handshake failed for {ResourceId}.", id);
        }
        finally
        {
            try
            {
                if (connection is null && socket is not null)
                {
                    using (socket)
                        await ClosePresenceSocketAsync(socket, WebSocketCloseStatus.PolicyViolation, ct);
                }
            }
            finally { presence.EndHandshake(); }
        }

        if (connection is null || socket is null) return;
        using (socket)
            await RunPresenceSocketAsync(context, socket, documents, presence, connection, actor, authExpiry, format);
    }

    private static bool SamePresenceOrigin(HttpRequest request)
    {
        var values = request.Headers.Origin;
        return values.Count == 1 && Uri.TryCreate(values[0], UriKind.Absolute, out var origin) &&
            origin.Scheme is "http" or "https" && origin.AbsolutePath == "/" && origin.UserInfo.Length == 0 &&
            origin.Query.Length == 0 && origin.Fragment.Length == 0 &&
            Uri.TryCreate($"{request.Scheme}://{request.Host}", UriKind.Absolute, out var target) &&
            StringComparer.OrdinalIgnoreCase.Equals(origin.Scheme, target.Scheme) &&
            StringComparer.OrdinalIgnoreCase.Equals(origin.Host, target.Host) && origin.Port == target.Port;
    }

    private static async Task RunPresenceSocketAsync(HttpContext context, WebSocket socket,
        CellBridgeDocumentService documents, BrowserPresenceRegistry presence, BrowserPresenceRegistry.Connection connection,
        CellBridgeActor actor, DateTimeOffset? authExpiry, DocumentFormat format)
    {
        using var receiving = CancellationTokenSource.CreateLinkedTokenSource(context.RequestAborted);
        using var publishing = CancellationTokenSource.CreateLinkedTokenSource(context.RequestAborted);
        var receive = ReceivePresenceAsync(socket, connection, format.Extension, receiving.Token);
        var publish = PublishPresenceAsync(socket, documents, presence, connection, actor, authExpiry, format, publishing.Token);
        var status = WebSocketCloseStatus.PolicyViolation;
        try
        {
            var completed = await Task.WhenAny(receive, publish, connection.Closed);
            if (completed == receive)
            {
                await receive;
                status = WebSocketCloseStatus.NormalClosure;
            }
            else if (completed == publish)
            {
                await publish;
            }
        }
        catch (Exception exception) when (PresenceAccessDenied(exception) ||
            exception is JsonException or OperationCanceledException or WebSocketException)
        {
            // Invalid input, a closed transport, or an expired or revoked subscription.
        }
        catch (Exception exception)
        {
            status = WebSocketCloseStatus.InternalServerError;
            Logger(context).LogError(exception, "Browser presence socket failed for {ResourceId}.", connection.Room.ResourceId);
        }
        finally
        {
            presence.Detach(connection);
            // CloseOutputAsync shares the socket's single send slot with the publisher.
            await publishing.CancelAsync();
            try { await publish; }
            catch (Exception) when (publish.IsFaulted || publish.IsCanceled) { }
            await ClosePresenceSocketAsync(socket, status, context.RequestAborted);
            await receiving.CancelAsync();
            try { await receive; }
            catch (Exception) when (receive.IsFaulted || receive.IsCanceled) { }
        }
    }

    private static async Task ReceivePresenceAsync(WebSocket socket, BrowserPresenceRegistry.Connection connection,
        string extension, CancellationToken ct)
    {
        var buffer = new byte[PresenceMessageBytes + 1];
        while (await ReadPresenceMessageAsync<PresenceCursorUpdate>(socket, buffer, ct) is { } command)
        {
            if (!ValidPresenceVersion(command.Version)) throw new JsonException("Invalid browser presence version.");
            var location = BrowserPresenceLocation.Read(command.Location, extension);
            connection.Receive(new(command.Version!, location));
            await Task.Delay(PresenceInputInterval, ct);
        }
    }

    private static async Task PublishPresenceAsync(WebSocket socket, CellBridgeDocumentService documents,
        BrowserPresenceRegistry presence, BrowserPresenceRegistry.Connection connection, CellBridgeActor actor,
        DateTimeOffset? authExpiry, DocumentFormat format, CancellationToken ct)
    {
        DocumentPackage? package = null;
        string version = "";
        bool previousWrite = false;
        BrowserPresenceRegistry.Collaborator[]? previous = null;
        var lastSent = Stopwatch.GetTimestamp();
        var heartbeatDue = false;
        while (authExpiry is not { } expiry || expiry > presence.UtcNow)
        {
            if (!presence.IsAttached(connection)) return;
            using (var deadline = CancellationTokenSource.CreateLinkedTokenSource(ct))
            {
                deadline.CancelAfter(PresenceIoTimeout);
                var token = deadline.Token;
                var (head, snapshotAccess) = await documents.ReadBrowserPresenceAsync(connection.Room.ResourceId, actor, token);
                if (head.LifecycleGeneration != connection.Room.Generation || CheckFormat(head, format) is not null)
                    return;

                var access = await PresenceAccessAsync(documents, actor, head, snapshotAccess, token);
                var canWrite = access.HasFlag(DocumentAccess.Write);
                // Keep only this connection's last immutable descriptor and authorized projection.
                var changed = package != head.Package;
                if (changed)
                {
                    package = head.Package;
                    version = Version(package);
                }
                if (authExpiry <= presence.UtcNow || !presence.IsAttached(connection)) return;
                if (connection.TakePosition() is { } position)
                    presence.UpdatePosition(connection, position, version);

                var collaborators = await ReadCollaboratorsAsync(documents, head, presence, connection.Room,
                    connection.Tab.Subject, version, snapshotAccess, token);
                if (authExpiry <= presence.UtcNow || !presence.IsAttached(connection)) return;
                if (changed || previousWrite != canWrite || previous is null || !collaborators.AsSpan().SequenceEqual(previous))
                {
                    var snapshot = JsonSerializer.SerializeToUtf8Bytes(new { version, canWrite, collaborators }, PresenceJson);
                    await socket.SendAsync(snapshot.AsMemory(), WebSocketMessageType.Text, true, token);
                    previous = collaborators;
                    previousWrite = canWrite;
                    lastSent = Stopwatch.GetTimestamp();
                }
                else if (heartbeatDue || Stopwatch.GetElapsedTime(lastSent) >= PresenceRecheckInterval)
                {
                    await socket.SendAsync(PresenceHeartbeat.AsMemory(), WebSocketMessageType.Text, true, token);
                    lastSent = Stopwatch.GetTimestamp();
                }
            }

            // A single pending signal and input slot per tab bound work when several peers move at once.
            await Task.Delay(PresenceBroadcastInterval, ct);
            // Incoming positions must not postpone a heartbeat indefinitely.
            heartbeatDue = false;
            var remaining = PresenceRecheckInterval - Stopwatch.GetElapsedTime(lastSent);
            if (remaining <= TimeSpan.Zero) continue;
            using var idle = CancellationTokenSource.CreateLinkedTokenSource(ct);
            idle.CancelAfter(remaining);
            try { await connection.WaitForChangeAsync(idle.Token); }
            catch (OperationCanceledException) when (!ct.IsCancellationRequested) { heartbeatDue = true; }
        }
    }

    private static async Task<T?> ReadPresenceMessageAsync<T>(WebSocket socket, byte[] buffer, CancellationToken ct)
        where T : class
    {
        var length = 0;
        for (var fragments = 0; fragments < 16; fragments++)
        {
            var frame = await socket.ReceiveAsync(buffer.AsMemory(length), ct);
            if (frame.MessageType == WebSocketMessageType.Close) return null;
            length += frame.Count;
            if (frame.MessageType != WebSocketMessageType.Text || length > PresenceMessageBytes)
                throw new JsonException("Invalid browser presence frame.");
            if (frame.EndOfMessage)
                return JsonSerializer.Deserialize<T>(buffer.AsSpan(0, length), PresenceJson) ??
                    throw new JsonException("Invalid browser presence request.");
        }
        throw new JsonException("Too many browser presence message fragments.");
    }

    private static async Task ClosePresenceSocketAsync(WebSocket socket, WebSocketCloseStatus status, CancellationToken ct)
    {
        if (socket.State is not (WebSocketState.Open or WebSocketState.CloseReceived)) return;
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(ct);
        deadline.CancelAfter(PresenceIoTimeout);
        try { await socket.CloseOutputAsync(status, string.Empty, deadline.Token); }
        catch (Exception exception) when (exception is WebSocketException or OperationCanceledException or InvalidOperationException) { }
    }

    private sealed record PresenceHandshake([property: JsonRequired] string? PresenceScope, [property: JsonRequired] Guid TabId);
    private sealed record PresenceCursorUpdate([property: JsonRequired] string? Version, [property: JsonRequired] JsonElement Location);
}
