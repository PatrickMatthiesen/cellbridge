using System.Text;
using System.Text.Json;
using System.Security.Cryptography;
using System.Net.WebSockets;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.SignalR;
using Microsoft.Extensions.Logging;

namespace CellBridge.AspNetCore;

internal sealed class OfficeRealTimeSessionStore : IOfficeRealTimeSessionStore, IDisposable
{
    private readonly IOfficeRealTimeAuthorizer authorizer;
    private readonly IHubContext<OfficeRealTimeHub> hubContext;
    private readonly TimeProvider time;
    private readonly ProtocolCaptureStore? captures;
    private readonly ILogger<OfficeRealTimeSessionStore>? logger;
    private readonly bool collaborationEnabled;
    private readonly OfficeRealTimeExpiryTimer _expiry;
    private const int SendGroupSize = 4;
    private readonly SemaphoreSlim _sendSlots = new(16, 16);
    private readonly SemaphoreSlim _snapshotSlots = new(4, 4);
    private long captureSequence;
    private const int MaxSubjectConnections = 8;
    private const int MaxPayloadBytes = 64 * 1024;
    private static readonly TimeSpan DispatchTimeout = TimeSpan.FromSeconds(5);
    private static readonly TimeSpan RecipientSendTimeout = TimeSpan.FromSeconds(1);
    private static readonly HashSet<string> ChangeTokenFields = new(StringComparer.Ordinal)
    {
        "ChangeToken", "ClientId", "CorrelationId", "EventCommitTimestampUtc", "EventReason",
        "EventRequestId", "EventSourceApp", "IsVerificationEvent", "PartIds", "Properties",
        "Source", "SubscriptionId", "SyncToken"
    };

    private readonly object _sync = new();
    private readonly Dictionary<RoomKey, Room> _rooms = [];
    private readonly Dictionary<string, Connection> _connections = new(StringComparer.Ordinal);
    private readonly Dictionary<string, int> _subjectCounts = new(StringComparer.Ordinal);
    private readonly OfficeRealTimeTicketExpirations _ticketExpirations = new();

    public OfficeRealTimeSessionStore(IOfficeRealTimeAuthorizer authorizer,
        IHubContext<OfficeRealTimeHub> hubContext, TimeProvider? timeProvider = null,
        ProtocolCaptureStore? captures = null, ILogger<OfficeRealTimeSessionStore>? logger = null,
        CellBridgeOptions? options = null)
    {
        this.authorizer = authorizer;
        this.hubContext = hubContext;
        time = timeProvider ?? TimeProvider.System;
        this.captures = captures;
        this.logger = logger;
        collaborationEnabled = options?.EnableOfficeCollaboration ?? true;
        _expiry = new(time, () => _ = ExpireIdleConnectionsAsync());
    }

    public void Dispose() => _expiry.Dispose();

    private async Task ExpireIdleConnectionsAsync()
    {
        using var deadline = new CancellationTokenSource(DispatchTimeout);
        try { await PruneExpiredConnectionsAsync(deadline.Token).ConfigureAwait(false); }
        catch (Exception error)
        {
            logger?.LogWarning("Office RTC ticket cleanup failed with {ErrorType}.", error.GetType().Name);
        }
    }

    public async Task<bool> ConnectAsync(OfficeRealTimeTicket ticket, HubCallerContext context,
        CancellationToken cancellationToken) =>
        await ConnectAsync(ticket, OfficeRealTimeConnection.FromSignalR(context, hubContext), cancellationToken)
            .ConfigureAwait(false);

    public async Task<bool> ConnectAsync(OfficeRealTimeTicket ticket, OfficeRealTimeConnection context,
        CancellationToken cancellationToken)
    {
        using var operationDeadline = CreateDeadline(cancellationToken);
        cancellationToken = operationDeadline.Token;
        if (IsExpired(ticket) ||
            !await authorizer.AuthorizeAsync(ticket, DocumentAccess.Read, true, cancellationToken).ConfigureAwait(false))
            return false;

        await PruneExpiredConnectionsAsync(cancellationToken).ConfigureAwait(false);

        RoomKey key = new(ticket.ResourceId, ticket.LifecycleGeneration);
        Room room;
        lock (_sync)
        {
            if (!_rooms.TryGetValue(key, out room!)) _rooms.Add(key, room = new Room(key));
            room.Leases++;
        }

        bool entered = false;
        try
        {
            await room.Gate.WaitAsync(cancellationToken).ConfigureAwait(false);
            entered = true;
            Connection? replaced = null;
            lock (_sync)
            {
                if (IsExpired(ticket) || _connections.ContainsKey(context.ConnectionId)) return false;
                string subject = ticket.Actor.Identity.Subject;
                string clientKey = ClientKey(ticket.ClientId);
                if (room.Clients.TryGetValue(clientKey, out string? currentId) &&
                    _connections.TryGetValue(currentId, out Connection? current))
                {
                    if (!StringComparer.Ordinal.Equals(current.Ticket.Actor.Identity.Subject, subject))
                        return false;
                    replaced = current;
                }

                if (replaced is not null) RemoveConnectionLocked(replaced);
                else if (_subjectCounts.GetValueOrDefault(subject) >= MaxSubjectConnections) return false;

                Connection connection = new(ticket, context, room, key);
                _connections.Add(context.ConnectionId, connection);
                _subjectCounts[subject] = _subjectCounts.GetValueOrDefault(subject) + 1;
                _ticketExpirations.Add(ticket, context.ConnectionId);
                room.Connections.Add(context.ConnectionId);
                room.Clients[clientKey] = context.ConnectionId;
                if (replaced is not null && room.Presence.TryGetValue(clientKey, out Presence? existingPresence) &&
                    StringComparer.Ordinal.Equals(existingPresence.ConnectionId, replaced.Context.ConnectionId))
                    room.Presence[clientKey] = existingPresence with { ConnectionId = context.ConnectionId };
            }
            _expiry.Schedule(ticket.ExpiresUtc);
            replaced?.Context.Abort();
            return true;
        }
        catch (OperationCanceledException) { return false; }
        finally
        {
            if (entered) room.Gate.Release();
            ReleaseRoomLease(key, room);
        }
    }

    public async Task<bool> RenewTicketAsync(OfficeRealTimeTicket currentTicket,
        OfficeRealTimeTicket renewedTicket, string connectionId, CancellationToken cancellationToken)
    {
        if (!currentTicket.CanRenewWith(renewedTicket) || IsExpired(currentTicket) || IsExpired(renewedTicket) ||
            string.IsNullOrEmpty(connectionId))
            return false;
        using var deadline = CreateDeadline(cancellationToken);
        cancellationToken = deadline.Token;
        if (!await authorizer.AuthorizeAsync(renewedTicket, DocumentAccess.Read, true, cancellationToken).ConfigureAwait(false))
            return false;

        Connection? current;
        lock (_sync)
        {
            if (!_connections.TryGetValue(connectionId, out current) || current.Ticket != currentTicket ||
                !IsCurrentConnectionLocked(current) || IsExpired(currentTicket)) return false;
        }

        Room room = current.Room;
        try { await room.Gate.WaitAsync(cancellationToken).ConfigureAwait(false); }
        catch (OperationCanceledException) { return false; }
        try
        {
            lock (_sync)
            {
                if (!_connections.TryGetValue(connectionId, out var latest) || !ReferenceEquals(latest, current) ||
                    latest.Ticket != currentTicket || !IsCurrentConnectionLocked(latest) ||
                    IsExpired(currentTicket) || IsExpired(renewedTicket))
                    return false;
                _ticketExpirations.Remove(currentTicket, connectionId);
                latest.Ticket = renewedTicket;
                _ticketExpirations.Add(renewedTicket, connectionId);
                return true;
            }
        }
        finally { room.Gate.Release(); }
    }

    public async Task<Dictionary<string, string>> GetCompletePresenceStateAsync(
        OfficeRealTimeTicket ticket, string connectionId, CancellationToken cancellationToken)
    {
        using var operationDeadline = CreateDeadline(cancellationToken);
        cancellationToken = operationDeadline.Token;
        if (!await AuthorizeSenderAsync(ticket, connectionId, DocumentAccess.Read, cancellationToken).ConfigureAwait(false))
            return [];
        Room? room = GetRoomForConnection(connectionId, ticket);
        if (room is null) return [];
        if (!await EnterRoomAsync(room, cancellationToken).ConfigureAwait(false)) return [];
        bool snapshotSlot = false;
        try
        {
            await _snapshotSlots.WaitAsync(cancellationToken).ConfigureAwait(false);
            snapshotSlot = true;
            List<(string Key, string Payload, Connection Source)> snapshot;
            lock (_sync)
            {
                if (!_connections.TryGetValue(connectionId, out var current) || current.Ticket != ticket) return [];
                snapshot = new(room.Presence.Count);
                foreach (var (key, presence) in room.Presence)
                    if (_connections.TryGetValue(presence.ConnectionId, out var source))
                        snapshot.Add((key, presence.Payload, source));
            }

            while (true)
            {
                var allowed = await authorizer.AuthorizeSnapshotAsync(ticket,
                    snapshot.Select(entry => entry.Source.Ticket).ToArray(), cancellationToken).ConfigureAwait(false);
                if (allowed is null)
                {
                    Connection? requester;
                    lock (_sync) _connections.TryGetValue(connectionId, out requester);
                    if (requester is not null) await RemoveDeniedAsync(requester, cancellationToken).ConfigureAwait(false);
                    return [];
                }
                List<string>? departures = null;
                bool cleaned = false;
                for (int i = 0; i < snapshot.Count; i++)
                {
                    var entry = snapshot[i];
                    if (!allowed[i] || IsExpired(entry.Source.Ticket))
                    {
                        RemoveDenied(entry.Source, ref departures);
                        cleaned = true;
                    }
                }
                if (cleaned)
                {
                    if (departures is not null)
                        await DeliverDeparturesAsync(room, departures, cancellationToken).ConfigureAwait(false);
                    // Cleanup can await recipient authorization and network delivery. Remove the
                    // departed sources and obtain a new common permission snapshot afterward.
                    cancellationToken.ThrowIfCancellationRequested();
                    lock (_sync) snapshot.RemoveAll(entry => !IsCurrentConnectionLocked(entry.Source));
                    continue;
                }
                lock (_sync)
                {
                    if (IsExpired(ticket) || !_connections.TryGetValue(connectionId, out var requester) ||
                        requester.Ticket != ticket) return [];
                    Dictionary<string, string> result = new(StringComparer.Ordinal);
                    foreach (var entry in snapshot)
                        if (!IsExpired(entry.Source.Ticket) && IsCurrentConnectionLocked(entry.Source) &&
                            room.Presence.TryGetValue(entry.Key, out var presence) &&
                            presence.ConnectionId == entry.Source.Context.ConnectionId)
                            result[entry.Key] = entry.Payload;
                    return result;
                }
            }
        }
        finally
        {
            if (snapshotSlot) _snapshotSlots.Release();
            ExitRoom(room);
        }
    }

    public async Task<bool> UpdatePresenceAsync(OfficeRealTimeTicket ticket, string connectionId,
        string payload, CancellationToken cancellationToken)
    {
        using var operationDeadline = CreateDeadline(cancellationToken);
        cancellationToken = operationDeadline.Token;
        if (!TryValidatePayload(payload, out JsonDocument? document) || document is null) return false;
        using (document)
        {
            // Native presence carries application state without an A field. The
            // authenticated connection owns the dictionary key, not its payload.
            if (!IdentityFieldMatches(document.RootElement, "A", ticket.ClientId) ||
                !IdentityFieldMatches(document.RootElement, "clientId", ticket.ClientId) ||
                !IdentityFieldMatches(document.RootElement, "Cid", ticket.ClientId, allowEmpty: true)) return false;
        }
        return await RelayAsync(ticket, connectionId, DocumentAccess.Read, "presenceUpdated",
            [new Dictionary<string, string> { [ClientKey(ticket.ClientId)] = payload }, Array.Empty<string>()],
            (room, _) =>
            {
                lock (_sync)
                {
                    if (!_connections.TryGetValue(connectionId, out var current) || current.Ticket != ticket)
                        return Task.FromResult(false);
                    room.Presence[ClientKey(ticket.ClientId)] = new(connectionId, payload);
                }
                return Task.FromResult(true);
            }, cancellationToken).ConfigureAwait(false);
    }

    public async Task<bool> SendUpdateNotificationAsync(OfficeRealTimeTicket ticket, string connectionId,
        int channel, string payload, CancellationToken cancellationToken)
    {
        using var operationDeadline = CreateDeadline(cancellationToken);
        cancellationToken = operationDeadline.Token;
        // Native Office also sends channel 1 as a signal with no JSON body.
        // Validate that shape separately and relay the original empty string.
        var validationPayload = channel == 1 && payload == string.Empty ? "{}" : payload;
        if ((!IsClientChannel(channel) && channel != 4) || !TryValidatePayload(validationPayload, out JsonDocument? document) || document is null)
            return false;
        using (document)
        {
            JsonElement root = document.RootElement;
            // The captured native iPhone sends an empty channel-2 message as part
            // of its connection lifecycle. Accept it after a read check without
            // relaying it as document state.
            if (channel == 2)
            {
                if (root.EnumerateObject().Any()) return false;
                return await AuthorizeSenderAsync(ticket, connectionId, DocumentAccess.Read, cancellationToken).ConfigureAwait(false);
            }
            if (channel == 4)
            {
                if (!OfficeRealTimeExcelNotificationValidator.TryGetReportAccess(root, collaborationEnabled, out var reportAccess) ||
                    !await AuthorizeAsync(ticket, reportAccess, true, cancellationToken).ConfigureAwait(false))
                    return false;
                lock (_sync)
                    return !IsExpired(ticket) && _connections.TryGetValue(connectionId, out var connection) &&
                        connection.Ticket == ticket;
            }
            if (channel == 1)
            {
                if (payload != string.Empty && !IsValidChannelOne(root)) return false;
            }
            else if (channel != 3 && root.TryGetProperty("A", out JsonElement senderValue))
            {
                if (senderValue.ValueKind != JsonValueKind.String ||
                    !Guid.TryParse(senderValue.GetString(), out Guid populatedSender) || populatedSender != ticket.ClientId) return false;
            }
            if (channel == 3 && !OfficeRealTimeChannel3Validator.IsValid(root, ticket.ClientId)) return false;
            if (channel == 8 && !root.TryGetProperty("SL2", out _) &&
                !OfficeRealTimeExcelNotificationValidator.IsValid(root, 8, ticket.ClientId)) return false;
        }

        return await RelayAsync(ticket, connectionId, DocumentAccess.Write, "updateNotification",
            [channel, payload], (_, _) => Task.FromResult(true), cancellationToken).ConfigureAwait(false);
    }

    public async Task PublishServerNotificationAsync(OfficeRealTimeServerNotification notification,
        CancellationToken cancellationToken)
    {
        if (!notification.IsValid) return;
        Room? room;
        lock (_sync)
        {
            if (!_rooms.TryGetValue(new(notification.Room.ResourceId, notification.Room.LifecycleGeneration), out room) ||
                room.Connections.Count == 0) return;
            room.Leases++;
        }
        if (!await EnterRoomAsync(room, cancellationToken).ConfigureAwait(false)) return;
        try
        {
            await DeliverAsync(room, OfficeRealTimeServerNotification.Method, notification.Arguments(), null,
                cancellationToken, requireOwnedRecipient: true)
                .ConfigureAwait(false);
        }
        finally { ExitRoom(room); }
    }

    public async Task DisconnectAsync(string connectionId, CancellationToken cancellationToken)
    {
        using var operationDeadline = CreateDeadline(cancellationToken);
        cancellationToken = operationDeadline.Token;
        Departure departure;
        lock (_sync)
        {
            if (!_connections.TryGetValue(connectionId, out var connection)) return;
            departure = RemoveForDepartureLocked(connection);
        }
        await AnnounceDepartureAsync(departure, cancellationToken).ConfigureAwait(false);
    }

    private async Task PruneExpiredConnectionsAsync(CancellationToken cancellationToken)
    {
        List<Connection> expired = [];
        Dictionary<Room, List<string>> departureKeys = [];
        lock (_sync)
        {
            var now = time.GetUtcNow();
            while (_ticketExpirations.TryGetExpired(now, out var connectionId))
            {
                var connection = _connections[connectionId];
                expired.Add(connection);
                var room = connection.Room;
                if (!RemoveWithPresenceLocked(connection))
                {
                    RemoveEmptyRoomLocked(room.Key, room);
                    continue;
                }
                if (!departureKeys.TryGetValue(room, out var keys))
                {
                    room.Leases++;
                    departureKeys.Add(room, keys = []);
                }
                keys.Add(ClientKey(connection.Ticket.ClientId));
            }
            _expiry.Schedule(_ticketExpirations.Next);
        }
        foreach (var connection in expired) connection.Context.Abort();
        var departures = new Queue<KeyValuePair<Room, List<string>>>(departureKeys);
        try
        {
            while (departures.TryDequeue(out var entry))
                await AnnounceDeparturesAsync(entry.Key, entry.Value, cancellationToken).ConfigureAwait(false);
        }
        finally
        {
            foreach (var entry in departures) ReleaseRoomLease(entry.Key.Key, entry.Key);
        }
    }

    // All local state is removed before waiting for the room gate or network delivery.
    private Departure RemoveForDepartureLocked(Connection connection)
    {
        connection.Room.Leases++;
        return new(connection, RemoveWithPresenceLocked(connection));
    }

    private bool RemoveWithPresenceLocked(Connection connection)
    {
        string key = ClientKey(connection.Ticket.ClientId);
        bool removedPresence = connection.Room.Presence.TryGetValue(key, out var presence) &&
            StringComparer.Ordinal.Equals(presence.ConnectionId, connection.Context.ConnectionId);
        RemoveConnectionLocked(connection);
        if (removedPresence) connection.Room.Presence.Remove(key);
        return removedPresence;
    }

    private async Task AnnounceDepartureAsync(Departure departure, CancellationToken cancellationToken)
    {
        var connection = departure.Connection;
        if (!departure.RemovedPresence)
        {
            ReleaseRoomLease(connection.Key, connection.Room);
            return;
        }
        await AnnounceDeparturesAsync(connection.Room, [ClientKey(connection.Ticket.ClientId)], cancellationToken)
            .ConfigureAwait(false);
    }

    private async Task AnnounceDeparturesAsync(Room room, List<string> clientKeys, CancellationToken cancellationToken)
    {
        if (!await EnterRoomAsync(room, cancellationToken).ConfigureAwait(false)) return;
        try
        {
            lock (_sync) clientKeys.RemoveAll(room.Presence.ContainsKey);
            if (clientKeys.Count > 0)
                await DeliverDeparturesAsync(room, clientKeys, cancellationToken).ConfigureAwait(false);
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { }
        catch (OfficeRealTimeBusyException) { }
        finally { ExitRoom(room); }
    }

    private async Task<bool> RelayAsync(OfficeRealTimeTicket ticket, string connectionId,
        DocumentAccess access, string method, object?[] args,
        Func<Room, CancellationToken, Task<bool>> beforeDelivery, CancellationToken cancellationToken)
    {
        if (!await AuthorizeSenderAsync(ticket, connectionId, access, cancellationToken).ConfigureAwait(false)) return false;
        Room? room = GetRoomForConnection(connectionId, ticket);
        if (room is null || !await EnterRoomAsync(room, cancellationToken).ConfigureAwait(false)) return false;
        try
        {
            if (!await AuthorizeCurrentSenderInRoomAsync(ticket, connectionId, room, access,
                cancellationToken).ConfigureAwait(false)) return false;
            if (!await beforeDelivery(room, cancellationToken).ConfigureAwait(false)) return false;
            return await DeliverAsync(room, method, args, connectionId, cancellationToken, access).ConfigureAwait(false);
        }
        finally { ExitRoom(room); }
    }

    private Task<bool> DeliverDeparturesAsync(Room room, List<string> departures, CancellationToken cancellationToken) =>
        DeliverAsync(room, "presenceUpdated", [], null, cancellationToken, pendingDepartures: new(departures));

    private async Task<bool> DeliverAsync(Room room, string method, object?[] args, string? excludedConnectionId,
        CancellationToken cancellationToken, DocumentAccess senderAccess = DocumentAccess.Read,
        Queue<string>? pendingDepartures = null, bool requireOwnedRecipient = false)
    {
        Connection? sender = null;
        lock (_sync)
            if (excludedConnectionId is not null && !_connections.TryGetValue(excludedConnectionId, out sender)) return false;

        bool delivered = true;
        // Keep event order under the room gate. Each additional departure wave
        // removes at least one member and shares the original dispatch deadline.
        while (true)
        {
            if (pendingDepartures is { Count: > 0 })
            {
                var batch = new string[Math.Min(pendingDepartures.Count, IOfficeRealTimeAuthorizer.BatchSize)];
                for (int i = 0; i < batch.Length; i++) batch[i] = pendingDepartures.Dequeue();
                args = [new Dictionary<string, string>(), batch];
            }
            List<string>? departures = null;
            List<Connection> recipients;
            lock (_sync)
            {
                recipients = new(room.Connections.Count);
                foreach (string id in room.Connections)
                    if (id != sender?.Context.ConnectionId) recipients.Add(_connections[id]);
            }

            for (int start = 0; start < recipients.Count;)
            {
                // Wait for just one slot, then take any immediately available
                // ones before authorization. Never wait holding a partial group.
                await _sendSlots.WaitAsync(cancellationToken).ConfigureAwait(false);
                int count = 1;
                while (count < SendGroupSize && start + count < recipients.Count && _sendSlots.Wait(0)) count++;
                int reserved = count;
                try
                {
                    int offset = sender is null ? 0 : 1;
                    var checks = new OfficeRealTimeTicketCheck[count + offset];
                    if (sender is not null) checks[0] = new(sender.Ticket, senderAccess, true);
                    for (int i = 0; i < count; i++)
                        checks[offset + i] = new(recipients[start + i].Ticket, DocumentAccess.Read, requireOwnedRecipient);
                    var allowed = await authorizer.AuthorizeTogetherAsync(checks, cancellationToken).ConfigureAwait(false);
                    if (allowed.Length != checks.Length) throw new OfficeRealTimeBusyException();
                    if (sender is not null && (!allowed[0] || IsExpired(sender.Ticket)))
                    {
                        RemoveDenied(sender, ref departures);
                        delivered = false;
                        break;
                    }
                    cancellationToken.ThrowIfCancellationRequested();
                    var sends = new List<Task<Connection?>>(count);
                    for (int i = 0; i < count; i++)
                    {
                        var recipient = recipients[start + i];
                        if (!allowed[offset + i] || IsExpired(recipient.Ticket) || recipient.Context.ConnectionAborted.IsCancellationRequested)
                        {
                            RemoveDenied(recipient, ref departures);
                            continue;
                        }
                        lock (_sync)
                        {
                            if (!IsCurrentConnectionLocked(recipient)) continue;
                            if (sender is not null && (!IsCurrentConnectionLocked(sender) || IsExpired(sender.Ticket)))
                            { delivered = false; break; }
                        }
                        reserved--;
                        sends.Add(SendAsync(sender, recipient, method, args, cancellationToken));
                    }
                    foreach (var failed in await Task.WhenAll(sends).ConfigureAwait(false))
                        if (failed is not null) RemoveDenied(failed, ref departures);
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!delivered && sender is not null) break;
                    start += count;
                }
                finally { if (reserved > 0) _sendSlots.Release(reserved); }
            }

            if (departures is not null)
            {
                pendingDepartures ??= new();
                foreach (var client in departures) pendingDepartures.Enqueue(client);
            }
            if (pendingDepartures is not { Count: > 0 }) return delivered;
            sender = null;
            requireOwnedRecipient = false;
            method = "presenceUpdated";
        }
    }

    private async Task<Connection?> SendAsync(Connection? sender, Connection recipient, string method, object?[] args,
        CancellationToken cancellationToken)
    {
        Task? pending = null;
        try
        {
            using var timeout = new CancellationTokenSource(RecipientSendTimeout);
            using var deadline = CancellationTokenSource.CreateLinkedTokenSource(timeout.Token, cancellationToken);
            pending = recipient.Context.SendAsync(method, args, deadline.Token);
            // Give an already started send up to one second to settle even if
            // the caller leaves. Caller cancellation alone does not revoke a peer.
            await pending.WaitAsync(timeout.Token).ConfigureAwait(false);
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested && pending?.IsCompleted != false)
        { return null; }
        catch (Exception error) when (error is WebSocketException or IOException or ObjectDisposedException or OperationCanceledException)
        {
            logger?.LogWarning("Office RTC recipient send failed with {ErrorType}.", error.GetType().Name);
            return recipient;
        }
        finally
        {
            // A timed-out transport may still be writing. Keep its slot until
            // it settles, but let the room continue after removing the peer.
            if (pending is null || pending.IsCompletedSuccessfully) _sendSlots.Release();
            else _ = ReleaseAfterSendAsync(pending);
        }
        await CaptureDeliveryAsync(sender, recipient, method, args, cancellationToken).ConfigureAwait(false);
        return null;
    }

    private async Task ReleaseAfterSendAsync(Task pending)
    {
        try { await pending.ConfigureAwait(false); }
        catch (Exception error)
        {
            logger?.LogDebug("Office RTC transport settled with {ErrorType}.", error.GetType().Name);
        }
        finally { _sendSlots.Release(); }
    }

    private async Task CaptureDeliveryAsync(Connection? sender, Connection recipient, string method,
        object?[] args, CancellationToken cancellationToken)
    {
        if (captures?.IsEnabled != true) return;
        byte[] payload = method == "updateNotification" && args.Length == 2 && args[1] is string notification
            ? Encoding.UTF8.GetBytes(notification) : JsonSerializer.SerializeToUtf8Bytes(args);
        byte[] metadata = JsonSerializer.SerializeToUtf8Bytes(new
        {
            capturedUtc = time.GetUtcNow(),
            sequence = Interlocked.Increment(ref captureSequence),
            resourceId = recipient.Ticket.ResourceId,
            lifecycleGeneration = recipient.Ticket.LifecycleGeneration,
            senderClientId = sender?.Ticket.ClientId,
            senderConnectionId = sender?.Context.ConnectionId,
            recipientClientId = recipient.Ticket.ClientId,
            recipientConnectionId = recipient.Context.ConnectionId,
            operation = method,
            channel = method == "updateNotification" ? args[0] : null,
            payloadBytes = payload.Length,
            payloadSha256 = Convert.ToHexString(SHA256.HashData(payload)),
        });
        try
        {
            await captures.WriteAsync(Guid.NewGuid().ToString("N"), ".rtc.delivery.json", metadata,
                cancellationToken).ConfigureAwait(false);
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            // A diagnostic write cannot change the result of an already completed delivery.
        }
    }

    private void RemoveDenied(Connection connection, ref List<string>? departures)
    {
        lock (_sync)
        {
            if (!IsCurrentConnectionLocked(connection)) return;
            if (RemoveWithPresenceLocked(connection)) (departures ??= []).Add(ClientKey(connection.Ticket.ClientId));
        }
        connection.Context.Abort();
    }

    private async Task RemoveDeniedAsync(Connection connection, CancellationToken cancellationToken)
    {
        List<string>? departures = null;
        RemoveDenied(connection, ref departures);
        if (departures is not null)
            await DeliverDeparturesAsync(connection.Room, departures, cancellationToken).ConfigureAwait(false);
    }

    private async Task<bool> AuthorizeSenderAsync(OfficeRealTimeTicket ticket, string connectionId,
        DocumentAccess access, CancellationToken cancellationToken)
    {
        bool authorized = !IsExpired(ticket) &&
            await AuthorizeAsync(ticket, access, true, cancellationToken).ConfigureAwait(false) && !IsExpired(ticket);
        Connection? connection;
        lock (_sync)
            _connections.TryGetValue(connectionId, out connection);
        if (!authorized)
        {
            if (connection is not null && connection.Ticket == ticket)
                await DenyConnectionAsync(connection, ticket, cancellationToken).ConfigureAwait(false);
            return false;
        }
        return connection is not null && connection.Ticket == ticket;
    }

    private async Task<bool> AuthorizeCurrentSenderInRoomAsync(OfficeRealTimeTicket ticket, string connectionId,
        Room room, DocumentAccess access, CancellationToken cancellationToken)
    {
        Connection? connection;
        lock (_sync)
        {
            _connections.TryGetValue(connectionId, out connection);
            if (connection is null || connection.Ticket != ticket || !ReferenceEquals(connection.Room, room)) return false;
        }
        bool authorized = !IsExpired(ticket) &&
            await AuthorizeAsync(ticket, access, true, cancellationToken).ConfigureAwait(false) && !IsExpired(ticket);
        if (!authorized)
        {
            await RemoveDeniedAsync(connection, cancellationToken).ConfigureAwait(false);
            return false;
        }
        lock (_sync) return IsCurrentConnectionLocked(connection);
    }

    private async Task DenyConnectionAsync(Connection connection, OfficeRealTimeTicket ticket, CancellationToken cancellationToken)
    {
        Departure departure;
        lock (_sync)
        {
            if (!IsCurrentConnectionLocked(connection) || connection.Ticket != ticket) return;
            departure = RemoveForDepartureLocked(connection);
        }
        connection.Context.Abort();
        await AnnounceDepartureAsync(departure, cancellationToken).ConfigureAwait(false);
    }

    private ValueTask<bool> AuthorizeAsync(OfficeRealTimeTicket ticket, DocumentAccess access,
        bool requireOwnedClient, CancellationToken cancellationToken) =>
        authorizer.AuthorizeAsync(ticket, access, requireOwnedClient, cancellationToken);

    private Room? GetRoomForConnection(string connectionId, OfficeRealTimeTicket ticket)
    {
        lock (_sync)
        {
            if (!_connections.TryGetValue(connectionId, out Connection? connection) || connection.Ticket != ticket) return null;
            connection.Room.Leases++;
            return connection.Room;
        }
    }

    private async Task<bool> EnterRoomAsync(Room room, CancellationToken cancellationToken)
    {
        try
        {
            await room.Gate.WaitAsync(cancellationToken).ConfigureAwait(false);
            return true;
        }
        catch (OperationCanceledException) { ReleaseRoomLease(room.Key, room); return false; }
    }

    private void ExitRoom(Room room)
    {
        room.Gate.Release();
        ReleaseRoomLease(room.Key, room);
    }

    private void ReleaseRoomLease(RoomKey key, Room room)
    {
        lock (_sync)
        {
            room.Leases--;
            RemoveEmptyRoomLocked(key, room);
        }
    }

    private void RemoveEmptyRoomLocked(RoomKey key, Room room)
    {
        if (room.Leases == 0 && room.Connections.Count == 0 && _rooms.TryGetValue(key, out Room? current) &&
            ReferenceEquals(current, room)) _rooms.Remove(key);
    }

    private void RemoveConnectionLocked(Connection connection)
    {
        _connections.Remove(connection.Context.ConnectionId);
        _ticketExpirations.Remove(connection.Ticket, connection.Context.ConnectionId);
        string subject = connection.Ticket.Actor.Identity.Subject;
        int remaining = _subjectCounts[subject] - 1;
        if (remaining == 0) _subjectCounts.Remove(subject);
        else _subjectCounts[subject] = remaining;
        connection.Room.Connections.Remove(connection.Context.ConnectionId);
        string key = ClientKey(connection.Ticket.ClientId);
        if (connection.Room.Clients.TryGetValue(key, out string? id) && StringComparer.Ordinal.Equals(id, connection.Context.ConnectionId))
            connection.Room.Clients.Remove(key);
    }

    private bool IsCurrentConnectionLocked(Connection connection) =>
        _connections.TryGetValue(connection.Context.ConnectionId, out var current) && ReferenceEquals(current, connection);

    private bool IsExpired(OfficeRealTimeTicket ticket) => ticket.ExpiresUtc <= time.GetUtcNow();
    private static string ClientKey(Guid clientId) => clientId.ToString("B").ToLowerInvariant();
    private static CancellationTokenSource CreateDeadline(CancellationToken token)
    {
        CancellationTokenSource source = CancellationTokenSource.CreateLinkedTokenSource(token);
        source.CancelAfter(DispatchTimeout);
        return source;
    }

    private static bool IsClientChannel(int channel) => channel is 1 or 2 or 3 or 8 or 14 or 18;

    private static bool IsValidChannelOne(JsonElement root)
    {
        HashSet<string> allowed = new(StringComparer.Ordinal) { "HQ", "Id", "NT", "WEB" };
        foreach (JsonProperty property in root.EnumerateObject())
        {
            if (ChangeTokenFields.Contains(property.Name) || !allowed.Contains(property.Name)) return false;
        }
        return root.EnumerateObject().Any();
    }

    private static bool IdentityFieldMatches(JsonElement root, string fieldName, Guid clientId, bool allowEmpty = false)
    {
        if (!root.TryGetProperty(fieldName, out JsonElement value)) return true;
        if (value.ValueKind != JsonValueKind.String) return false;
        string? text = value.GetString();
        if (allowEmpty && string.IsNullOrEmpty(text)) return true;
        return Guid.TryParse(text, out Guid suppliedClient) && suppliedClient == clientId;
    }

    private static bool TryValidatePayload(string? payload, out JsonDocument? document)
    {
        document = null;
        if (payload is null) return false;
        if (Encoding.UTF8.GetByteCount(payload) > MaxPayloadBytes) return false;
        try
        {
            JsonDocument parsed = JsonDocument.Parse(payload, new JsonDocumentOptions { MaxDepth = 16, CommentHandling = JsonCommentHandling.Disallow });
            if (parsed.RootElement.ValueKind != JsonValueKind.Object || HasDuplicateProperty(parsed.RootElement))
            {
                parsed.Dispose();
                return false;
            }
            document = parsed;
            return true;
        }
        catch (JsonException) { return false; }
    }

    private static bool HasDuplicateProperty(JsonElement element)
    {
        if (element.ValueKind == JsonValueKind.Object)
        {
            HashSet<string> names = new(StringComparer.Ordinal);
            foreach (JsonProperty property in element.EnumerateObject())
                if (!names.Add(property.Name) || HasDuplicateProperty(property.Value)) return true;
        }
        else if (element.ValueKind == JsonValueKind.Array)
        {
            foreach (JsonElement value in element.EnumerateArray()) if (HasDuplicateProperty(value)) return true;
        }
        return false;
    }

    private sealed class Room
    {
        internal Room(RoomKey key) => Key = key;
        internal RoomKey Key { get; }
        internal SemaphoreSlim Gate { get; } = new(1, 1);
        internal HashSet<string> Connections { get; } = new(StringComparer.Ordinal);
        internal Dictionary<string, string> Clients { get; } = new(StringComparer.Ordinal);
        internal Dictionary<string, Presence> Presence { get; } = new(StringComparer.Ordinal);
        internal int Leases { get; set; }
    }

    private readonly record struct RoomKey(Guid ResourceId, long Generation);
    private sealed class Connection(OfficeRealTimeTicket ticket, OfficeRealTimeConnection context, Room room, RoomKey key)
    {
        internal OfficeRealTimeTicket Ticket { get; set; } = ticket;
        internal OfficeRealTimeConnection Context { get; } = context;
        internal Room Room { get; } = room;
        internal RoomKey Key { get; } = key;
    }
    private sealed record Presence(string ConnectionId, string Payload);
    private sealed record Departure(Connection Connection, bool RemovedPresence);
}
