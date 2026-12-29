using System.Buffers;
using System.Collections.Concurrent;
using System.Diagnostics;
using System.Net.WebSockets;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.WebUtilities;
using Microsoft.AspNetCore.SignalR;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;

namespace CellBridge.AspNetCore;

/// <summary>Implements the Office-used ASP.NET SignalR 1.4 WebSocket subset over the shared RTC sessions.</summary>
internal sealed class OfficeClassicSignalR(IOfficeRealTimeSessionStore sessions,
    IOfficeRealTimeAuthorizer authorizer, OfficeRealTimeAccess access, TimeProvider time, IHostApplicationLifetime lifetime,
    ILogger<OfficeClassicSignalR>? logger = null, ProtocolCaptureStore? captures = null) : IDisposable
{
    private static readonly TimeSpan KeepAliveInterval = TimeSpan.FromSeconds(5);
    private static readonly TimeSpan DisconnectTimeout = TimeSpan.FromSeconds(30);
    private const int MaximumIncomingMessageBytes = 64 * 1024;
    private const int MaximumOutgoingMessageBytes = 16 * 1024 * 1024;
    private const int MaximumNegotiationsPerParticipant = 2;
    private const int MaximumNegotiationsPerSubject = 16;
    private readonly object _negotiationLock = new();
    private readonly ConcurrentDictionary<string, PendingConnection> _pending = new(StringComparer.Ordinal);

    private OfficeRealTimeExpiryTimer? _expiry;

    public void Dispose() => _expiry?.Dispose();

    internal async Task<IResult> NegotiateAsync(HttpContext context)
    {
        context.Response.Headers.CacheControl = "private, no-store";
        if (!IsSupportedRequest(context, out var ticket, out var hubName) ||
            OfficeRealTimeAccess.PublicBase(context) is not { } publicBase)
            return Results.NotFound();

        IResult Busy()
        {
            context.Response.Headers.RetryAfter = "1";
            return Results.StatusCode(StatusCodes.Status503ServiceUnavailable);
        }

        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(context.RequestAborted);
        deadline.CancelAfter(TimeSpan.FromSeconds(5));
        try
        {
            if (!await authorizer.AuthorizeAsync(ticket!, DocumentAccess.Read, true, deadline.Token).ConfigureAwait(false))
                return Results.NotFound();
        }
        catch (OfficeRealTimeBusyException) { return Busy(); }
        catch (OperationCanceledException) when (deadline.IsCancellationRequested && !context.RequestAborted.IsCancellationRequested)
        {
            return Busy();
        }

        string connectionId = Guid.NewGuid().ToString("N");
        string connectionToken = WebEncoders.Base64UrlEncode(System.Security.Cryptography.RandomNumberGenerator.GetBytes(32));
        lock (_negotiationLock)
        {
            _expiry ??= new(time, () => SweepTickets(null));
            var counts = SweepTickets(ticket);
            if (counts.Participant >= MaximumNegotiationsPerParticipant || counts.Subject >= MaximumNegotiationsPerSubject)
            {
                context.Response.Headers.RetryAfter = "30";
                return Results.StatusCode(StatusCodes.Status429TooManyRequests);
            }
            if (_pending.Count >= 2048) return Busy();
            var pending = new PendingConnection(ticket!, hubName!, connectionId, publicBase, sessions, time);
            if (!_pending.TryAdd(connectionToken, pending)) return Busy();
            _expiry.Schedule(pending.ExpiresUtc);
        }
        return Results.Text(JsonSerializer.Serialize(new
        {
            Url = publicBase + "/_cellbridge/rtc/signalr",
            ConnectionToken = connectionToken,
            ConnectionId = connectionId,
            KeepAliveTimeout = KeepAliveInterval.TotalSeconds * 2,
            DisconnectTimeout = DisconnectTimeout.TotalSeconds,
            ConnectionTimeout = 110.0,
            TryWebSockets = true,
            ProtocolVersion = "1.4",
            TransportConnectTimeout = 5.0,
            LongPollDelay = 0.0,
        }), "application/json; charset=utf-8");
    }

    internal async Task<IResult> ConnectAsync(HttpContext context) =>
        await RunWebSocketAsync(context).ConfigureAwait(false);

    internal async Task<IResult> ReconnectAsync(HttpContext context) =>
        await RunWebSocketAsync(context).ConfigureAwait(false);

    internal IResult Start(HttpContext context)
    {
        if (!TryGetPending(context, out _, out _)) return Results.NotFound();
        return Results.Text(JsonSerializer.Serialize(new { Response = "started" }), "application/json; charset=utf-8");
    }

    internal async Task<IResult> AbortAsync(HttpContext context)
    {
        if (!TryGetPending(context, out PendingConnection? pending, out string? token)) return Results.NotFound();
        await pending!.Gate.WaitAsync(context.RequestAborted).ConfigureAwait(false);
        try
        {
            await pending.DisconnectAsync().ConfigureAwait(false);
            _pending.TryRemove(token!, out _);
            return Results.Ok();
        }
        finally { pending.Gate.Release(); }
    }

    private async Task<IResult> RunWebSocketAsync(HttpContext context)
    {
        if (!context.WebSockets.IsWebSocketRequest ||
            !context.Request.Query.TryGetValue("transport", out var transport) ||
            transport.Count != 1 || !StringComparer.OrdinalIgnoreCase.Equals(transport[0], "webSockets") ||
            !TryGetPending(context, out PendingConnection? pending, out string? token))
            return Results.BadRequest();

        if (!TryTicket(context, out var ticket) || !SameTicket(pending!.Ticket, ticket!))
            return Results.NotFound();

        await pending.Gate.WaitAsync(context.RequestAborted).ConfigureAwait(false);
        bool gateHeld = true;
        try
        {
            if (pending.ExpiresUtc <= time.GetUtcNow() || !SameTicket(pending.Ticket, ticket!) ||
                !_pending.TryGetValue(token!, out var registered) || !ReferenceEquals(registered, pending))
                return Results.NotFound();
            using WebSocket socket = await context.WebSockets.AcceptWebSocketAsync().ConfigureAwait(false);
            string cursor = "d-" + Guid.NewGuid().ToString("N") + "|i=0";
            using var stopping = CancellationTokenSource.CreateLinkedTokenSource(context.RequestAborted, lifetime.ApplicationStopping);
            using var sender = new ClassicSocketSender(socket, pending.HubName, cursor);
            string sessionConnectionId = pending.GetNextSessionConnectionId();
            var connection = new OfficeRealTimeConnection(sessionConnectionId, stopping.Token,
                sender.SendAsync, socket.Abort);

            Task? keepAlive = null;
            try
            {
                bool connected;
                try { connected = await sessions.ConnectAsync(pending.Ticket, connection, stopping.Token).ConfigureAwait(false); }
                catch (OfficeRealTimeBusyException)
                {
                    await sender.SendErrorAsync("The collaboration service is busy. Retry the connection.", stopping.Token).ConfigureAwait(false);
                    await socket.CloseOutputAsync(WebSocketCloseStatus.PolicyViolation, "Retry later", CancellationToken.None).ConfigureAwait(false);
                    return Results.Empty;
                }
                if (!connected)
                {
                    await sender.SendErrorAsync("The collaboration session is not authorized.", stopping.Token).ConfigureAwait(false);
                    await socket.CloseOutputAsync(WebSocketCloseStatus.PolicyViolation, "Not authorized", CancellationToken.None).ConfigureAwait(false);
                    return Results.Empty;
                }

                pending.Activate(connection);
                await sender.SendInitializationAsync(stopping.Token).ConfigureAwait(false);
                pending.Gate.Release();
                gateHeld = false;
                keepAlive = SendKeepAlivesAsync(sender, stopping.Token);
                await ReadMessagesAsync(socket, pending, connection.ConnectionId, sender, stopping.Token).ConfigureAwait(false);
            }
            catch (OperationCanceledException) when (stopping.IsCancellationRequested) { }
            catch (WebSocketException error)
            {
                logger?.LogDebug("Office classic RTC transport ended with {ErrorCode}.", error.WebSocketErrorCode);
            }
            catch (JsonException)
            {
                logger?.LogWarning("Office classic RTC connection rejected malformed JSON for client {ClientId}.", ticket!.ClientId);
                await socket.CloseOutputAsync(WebSocketCloseStatus.InvalidPayloadData, "Invalid SignalR message", CancellationToken.None).ConfigureAwait(false);
            }
            catch (InvalidDataException)
            {
                logger?.LogWarning("Office classic RTC connection rejected an unsupported invocation for client {ClientId}.", ticket!.ClientId);
                await socket.CloseOutputAsync(WebSocketCloseStatus.PolicyViolation, "Unsupported SignalR message", CancellationToken.None).ConfigureAwait(false);
            }
            finally
            {
                try
                {
                    stopping.Cancel();
                    try { if (keepAlive is not null) await keepAlive.ConfigureAwait(false); }
                    catch (OperationCanceledException) { }
                    catch (WebSocketException error)
                    {
                        logger?.LogDebug("Office classic RTC keepalive failed with {ErrorCode}.", error.WebSocketErrorCode);
                    }
                }
                finally
                {
                    if (gateHeld) { pending.Gate.Release(); gateHeld = false; }
                    try { await pending.DeactivateAsync(connection).ConfigureAwait(false); }
                    finally { _expiry?.Schedule(pending.ExpiresUtc); }
                }
            }
            return Results.Empty;
        }
        finally { if (gateHeld) pending.Gate.Release(); }
    }

    private async Task ReadMessagesAsync(WebSocket socket, PendingConnection pending, string connectionId,
        ClassicSocketSender sender, CancellationToken cancellationToken)
    {
        byte[] buffer = ArrayPool<byte>.Shared.Rent(MaximumIncomingMessageBytes);
        try
        {
            int length = 0;
            while (socket.State == WebSocketState.Open && !cancellationToken.IsCancellationRequested)
            {
                // A full message can still end with an empty continuation. Any
                // extra byte rejects the message before its contents are parsed.
                var destination = length == MaximumIncomingMessageBytes
                    ? buffer.AsMemory(0, 1)
                    : buffer.AsMemory(length, MaximumIncomingMessageBytes - length);
                var receive = await socket.ReceiveAsync(destination, cancellationToken).ConfigureAwait(false);
                if (receive.MessageType == WebSocketMessageType.Close) return;
                if (receive.MessageType != WebSocketMessageType.Text)
                    throw new InvalidDataException("SignalR messages must use text frames.");
                length += receive.Count;
                if (length > MaximumIncomingMessageBytes)
                    throw new InvalidDataException("SignalR message exceeds the configured limit.");
                if (!receive.EndOfMessage) continue;
                if (length == 0) throw new InvalidDataException("Empty SignalR WebSocket messages are not supported.");
                await InvokeAsync(buffer.AsMemory(0, length), pending.Ticket, pending, connectionId, sender,
                    cancellationToken).ConfigureAwait(false);
                length = 0;
            }
        }
        finally { ArrayPool<byte>.Shared.Return(buffer, clearArray: true); }
    }

    private async Task InvokeAsync(ReadOnlyMemory<byte> bytes, OfficeRealTimeTicket ticket, PendingConnection pending,
        string connectionId, ClassicSocketSender sender, CancellationToken cancellationToken)
    {
        using JsonDocument message = JsonDocument.Parse(bytes, new JsonDocumentOptions { MaxDepth = 16 });
        JsonElement root = message.RootElement;
        if (root.ValueKind != JsonValueKind.Object ||
            !root.TryGetProperty("H", out JsonElement hubValue) || hubValue.ValueKind != JsonValueKind.String ||
            !StringComparer.OrdinalIgnoreCase.Equals(hubValue.GetString(), "realtimechannelhub") ||
            !root.TryGetProperty("M", out JsonElement methodValue) ||
            methodValue.ValueKind != JsonValueKind.String || !root.TryGetProperty("A", out JsonElement arguments) ||
            arguments.ValueKind != JsonValueKind.Array || !root.TryGetProperty("I", out JsonElement id) ||
            id.ValueKind is not (JsonValueKind.String or JsonValueKind.Number))
            throw new InvalidDataException("Unsupported Office collaboration invocation.");
        object invocationId = id.ValueKind == JsonValueKind.String ? id.GetString()! : id;
        if (invocationId is string { Length: 0 })
            throw new InvalidDataException("Unsupported Office collaboration invocation.");
        string method = methodValue.GetString()!;
        string loggedMethod = method.Length <= 64 && method.All(char.IsAsciiLetter) ? method : "<invalid>";
        int? loggedChannel = arguments.GetArrayLength() == 2 && arguments[0].ValueKind == JsonValueKind.Number &&
            arguments[0].TryGetInt32(out int channelValue) ? channelValue : null;
        if (captures?.IsEnabled == true)
        {
            object capturedRequest = method == "UpdateClientInfo"
                ? new { method = loggedMethod, argumentCount = arguments.GetArrayLength(), argumentTypes = new[] { "string" }, payload = "<redacted>" }
                : root;
            byte[] capture = JsonSerializer.SerializeToUtf8Bytes(new
            {
                capturedUtc = time.GetUtcNow(), ticket.ResourceId, ticket.ClientId, connectionId,
                method = loggedMethod, channel = loggedChannel, request = capturedRequest,
            });
            try
            {
                await captures.WriteAsync(Guid.NewGuid().ToString("N"), ".rtc.classic.request.json", capture,
                    cancellationToken).ConfigureAwait(false);
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { }
        }
        long started = Stopwatch.GetTimestamp();
        object? result;
        try
        {
            result = method switch
            {
                "GetCompletePresenceState" when arguments.GetArrayLength() == 0 =>
                    await sessions.GetCompletePresenceStateAsync(ticket, connectionId, cancellationToken).ConfigureAwait(false),
                "UpdateClientInfo" when arguments.GetArrayLength() == 1 && arguments[0].ValueKind == JsonValueKind.String =>
                    await UpdateClientInfoAsync(ticket, pending, connectionId, arguments[0].GetString()!,
                        cancellationToken).ConfigureAwait(false),
                "UpdatePresence" when arguments.GetArrayLength() == 1 && arguments[0].ValueKind == JsonValueKind.String =>
                    await UpdatePresenceAsync(ticket, connectionId, arguments[0].GetString()!, cancellationToken).ConfigureAwait(false),
                "SendUpdateNotification" when arguments.GetArrayLength() == 2 && arguments[0].TryGetInt32(out int channel) &&
                    arguments[1].ValueKind == JsonValueKind.String =>
                    await SendNotificationAsync(ticket, connectionId, channel, arguments[1].GetString()!, cancellationToken).ConfigureAwait(false),
                _ => throw new InvalidDataException("Unsupported Office collaboration invocation."),
            };
            if (result is null) await sender.SendVoidResultAsync(invocationId, cancellationToken).ConfigureAwait(false);
            else await sender.SendResultAsync(invocationId, result, cancellationToken).ConfigureAwait(false);
            logger?.LogDebug(
                "Office classic RTC {Method} completed for client {ClientId}; channel {Channel}; presence entries {PresenceEntries}; elapsed {ElapsedMilliseconds} ms.",
                loggedMethod, ticket.ClientId, loggedChannel, result is Dictionary<string, string> presence ? presence.Count : (int?)null,
                Stopwatch.GetElapsedTime(started).TotalMilliseconds);
        }
        catch (InvalidDataException)
        {
            logger?.LogWarning("Office classic RTC {Method} rejected for client {ClientId}; channel {Channel}; invalid invocation data.",
                loggedMethod, ticket.ClientId, loggedChannel);
            await sender.SendFailureAsync(invocationId, "The collaboration request was rejected.", cancellationToken).ConfigureAwait(false);
        }
        catch (Exception error) when (error is OfficeRealTimeBusyException or HubException)
        {
            logger?.LogWarning("Office classic RTC {Method} failed for client {ClientId}; channel {Channel}; failure {FailureType}.",
                loggedMethod, ticket.ClientId, loggedChannel, error.GetType().Name);
            await sender.SendFailureAsync(invocationId, "The collaboration request could not be completed.", cancellationToken).ConfigureAwait(false);
        }
    }

    private async Task<object?> UpdatePresenceAsync(OfficeRealTimeTicket ticket, string connectionId,
        string payload, CancellationToken cancellationToken)
    {
        if (!await sessions.UpdatePresenceAsync(ticket, connectionId, payload, cancellationToken).ConfigureAwait(false))
            throw new InvalidDataException("Invalid presence update.");
        return null;
    }

    private async Task<object?> UpdateClientInfoAsync(OfficeRealTimeTicket ticket, PendingConnection pending,
        string connectionId, string payload, CancellationToken cancellationToken)
    {
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        deadline.CancelAfter(DisconnectTimeout);
        try { await pending.Gate.WaitAsync(deadline.Token).ConfigureAwait(false); }
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
        { throw new InvalidDataException("The collaboration ticket renewal was not accepted."); }
        try
        {
            OfficeRealTimeTicket current = pending.Ticket;
            if (!SameTicket(current, ticket))
                throw new InvalidDataException("The collaboration ticket renewal is stale.");

            string signature;
            try
            {
                using JsonDocument info = JsonDocument.Parse(payload, new JsonDocumentOptions { MaxDepth = 4 });
                JsonElement root = info.RootElement;
                if (root.ValueKind != JsonValueKind.Object || root.EnumerateObject().Count() != 1 ||
                    !root.TryGetProperty("qs", out JsonElement query) || query.ValueKind != JsonValueKind.String ||
                    string.IsNullOrWhiteSpace(query.GetString()) || query.GetString()!.Length > 16 * 1024)
                    throw new InvalidDataException("The collaboration ticket metadata is invalid.");
                signature = query.GetString()!;
            }
            catch (JsonException)
            { throw new InvalidDataException("The collaboration ticket metadata is invalid."); }

            if (!access.TryReadRenewalTicket(pending.PublicBase, signature, current.ClientId, out var renewed) ||
                renewed is null || !current.CanRenewWith(renewed) ||
                !await sessions.RenewTicketAsync(current, renewed, connectionId, deadline.Token).ConfigureAwait(false) ||
                !pending.TryUpdateTicket(current, renewed))
                throw new InvalidDataException("The collaboration ticket renewal was rejected.");
            return null;
        }
        finally { pending.Gate.Release(); }
    }


    private async Task<object?> SendNotificationAsync(OfficeRealTimeTicket ticket, string connectionId,
        int channel, string payload, CancellationToken cancellationToken)
    {
        if (!await sessions.SendUpdateNotificationAsync(ticket, connectionId, channel, payload, cancellationToken).ConfigureAwait(false))
            throw new InvalidDataException("Invalid notification.");
        return null;
    }

    private async Task SendKeepAlivesAsync(ClassicSocketSender sender, CancellationToken cancellationToken)
    {
        using var timer = new PeriodicTimer(KeepAliveInterval, time);
        while (await timer.WaitForNextTickAsync(cancellationToken).ConfigureAwait(false))
            await sender.SendKeepAliveAsync(cancellationToken).ConfigureAwait(false);
    }

    private bool TryGetPending(HttpContext context, out PendingConnection? pending, out string? token)
    {
        pending = null;
        token = null;
        if (!context.Request.Query.TryGetValue("connectionToken", out var tokens) || tokens.Count != 1 ||
            tokens[0] is not { Length: > 0 and <= 128 } value || !_pending.TryGetValue(value, out pending) ||
            pending.ExpiresUtc <= time.GetUtcNow() || !TryTicket(context, out var ticket) || !SameTicket(pending.Ticket, ticket!))
            return false;
        token = value;
        return true;
    }

    private static bool IsSupportedRequest(HttpContext context, out OfficeRealTimeTicket? ticket, out string? hubName)
    {
        hubName = null;
        if (!TryTicket(context, out ticket) || ticket is null ||
            !context.Request.Query.TryGetValue("clientProtocol", out var protocol) || protocol.Count != 1 || protocol[0] != "1.4" ||
            !context.Request.Query.TryGetValue("connectionData", out var connectionData) || connectionData.Count != 1 ||
            connectionData[0] is not { Length: > 0 and <= 1024 }) return false;
        try
        {
            using JsonDocument data = JsonDocument.Parse(connectionData[0]!);
            if (data.RootElement.ValueKind != JsonValueKind.Array || data.RootElement.GetArrayLength() != 1) return false;
            JsonElement hub = data.RootElement[0];
            if (hub.ValueKind != JsonValueKind.Object) return false;
            var names = hub.EnumerateObject().Where(property =>
                property.Name.Equals("name", StringComparison.OrdinalIgnoreCase)).ToArray();
            if (names.Length != 1) return false;
            JsonElement name = names[0].Value;
            if (name.ValueKind != JsonValueKind.String || !StringComparer.OrdinalIgnoreCase.Equals(name.GetString(), "realtimechannelhub"))
                return false;
            hubName = name.GetString()!.ToLowerInvariant();
            return true;
        }
        catch (JsonException) { return false; }
    }

    private static bool TryTicket(HttpContext context, out OfficeRealTimeTicket? ticket)
    {
        ticket = context.Items.TryGetValue(OfficeRealTimeRequest.TicketKey, out object? value)
            ? value as OfficeRealTimeTicket : null;
        return ticket is not null;
    }

    private static bool SameParticipant(OfficeRealTimeTicket left, OfficeRealTimeTicket right) =>
        left.ResourceId == right.ResourceId && left.LifecycleGeneration == right.LifecycleGeneration &&
        left.ClientId == right.ClientId &&
        StringComparer.Ordinal.Equals(left.Actor.Identity.Subject, right.Actor.Identity.Subject);

    private static bool SameTicket(OfficeRealTimeTicket left, OfficeRealTimeTicket right) =>
        SameParticipant(left, right) && left.ExpiresUtc == right.ExpiresUtc;

    private (int Participant, int Subject) SweepTickets(OfficeRealTimeTicket? candidate)
    {
        DateTimeOffset now = time.GetUtcNow();
        DateTimeOffset next = DateTimeOffset.MaxValue;
        int participant = 0, subject = 0;
        foreach (var entry in _pending)
        {
            var pending = entry.Value;
            var expires = pending.ExpiresUtc;
            if (expires <= now && pending.Gate.Wait(0))
            {
                try
                {
                    // Admission or renewal may have changed the deadline.
                    expires = pending.ExpiresUtc;
                    if (expires <= now)
                    {
                        if (_pending.TryRemove(entry))
                        {
                            try { pending.AbortExpired(); }
                            catch (Exception error)
                            {
                                logger?.LogWarning("Office classic RTC expiry abort failed with {ErrorType}.", error.GetType().Name);
                            }
                        }
                        continue;
                    }
                }
                finally { pending.Gate.Release(); }
            }
            if (expires <= now) expires = now.AddSeconds(1);
            if (expires < next) next = expires;
            if (candidate is null) continue;
            var ticket = pending.Ticket;
            if (ticket.Actor.Identity.Subject == candidate.Actor.Identity.Subject) subject++;
            if (SameParticipant(ticket, candidate)) participant++;
        }
        _expiry?.Schedule(next);
        return (participant, subject);
    }

    private sealed class PendingConnection(OfficeRealTimeTicket ticket, string hubName,
        string connectionId, string publicBase, IOfficeRealTimeSessionStore sessions, TimeProvider time)
    {
        internal readonly SemaphoreSlim Gate = new(1, 1);
        private readonly object _sync = new();
        private OfficeRealTimeConnection? _active;
        private OfficeRealTimeTicket _ticket = ticket;
        private DateTimeOffset _inactiveExpiresUtc = time.GetUtcNow() + DisconnectTimeout;
        internal OfficeRealTimeTicket Ticket { get { lock (_sync) return _ticket; } }
        internal string PublicBase { get; } = publicBase;
        internal string HubName { get; } = hubName;
        internal string ConnectionId { get; } = connectionId;
        internal DateTimeOffset ExpiresUtc
        {
            get
            {
                lock (_sync) return _active is null && _inactiveExpiresUtc < _ticket.ExpiresUtc
                    ? _inactiveExpiresUtc : _ticket.ExpiresUtc;
            }
        }

        internal string GetNextSessionConnectionId()
        {
            lock (_sync) return _active is null ? ConnectionId : Guid.NewGuid().ToString("N");
        }

        internal void Activate(OfficeRealTimeConnection connection)
        {
            lock (_sync) { _active = connection; }
        }

        internal bool TryUpdateTicket(OfficeRealTimeTicket current, OfficeRealTimeTicket renewed)
        {
            lock (_sync)
            {
                if (_ticket != current) return false;
                _ticket = renewed;
                return true;
            }
        }

        internal async Task DeactivateAsync(OfficeRealTimeConnection connection)
        {
            await Gate.WaitAsync(CancellationToken.None).ConfigureAwait(false);
            try
            {
                bool current;
                lock (_sync)
                {
                    current = ReferenceEquals(_active, connection);
                    if (current)
                    {
                        _active = null;
                        _inactiveExpiresUtc = time.GetUtcNow() + DisconnectTimeout;
                    }
                }
                if (current) await sessions.DisconnectAsync(connection.ConnectionId, CancellationToken.None).ConfigureAwait(false);
            }
            finally { Gate.Release(); }
        }

        internal void AbortExpired()
        {
            // Deactivation in the socket handler owns the session disconnect.
            _active?.Abort();
        }

        internal async Task DisconnectAsync()
        {
            OfficeRealTimeConnection? active;
            lock (_sync) { active = _active; _active = null; }
            active?.Abort();
            if (active is not null) await sessions.DisconnectAsync(active.ConnectionId, CancellationToken.None).ConfigureAwait(false);
        }
    }

    internal sealed class ClassicSocketSender(WebSocket socket, string hubName, string cursor) : IDisposable
    {
        private static readonly JsonSerializerOptions SendJsonOptions = new()
        {
            Converters = { new SegmentedStringConverter() },
        };

        private readonly SemaphoreSlim _sendLock = new(1, 1);
        private readonly TaskCompletionSource _initialized = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private int _sequence;
        internal async Task SendAsync(string method, object?[] arguments, CancellationToken cancellationToken)
        {
            await _initialized.Task.WaitAsync(cancellationToken).ConfigureAwait(false);
            await SendMessageAsync(new { C = NextCursor(), M = new[] { new { H = hubName, M = method, A = arguments } } },
                cancellationToken).ConfigureAwait(false);
        }
        internal Task SendInitializationAsync(CancellationToken cancellationToken) =>
            SendInitializationCoreAsync(cancellationToken);
        private async Task SendInitializationCoreAsync(CancellationToken cancellationToken)
        {
            await SendMessageAsync(new { C = cursor, M = Array.Empty<object>(), S = 1 }, cancellationToken).ConfigureAwait(false);
            _initialized.TrySetResult();
        }
        internal Task SendKeepAliveAsync(CancellationToken cancellationToken) =>
            SendMessageAsync(new { }, cancellationToken);
        internal Task SendResultAsync(object id, object? result, CancellationToken cancellationToken) =>
            SendMessageAsync(new { I = id, R = result }, cancellationToken);
        internal Task SendVoidResultAsync(object id, CancellationToken cancellationToken) =>
            SendMessageAsync(new { I = id }, cancellationToken);
        internal Task SendFailureAsync(object id, string error, CancellationToken cancellationToken) =>
            SendMessageAsync(new { I = id, E = error }, cancellationToken);
        internal Task SendErrorAsync(string error, CancellationToken cancellationToken) =>
            SendMessageAsync(new { E = error }, cancellationToken);

        private string NextCursor() => "d-" + cursor[2..cursor.IndexOf('|')] + "|i=" + Interlocked.Increment(ref _sequence);

        private async Task SendMessageAsync<T>(T message, CancellationToken cancellationToken)
        {
            await _sendLock.WaitAsync(cancellationToken).ConfigureAwait(false);
            try
            {
                if (socket.State != WebSocketState.Open) throw new WebSocketException("The collaboration socket is closed.");

                // Finish and check the entire JSON message before sending its first frame.
                using var buffer = new OutgoingMessageBuffer(cancellationToken);
                var writer = new Utf8JsonWriter(buffer);
                JsonSerializer.Serialize(writer, message, SendJsonOptions);
                writer.Dispose();
                await buffer.SendAsync(socket).ConfigureAwait(false);
            }
            finally { _sendLock.Release(); }
        }

        public void Dispose() => _sendLock.Dispose();
    }

    private sealed class SegmentedStringConverter : JsonConverter<string>
    {
        // A whole string token can need hundreds of KiB of contiguous space after escaping.
        private const int ChunkChars = 1024;

        public override void Write(Utf8JsonWriter writer, string value, JsonSerializerOptions options)
        {
            var remaining = value.AsSpan();
            while (remaining.Length > ChunkChars)
            {
                writer.WriteStringValueSegment(remaining[..ChunkChars], isFinalSegment: false);
                remaining = remaining[ChunkChars..];
            }
            writer.WriteStringValueSegment(remaining, isFinalSegment: true);
        }

        public override void WriteAsPropertyName(Utf8JsonWriter writer, string value, JsonSerializerOptions options) =>
            writer.WritePropertyName(value);

        public override string Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options) =>
            throw new NotSupportedException();
    }

    private sealed class OutgoingMessageBuffer(CancellationToken cancellationToken) : IBufferWriter<byte>, IDisposable
    {
        private const int PageBytes = 64 * 1024;
        private readonly List<(byte[] Bytes, int Length)> _pages = [];
        private int _length;

        public void Advance(int count)
        {
            if (count == 0) return;
            cancellationToken.ThrowIfCancellationRequested();
            if (count > MaximumOutgoingMessageBytes - _length)
                throw new WebSocketException("The collaboration message exceeds the configured limit.");

            var (bytes, length) = _pages[^1];
            if ((uint)count > (uint)(bytes.Length - length)) throw new ArgumentOutOfRangeException(nameof(count));
            _pages[^1] = (bytes, length + count);
            _length += count;
        }

        public Memory<byte> GetMemory(int sizeHint)
        {
            cancellationToken.ThrowIfCancellationRequested();
            ArgumentOutOfRangeException.ThrowIfNegative(sizeHint);
            if (sizeHint > PageBytes)
                throw new WebSocketException("A collaboration JSON token exceeds the frame buffer size.");

            if (_pages.Count > 0)
            {
                var (bytes, length) = _pages[^1];
                if (bytes.Length - length >= Math.Max(sizeHint, 1)) return bytes.AsMemory(length);
                if (length == 0)
                {
                    _pages.RemoveAt(_pages.Count - 1);
                    ArrayPool<byte>.Shared.Return(bytes, clearArray: true);
                }
            }

            // Writer size hints can overestimate the actual output. Check the limit in Advance.
            int pageSize = _pages.Count == 0 ? Math.Max(1024, sizeHint) : PageBytes;
            byte[] page = ArrayPool<byte>.Shared.Rent(pageSize);
            _pages.Add((page, 0));
            return page;
        }

        public Span<byte> GetSpan(int sizeHint) => GetMemory(sizeHint).Span;

        internal async Task SendAsync(WebSocket socket)
        {
            bool fragmented = false;
            try
            {
                for (int i = 0; i < _pages.Count; i++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var (bytes, length) = _pages[i];
                    bool final = i == _pages.Count - 1;
                    fragmented |= !final;
                    await socket.SendAsync(bytes.AsMemory(0, length), WebSocketMessageType.Text, final,
                        cancellationToken).ConfigureAwait(false);
                }
            }
            catch when (fragmented)
            {
                // Another message cannot follow an unfinished fragmented message.
                socket.Abort();
                throw;
            }
        }

        public void Dispose()
        {
            foreach (var (bytes, _) in _pages) ArrayPool<byte>.Shared.Return(bytes, clearArray: true);
            _pages.Clear();
        }
    }
}
