using System.Text.Json;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Http.Features;
using Microsoft.AspNetCore.Routing;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.DependencyInjection.Extensions;
using Microsoft.Extensions.Logging;

namespace CellBridge.AspNetCore;

internal sealed record OcsReply(int Status, object? Control = null, string? Session = null, string? Participant = null)
{
    internal IReadOnlyList<OcsBlobSource> Blobs { get; init; } = [];
    internal OcsReadLease? Lease { get; init; }
    internal string? FailureReason { get; init; }
}

internal sealed class OcsEndpoint(OcsAccess access, CellBridgeOptions options, IOcsRoomStore rooms, OcsBlobBudget budget,
    OcsPackage package, OcsUpdates updates, OcsCheckpoint checkpoint, TimeProvider time, ILogger<OcsEndpoint> logger)
{
    internal const string MediaType = "ocs/framejson";

    private readonly OcsFrameLimits limits = new((int)options.MaxRequestBytes, 4096, 256, (int)options.MaxRequestBytes);

    internal async Task ExecuteAsync(HttpContext context)
    {
        var request = context.Request;
        var response = context.Response;
        response.Headers.CacheControl = "private, no-store";
        if (request.ContentType != MediaType || request.Headers.ContainsKey("Content-Encoding"))
        {
            response.StatusCode = 415;
            return;
        }
        if (request.ContentLength > options.MaxRequestBytes)
        {
            response.StatusCode = 413;
            return;
        }
        if (!access.TryReadTicket(context, out var ticket))
        {
            response.StatusCode = 401;
            return;
        }
        if (!Header(request, "MOCSI-Override", 48, out var operation) ||
            !Header(request, "MOCSI-ClientID", 256, out var client))
        {
            response.StatusCode = 400;
            return;
        }

        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(context.RequestAborted);
        deadline.CancelAfter(options.RequestTimeout);
        var ct = deadline.Token;
        try
        {
            var admission = await access.Admission.AcquireAsync(ticket.Actor.Identity.Subject, ct);
            using var lease = admission.Lease;
            if (lease is null)
            {
                response.Headers.RetryAfter = "1";
                response.StatusCode = admission.RejectionStatus;
                return;
            }

            bool join = operation is "JOIN_SESSION" or "JOIN_EXISTING_SESSION";
            if (!join && operation is not ("GET_REVISION" or "UPDATE" or "LEAVE_SESSION" or "PUT_BLOBS" or "GET_BLOBS"))
            {
                response.StatusCode = 501;
                return;
            }
            string session = "", participant = "";
            if (!join && (!Header(request, "MOCSI-SessionID", 128, out session) ||
                !Header(request, "MOCSI-ClientSessionID", 128, out participant) ||
                !Header(request, "MOCSI-SessionToken", 512, out var token) ||
                !access.ValidateSession(ticket, client, session, participant, token)))
            {
                response.StatusCode = 401;
                return;
            }
            var feature = context.Features.Get<IHttpMaxRequestBodySizeFeature>();
            if (feature is { IsReadOnly: false }) feature.MaxRequestBodySize = options.MaxRequestBytes;
            using var upload = operation is "PUT_BLOBS" or "UPDATE" ? new OcsUpload(budget) : null;
            using var control = await OcsPipeCodec.ReadAsync(request.BodyReader,
                upload is null ? RejectBlob : upload.ReceiveAsync, limits, 64 * 1024, ct);
            var json = control.RootElement;
            string? requestedSession = join ? ReadJoin(json) : null;
            var reply = await rooms.ExecuteAsync(ticket.ResourceId, join, async (room, cancel) =>
            {
                var authorized = await access.AuthorizeAsync(ticket, cancel);
                if (authorized is null) return new(403);
                if (join)
                    return Join(room, ticket, authorized, client, operation == "JOIN_EXISTING_SESSION", requestedSession);
                if (!room.Matches(authorized.Control.Head)) return new(409);
                if (!room.Contains(ticket, client, session, participant) &&
                    !room.TryRenew(ticket, client, session, participant, time.GetUtcNow()))
                    return new(409);
                if (operation == "PUT_BLOBS")
                    return upload!.Matches(json) ? room.Stage(participant, upload, time.GetUtcNow()) : new(400);
                if (operation == "GET_BLOBS")
                {
                    if (json.GetPropertyCount() != 1 || !json.TryGetProperty("Blobs", out var ids)) return new(400);
                    var requested = new HashSet<string>(StringComparer.Ordinal);
                    OcsBlobOptions.AddIds(requested, ids);
                    if (requested.Count == 0) return new(400);
                    return await package.ReadAsync(room, authorized.Control.Head, room.Select(null, out _),
                        new(), new { }, cancel, requested);
                }
                if (operation == "UPDATE")
                    return await updates.ExecuteAsync(room, authorized, ticket, participant, client, control, upload!, cancel);
                if (operation == "GET_REVISION")
                    return await GetRevisionAsync(room, authorized, ticket, json, cancel);
                if (operation == "LEAVE_SESSION")
                {
                    if (json.EnumerateObject().Any(p => p.Name != "LastKnownHostStateRequired" ||
                        p.Value.ValueKind is not (JsonValueKind.True or JsonValueKind.False))) return new(400);
                    if (room.Pending is { } pending && (room.Count == 1 ||
                        pending.Ticket.Id == ticket.Id && pending.Client == client))
                    {
                        if (!await checkpoint.FlushAsync(room, cancel)) return new(409);
                        authorized = await access.AuthorizeAsync(ticket, cancel);
                        if (authorized is null) return new(403);
                        if (!room.Matches(authorized.Control.Head)) return new(409);
                    }
                    var index = authorized.Control.Partitions.FirstOrDefault(p => p.Kind == 0)?.Knowledge;
                    if (index is null) return new(409);
                    var state = room.HostState(index.Value);
                    room.Leave(participant);
                    return new(200, new { LastKnownHostState = new[] { state } });
                }
                return new(501);
            }, ct);
            await using var source = reply.Lease;
            logger.LogDebug("Office collaboration {Operation} for {ResourceId} received {FieldCount} control fields and returned {Status} with {BlobCount} blobs.",
                operation, ticket.ResourceId, json.GetPropertyCount(), reply.Status, reply.Blobs.Count);
            response.StatusCode = reply.Status;
            if (reply.FailureReason is { } reason) response.Headers["MOCSI-BadRequestFailureReason"] = reason;
            if (reply.Status != 200) return;
            if (reply.Session is { } id && reply.Participant is { } member)
            {
                response.Headers["MOCSI-SessionToken"] = access.IssueSession(ticket, client, id, member);
                response.Headers["MOCSI-SessionID"] = id;
                response.Headers["MOCSI-ClientSessionID"] = member;
            }
            using var bytes = OcsResponseControl.Serialize(reply.Control!, 4 * 1024 * 1024);
            response.ContentType = MediaType;
            response.ContentLength = bytes.Length + 32L + reply.Blobs.Sum(b => b.Length + 16 + b.Name.Length);
            await OcsPipeCodec.WriteAsync(response.BodyWriter, bytes, reply.Blobs, OcsFrameLimits.Default, ct);
        }
        catch (BadHttpRequestException error) { Fail(error.StatusCode); }
        catch (Exception error) when (error is JsonException or InvalidDataException or FormatException)
        { Fail(400); }
        catch (UnauthorizedAccessException) { Fail(403); }
        catch (OcsCapacityException) { Fail(413); }
        catch (OcsUnsupportedException) { Fail(501); }
        catch (StorageQuotaExceededException) { Fail(413); }
        catch (OfficeRealTimeAdmissionBusyException) { Fail(503); }
        catch (StorageUnavailableException) { Fail(503); }
        catch (KeyNotFoundException) { Fail(409); }
        catch (OperationCanceledException) when (ct.IsCancellationRequested)
        { Fail(408); }
        catch (Exception error) when (error is not OutOfMemoryException)
        {
            // A provider or parser can include untrusted part names or contents in a message.
            logger.LogError("Office collaboration for {ResourceId} failed with {ErrorType}.",
                ticket.ResourceId, error.GetType().Name);
            Fail(500);
        }

        void Fail(int status)
        {
            if (response.HasStarted)
            {
                context.Abort();
                return;
            }
            response.ContentLength = null;
            response.ContentType = null;
            response.Headers.Remove("MOCSI-SessionToken");
            response.Headers.Remove("MOCSI-SessionID");
            response.Headers.Remove("MOCSI-ClientSessionID");
            response.Headers.Remove("MOCSI-BadRequestFailureReason");
            response.StatusCode = status;
        }
    }

    private static string? ReadJoin(JsonElement json)
    {
        var formats = OcsControl.Required(json, "SupportedFormats", JsonValueKind.Array);
        ValidateJoinFormats(formats);
        if (formats.GetArrayLength() == 0) throw new InvalidDataException("A supported OCS format is required.");
        string? requested = null;
        foreach (var field in json.EnumerateObject())
        {
            switch (field.Name)
            {
                case "SupportedFormats":
                    break;
                case "SupportedReadOnlyFormats":
                    ValidateJoinFormats(field.Value);
                    if (field.Value.GetArrayLength() != 0) throw new OcsUnsupportedException();
                    break;
                case "IsEnlightedMVLClient" or "IsZipItCapableClient" or "CanAcceptCollabFormatChange" or "ClientSupportsZipMode":
                    OcsControl.Boolean(field.Value);
                    break;
                case "ClientJoinRequestMetadata":
                    OcsControl.ValidateJoinMetadata(json);
                    break;
                case "ClientRequestMetadata":
                    OcsControl.ValidateRequestMetadata(json);
                    break;
                case "OCSSessionId":
                    requested = OcsControl.OptionalGuid(json, field.Name)?.ToString("D");
                    break;
                case "ReadOnlyScenarioType":
                    if (OcsControl.Optional(json, field.Name) is not null) throw new OcsUnsupportedException();
                    break;
                default: throw new OcsUnsupportedException();
            }
        }
        if (!formats.EnumerateArray().Any(f => f.ValueEquals("revStream"))) throw new OcsUnsupportedException();
        return requested;
    }

    private static void ValidateJoinFormats(JsonElement formats)
    {
        if (formats.ValueKind != JsonValueKind.Array || formats.GetArrayLength() > 16)
            throw new InvalidDataException("Invalid OCS format list.");
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (var format in formats.EnumerateArray())
            if (format.ValueKind != JsonValueKind.String || format.GetString() is not { Length: > 0 and <= 256 } name ||
                name.Any(char.IsControl) || !seen.Add(name))
                throw new InvalidDataException("Invalid OCS format.");
    }

    private static OcsReply Join(OcsRoom room, OcsTicket ticket, OfficeRealTimeAdmission admission,
        string client, bool existing, string? requested)
    {
        var head = admission.Control.Head;
        if (!CellBridgeDocumentService.SupportsOfficeCollaboration(head)) return new(501);
        var member = room.Join(head, ticket, client, requested, existing);
        if (member is null) return new(409);
        return new(200, new
        {
            SessionEndpointUrl = ticket.Endpoint,
            RequiredRequestHeaders = Array.Empty<string>(),
            SessionFormat = "revStream",
            ConnectedClientCount = room.Count,
            IsHostBlobsEnabled = false,
            IsMinimumHostBlobSizeAdvertised = false,
            SupportsZipMode = false,
        }, room.Id, member);
    }

    private async ValueTask<OcsReply> GetRevisionAsync(OcsRoom room, OfficeRealTimeAdmission admission,
        OcsTicket ticket, JsonElement json, CancellationToken ct)
    {
        ulong? requiredSerial = null;
        if (json.TryGetProperty("RequiredHostVersion", out var versions))
        {
            if (versions.ValueKind != JsonValueKind.Array || versions.GetArrayLength() != 1) return new(400);
            var version = versions[0];
            if (version.ValueKind != JsonValueKind.Object || version.GetPropertyCount() != 1 ||
                !version.TryGetProperty("CobaltBSN", out var bsn) || bsn.ValueKind != JsonValueKind.Number ||
                !bsn.TryGetUInt64(out var expected)) return new(400);
            requiredSerial = expected;
        }
        var from = OcsControl.ReadBase(json);
        var options = OcsBlobOptions.Parse(json);
        bool flush = false;
        OcsRevision? synchronize = null;
        foreach (var field in json.EnumerateObject())
        {
            switch (field.Name)
            {
                case "BaseRevisionId" or "BlobOptions" or "RequiredHostVersion":
                    break;
                case "ClientRequestMetadata":
                    OcsControl.ValidateRequestMetadata(json);
                    break;
                case "BaseFormat" or "RequestedFormat":
                    OcsControl.Format(field.Value);
                    break;
                case "RevisionStreamType":
                    if (OcsControl.Number(field.Value) != 0) return new(501);
                    break;
                case "ShouldSyncSoon":
                    OcsControl.Boolean(field.Value);
                    break;
                case "ForceHostSaveBeforeReturn":
                    flush |= OcsControl.Boolean(field.Value);
                    break;
                case "ForceSynchronizeIfConditions":
                    if (OcsControl.Optional(json, field.Name) is not { } condition) break;
                    if (OcsControl.Optional(condition, "OcsRevisionNotOnHost") is not { } target ||
                        condition.GetPropertyCount() != 1) return new(400);
                    synchronize = OcsControl.ReadRevision(target);
                    break;
                default: return new(501);
            }
        }
        var index = admission.Control.Partitions.FirstOrDefault(p => p.Kind == 0)?.Knowledge;
        if (index is null) return new(409);
        ulong serial = index.Value;
        if (requiredSerial is { } required && required != serial)
            return new(400) { FailureReason = "InvalidHostStateOnClient" };
        if (from is not null && (from.OCSSessionId != room.Id || from.SequenceNumber < 1 ||
            from.SequenceNumber > room.Sequence)) return new(409);
        if (synchronize is not null)
        {
            if (synchronize.OCSSessionId != room.Id || synchronize.SequenceNumber < 1 ||
                synchronize.SequenceNumber > room.Sequence) return new(409);
            flush |= synchronize.SequenceNumber > room.HostSequence;
        }
        if (flush && room.Pending is not null)
        {
            if (!await checkpoint.FlushAsync(room, ct)) return new(409);
            var current = await access.AuthorizeAsync(ticket, ct);
            if (current is null) return new(403);
            if (!room.Matches(current.Control.Head) ||
                current.Control.Partitions.FirstOrDefault(p => p.Kind == 0) is not { } partition) return new(409);
            serial = partition.Knowledge;
            admission = current;
        }
        await package.InitializeAsync(room, admission.Control.Head, ct);
        var items = room.Select(from?.SequenceNumber, out var overlay);
        return await package.ReadAsync(room, admission.Control.Head, items, options, new
        {
            RevisionContent = new { Items = items },
            NewRevisionId = room.Revision,
            RevisionContentFormat = overlay ? 1 : 2,
            RevisionFormat = "revStream",
            LastKnownHostState = room.HostState(serial),
        }, ct);
    }

    private static ValueTask RejectBlob(string name, int length, ReadOnlyMemory<byte> chunk, CancellationToken ct) =>
        throw new InvalidDataException("This operation does not accept blobs.");

    private static bool Header(HttpRequest request, string key, int maxLength, out string value)
    {
        value = "";
        if (!request.Headers.TryGetValue(key, out var values) || values.Count != 1 ||
            values[0] is not { Length: > 0 } text || text.Length > maxLength ||
            text.Any(c => c is < '!' or > '~' or ',')) return false;
        value = text;
        return true;
    }
}

internal static class OcsRegistration
{
    internal static void AddOfficeCollaboration(this IServiceCollection services)
    {
        services.AddDataProtection();
        services.TryAddSingleton<TimeProvider>(TimeProvider.System);
        services.AddSingleton<OcsAccess>();
        services.AddSingleton<IOfficeCollaborationPropertiesProvider>(sp => sp.GetRequiredService<OcsAccess>());
        services.AddSingleton<OcsEndpoint>();
        services.AddSingleton<OcsBlobBudget>();
        services.AddSingleton<OcsPackage>();
        services.AddSingleton<OcsCheckpoint>();
        services.AddSingleton<OcsUpdates>();
        services.AddSingleton<InMemoryOcsRoomStore>();
        services.AddSingleton<IOcsRoomStore>(sp => sp.GetRequiredService<InMemoryOcsRoomStore>());
        services.AddHostedService<OcsRoomMaintenance>();
    }

    internal static void MapOfficeCollaboration(this IEndpointRouteBuilder app)
    {
        if (!app.ServiceProvider.GetRequiredService<CellBridgeOptions>().EnableExperimentalOfficeCollaboration) return;
        if (!app.ServiceProvider.GetRequiredService<CellBridgeDocumentService>().SupportsOfficeRealTimeSnapshots)
            throw new NotSupportedException("Experimental Office collaboration requires stored grants or a versioned policy.");

        // Office authenticates this route with the document and session headers issued by CellBridge.
        app.MapPost(OcsAccess.Path, app.ServiceProvider.GetRequiredService<OcsEndpoint>().ExecuteAsync).AllowAnonymous();
    }
}
