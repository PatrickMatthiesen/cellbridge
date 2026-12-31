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

internal sealed record OcsReply(int Status, object? Control = null, string? Session = null, string? Participant = null) : IAsyncDisposable
{
    internal IReadOnlyList<OcsBlobSource> Blobs { get; init; } = [];
    internal OcsReadLease? Lease { get; init; }
    internal string? FailureReason { get; init; }
    internal string? SessionToken { get; init; }
    internal bool ParticipantLeft { get; init; }
    internal OcsResponseControl? EncodedControl { get; private set; }
    internal long ContentLength { get; private set; }

    public ValueTask DisposeAsync()
    {
        EncodedControl?.Dispose();
        return Lease?.DisposeAsync() ?? ValueTask.CompletedTask;
    }

    internal OcsResponseControl PrepareResponse(OcsFrameLimits limits)
    {
        if (EncodedControl is not null) return EncodedControl;
        int maxControlBytes = Math.Clamp(limits.MaxMessageBytes - 2 * OcsFrameHeader.Length, 0, 4 * 1024 * 1024);
        OcsResponseControl? control = null;
        try
        {
            control = OcsResponseControl.Serialize(Control!, maxControlBytes);
            ContentLength = OcsPipeCodec.MeasureResponse(control.Length, Blobs, limits);
            EncodedControl = control;
            return control;
        }
        catch (InvalidDataException)
        {
            control?.Dispose();
            throw new OcsCapacityException();
        }
    }
}

internal sealed class OcsEndpoint(OcsAccess access, CellBridgeOptions options, IOcsRoomStore rooms, OcsBlobBudget budget,
    ILogger<OcsEndpoint> logger)
{
    internal const string MediaType = "ocs/framejson";

    private readonly OcsFrameLimits limits = new(checked((int)options.MaxRequestBytes), 4096, 256, checked((int)options.MaxRequestBytes));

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
        bool sending = false;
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
            Guid proofTicket = default;
            if (!join && (!Header(request, "MOCSI-SessionID", 128, out session) ||
                !Header(request, "MOCSI-ClientSessionID", 128, out participant) ||
                !Header(request, "MOCSI-SessionToken", 512, out var token) ||
                !access.TryReadSession(ticket, client, session, participant, token, out proofTicket)))
            {
                response.StatusCode = 401;
                return;
            }
            var feature = context.Features.Get<IHttpMaxRequestBodySizeFeature>();
            if (feature is { IsReadOnly: false }) feature.MaxRequestBodySize = options.MaxRequestBytes;
            using var upload = operation is "PUT_BLOBS" or "UPDATE" ? new OcsUpload(budget) : null;
            using var control = await OcsPipeCodec.ReadAsync(request.BodyReader,
                upload is null ? RejectBlob : upload.ReceiveAsync, limits, 64 * 1024, ct);
            await using var reply = await rooms.ExecuteAsync(new(operation, ticket, client, session, participant, proofTicket,
                control, upload), limits, ct);
            var bytes = reply.Status == 200 ? reply.PrepareResponse(limits) : null;
            logger.LogDebug("Office collaboration {Operation} for {ResourceId} received {FieldCount} control fields and returned {Status} with {BlobCount} blobs.",
                operation, ticket.ResourceId, control.RootElement.GetPropertyCount(), reply.Status, reply.Blobs.Count);
            response.StatusCode = reply.Status;
            if (reply.FailureReason is { } reason) response.Headers["MOCSI-BadRequestFailureReason"] = reason;
            if (bytes is null) return;
            sending = true;
            response.ContentLength = reply.ContentLength;
            response.ContentType = MediaType;
            if (reply.SessionToken is { } rotated) response.Headers["MOCSI-SessionToken"] = rotated;
            if (reply.Session is { } id && reply.Participant is { } member)
            {
                response.Headers["MOCSI-SessionToken"] = access.IssueSession(ticket, client, id, member);
                response.Headers["MOCSI-SessionID"] = id;
                response.Headers["MOCSI-ClientSessionID"] = member;
            }
            if (access.NeedsRefresh(ticket))
            {
                response.Headers["RenewAccessTokenSoon"] = "True";
                response.Headers["MinimumAccessTokenExpiryInSeconds"] = "60";
            }
            await OcsPipeCodec.WriteAsync(response.BodyWriter, bytes, reply.Blobs, limits, ct);
        }
        catch (BadHttpRequestException error) { Fail(error.StatusCode); }
        catch (Exception error) when (error is JsonException or InvalidDataException or FormatException or System.Xml.XmlException)
        { Fail(sending ? 500 : 400); }
        catch (UnauthorizedAccessException) { Fail(403); }
        catch (OcsCapacityException) { Fail(413); }
        catch (OcsUnsupportedException) { Fail(501); }
        catch (OcsWordUnsupportedFeatureException) { Fail(501); }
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
            response.Headers.Remove("RenewAccessTokenSoon");
            response.Headers.Remove("MinimumAccessTokenExpiryInSeconds");
            response.Headers.Remove("MOCSI-SessionToken");
            response.Headers.Remove("MOCSI-SessionID");
            response.Headers.Remove("MOCSI-ClientSessionID");
            response.Headers.Remove("MOCSI-BadRequestFailureReason");
            response.StatusCode = status;
        }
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
        services.AddSingleton(sp => new OcsBlobBudget(sp.GetRequiredService<OcsRoomRegistry>()));
        services.AddSingleton<OcsPackage>();
        services.AddSingleton<OcsCheckpoint>();
        services.AddSingleton<OcsUpdates>();
        services.AddSingleton<OcsWordDownload>();
        services.AddSingleton<OcsRoomRegistry>();
        services.AddSingleton<IOcsRoomStore, OcsRoomStore>();
        services.AddHostedService<OcsRoomMaintenance>();
    }

    internal static void MapOfficeCollaboration(this IEndpointRouteBuilder app)
    {
        if (app.ServiceProvider.GetService<OcsEndpoint>() is not { } endpoint) return;

        // Office authenticates this route with the document and session headers issued by CellBridge.
        app.MapPost(OcsAccess.Path, endpoint.ExecuteAsync).AllowAnonymous();
    }
}
