using System.Text.Json;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

// The endpoint owns the request frames until ExecuteAsync returns. A store can
// serialize the command for its room owner without exposing a mutable room or gate.
internal sealed record OcsCommand(string Operation, OcsTicket Ticket, string Client, string Session,
    string Participant, Guid ProofTicket, OcsPipeCodec.ControlDocument Control, OcsUpload? Upload);

internal interface IOcsRoomStore
{
    ValueTask<OcsReply> ExecuteAsync(OcsCommand command, CancellationToken ct);
}

internal sealed class InMemoryOcsRoomStore(OcsRoomRegistry registry, OcsAccess access,
    OcsPackage package, OcsUpdates updates, TimeProvider time) : IOcsRoomStore
{
    public async ValueTask<OcsReply> ExecuteAsync(OcsCommand command, CancellationToken ct)
    {
        var (operation, ticket, client, session, participant, proof, control, _) = command;
        var json = control.RootElement;
        bool join = operation is "JOIN_SESSION" or "JOIN_EXISTING_SESSION";
        string? requestedSession = join ? ReadJoin(json) : null;
        bool create = operation == "JOIN_SESSION" && requestedSession is null;
        OcsManifest? manifest = null;
        DocumentHead? source = null;
        try
        {
            while (true)
            {
                using var lease = await registry.EnterRoomAsync(ticket.ResourceId, create, ct);
                var authorized = await access.AuthorizeAsync(ticket, ct);
                if (authorized is null) return new(403);
                // A 410 tells Office to recover from the published host file.
                if (lease is null) return new(create ? 503 : 410);
                var room = lease.Room;
                if (join)
                    return Join(room, ticket, authorized, client, !create, requestedSession, json.GetProperty("SupportedFormats"));

                var head = authorized.Control.Head;
                if (room.IsEmpty || session != room.Id || !room.Matches(head)) return new(410);
                if (!room.IsMember(client, session, participant, proof, time.GetUtcNow())) return new(409);
                if (room.Main.Count == 0 && operation is not ("PUT_BLOBS" or "LEAVE_SESSION"))
                {
                    if (manifest is null)
                    {
                        // Cold hashing and presentation metadata reads run outside the gate.
                        // Recheck the participant, write grant and file version on reentry.
                        source = head;
                        lease.Dispose();
                        manifest = await package.ReadManifestAsync(head, ct);
                        continue;
                    }
                    if (!room.Matches(source!)) return new(410);
                    room.Main = manifest.Entries;
                    room.Presentation = manifest.Presentation;
                    manifest = null;
                }
                return await ExecuteMemberAsync(room, authorized, command, ct);
            }
        }
        finally { manifest?.Dispose(); }
    }

    private async ValueTask<OcsReply> ExecuteMemberAsync(OcsRoom room, OfficeRealTimeAdmission authorized,
        OcsCommand command, CancellationToken ct)
    {
        var (operation, ticket, client, session, participant, proof, control, upload) = command;
        var json = control.RootElement;
        var head = authorized.Control.Head;
        if (operation == "LEAVE_SESSION")
        {
            OcsControl.ValidateRequestMetadata(json);
            foreach (var field in json.EnumerateObject())
            {
                if (field.Name == "LastKnownHostStateRequired") OcsControl.Boolean(field.Value);
                else if (!OcsControl.IsMetadata(field.Name)) return new(400);
            }
            room.Leave(participant, time.GetUtcNow());
            if (room.Pending && room.Count == 0) return new(409);
            var index = authorized.Control.Partitions.FirstOrDefault(p => p.Kind == 0)?.Knowledge;
            if (index is null) return new(409);
            return new(200, new { LastKnownHostState = new[] { room.HostState(index.Value) } });
        }

        var rotated = proof == ticket.Id ? null : access.IssueSession(ticket, client, session, participant);
        var reply = operation switch
        {
            "PUT_BLOBS" => upload!.Matches(json) ? room.Stage(participant, upload, time.GetUtcNow()) : new OcsReply(400),
            "GET_BLOBS" => await GetBlobsAsync(room, head, json, ct),
            "GET_REVISION" => await GetRevisionAsync(room, authorized, json, ct),
            "UPDATE" => await updates.ExecuteAsync(room, authorized, ticket, participant, client, control, upload!, ct),
            _ => new OcsReply(501),
        };
        if (rotated is null || reply.Status != 200) return reply;
        room.Renew(participant, ticket);
        return reply with { SessionToken = rotated };
    }

    private async ValueTask<OcsReply> GetBlobsAsync(OcsRoom room, DocumentHead head, JsonElement json, CancellationToken ct)
    {
        if (!OcsControl.TryReadBlobIds(json, out var ids)) return new(400);
        var requested = new HashSet<string>(StringComparer.Ordinal);
        OcsBlobOptions.AddIds(requested, ids);
        if (requested.Count == 0) return new(400);
        return await package.ReadAsync(room, head, room.Select(null, out _), new(), new { }, ct, requested);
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
                default:
                    if (!OcsControl.IsMetadata(field.Name)) throw new OcsUnsupportedException();
                    break;
            }
        }
        return requested;
    }

    private static void ValidateJoinFormats(JsonElement formats)
    {
        if (formats.ValueKind != JsonValueKind.Array || formats.GetArrayLength() > 16)
            throw new InvalidDataException("Invalid OCS format list.");
        var seen = new HashSet<string>(StringComparer.Ordinal);
        // Office can append a feature list to each advertised format.
        foreach (var format in formats.EnumerateArray())
            if (format.ValueKind != JsonValueKind.String || format.GetString() is not { Length: > 0 and <= 2048 } name ||
                name.Any(char.IsControl) || !seen.Add(name))
                throw new InvalidDataException("Invalid OCS format.");
    }

    private static OcsReply Join(OcsRoom room, OcsTicket ticket, OfficeRealTimeAdmission admission,
        string client, bool existing, string? requested, JsonElement formats)
    {
        var head = admission.Control.Head;
        if (!CellBridgeDocumentService.SupportsOfficeCollaboration(head)) return new(501);
        bool active = !room.IsEmpty && room.Matches(head);
        if (existing && (!active || requested is not null && requested != room.Id)) return new(410);
        var format = active ? room.Format :
            !head.Path.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase) ? OcsFormats.Excel :
            Offers(OcsFormats.SlidesV2) ? OcsFormats.SlidesV2 : OcsFormats.SlidesV1;
        if (!Offers(format)) return new(501);
        var member = room.Join(head, ticket, client, requested, existing, format);
        if (member is null) return new(409);
        return new(200, new
        {
            SessionEndpointUrl = ticket.Endpoint,
            RequiredRequestHeaders = Array.Empty<string>(),
            SessionFormat = format,
            ConnectedClientCount = room.Count,
            IsHostBlobsEnabled = false,
            IsMinimumHostBlobSizeAdvertised = false,
            SupportsZipMode = false,
        }, room.Id, member);

        bool Offers(string value) => formats.EnumerateArray().Any(f => f.ValueEquals(value));
    }

    private async ValueTask<OcsReply> GetRevisionAsync(OcsRoom room, OfficeRealTimeAdmission admission,
        JsonElement json, CancellationToken ct)
    {
        ulong? requiredSerial = null;
        if (json.TryGetProperty("RequiredHostVersion", out var versions))
        {
            if (versions.ValueKind != JsonValueKind.Array || versions.GetArrayLength() > 16) return new(400);
            foreach (var version in versions.EnumerateArray())
            {
                if (version.ValueKind != JsonValueKind.Object || version.GetPropertyCount() == 0) return new(400);
                foreach (var property in version.EnumerateObject())
                {
                    if (property.Name is "WopiPlusSequenceNumber" or "ZipItSyncToken") continue;
                    if (property.Name != "CobaltBSN" || property.Value.ValueKind != JsonValueKind.Number ||
                        !property.Value.TryGetUInt64(out var expected) ||
                        requiredSerial is { } known && expected != known) return new(400);
                    requiredSerial = expected;
                }
            }
            // Only Cobalt knowledge identifies a CellBridge file version. Never attest
            // that an unrelated host's sequence or sync token matches this host.
            if (versions.GetArrayLength() != 0 && requiredSerial is null)
                return new(400) { FailureReason = "InvalidHostStateOnClient" };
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
                case "DesiredRevision":
                    if (OcsControl.OptionalScalar(json, field.Name) is { } desired &&
                        OcsControl.ReadRevision(desired) != room.Revision) return new(409);
                    break;
                case "ClientRequestMetadata":
                    OcsControl.ValidateRequestMetadata(json);
                    break;
                case "BaseFormat" or "RequestedFormat":
                    OcsControl.Format(field.Value, room.Format);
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
                    if (condition.ValueKind != JsonValueKind.Object) return new(400);
                    if (OcsControl.OptionalScalar(condition, "OcsRevisionNotOnHost") is { } target)
                        synchronize = OcsControl.ReadRevision(target);
                    break;
                default:
                    if (!OcsControl.IsMetadata(field.Name)) return new(501);
                    break;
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
        // Only a native checkpoint can publish the workbook.
        if (flush && room.Pending) return new(409);
        var items = room.Select(from?.SequenceNumber, out var overlay);
        return await package.ReadAsync(room, admission.Control.Head, items, options, new
        {
            RevisionContent = new { Items = items },
            NewRevisionId = room.Revision,
            RevisionContentFormat = overlay ? 1 : 2,
            RevisionFormat = room.Format,
            LastKnownHostState = room.HostState(serial),
        }, ct);
    }
}
