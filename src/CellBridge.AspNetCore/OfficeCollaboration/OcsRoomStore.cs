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
    ValueTask<OcsReply> ExecuteAsync(OcsCommand command, OcsFrameLimits limits, CancellationToken ct);
}

internal sealed class OcsRoomStore(OcsRoomRegistry registry, OcsAccess access, ICollaborationRepository repository,
    OcsPackage package, OcsUpdates updates, OcsBlobBudget budget, TimeProvider time) : IOcsRoomStore
{
    public async ValueTask<OcsReply> ExecuteAsync(OcsCommand command, OcsFrameLimits limits, CancellationToken ct)
    {
        var (operation, ticket, client, session, participant, _, control, _) = command;
        var json = control.RootElement;
        bool join = operation is "JOIN_SESSION" or "JOIN_EXISTING_SESSION";
        var offer = join ? ReadJoin(json, ticket.CanWrite) : null;
        bool existing = operation == "JOIN_EXISTING_SESSION" || offer?.Requested is not null;
        OcsManifest? manifest = null;
        DocumentHead? source = null;
        string? checkedIndex = null;
        (long Head, CollaborationCursor? Room)? rejected = null;
        bool retriedHeadMismatch = false;
        bool retriedManifest = false;
        int collisions = 0;
        try
        {
            while (true)
            {
                ct.ThrowIfCancellationRequested();
                if (collisions > 1)
                    await Task.Delay(Random.Shared.Next(1, Math.Min(collisions, 25) * 2), ct);
                using var lease = await registry.EnterAsync(ticket.ResourceId, ct);
                var room = lease.Room;
                OcsReply? reply = null;
                bool keep = false;
                try
                {
                    // Read the room before the authorization snapshot. Never expose a newer
                    // edit using a grant that predates a concurrent revocation.
                    var read = await repository.ReadCollaborationAsync(ticket.ResourceId, room.Cursor, ct);
                    var authorized = await access.AuthorizeAsync(ticket, ct);
                    if (authorized is null)
                    {
                        keep = true;
                        return new(403);
                    }
                    var head = authorized.Control.Head;
                    // Retry a concurrent write against its new state. A refusal at
                    // the same head and cursor cannot be resolved by another attempt.
                    if (rejected == (head.StateVersion, read.State?.Cursor)) return new(409);
                    if (read.State is { } stored && (stored.LifecycleGeneration != head.LifecycleGeneration ||
                        stored.ContentVersion != head.ContentVersion))
                    {
                        // A file publication raced these two reads. Re-select once.
                        if (retriedHeadMismatch) return new(409);
                        retriedHeadMismatch = true;
                        continue;
                    }
                    room.Refresh(read, budget, ct);
                    room.Expire(time.GetUtcNow());
                    if (offer is not null)
                    {
                        // Office may reuse a live ticket after a native save added
                        // content that this collaboration format cannot represent.
                        if (!existing && (room.IsEmpty || !room.Matches(head)) && checkedIndex != head.Package.ZipIndexSha256)
                        {
                            var eligible = package.CanOpenAsync(head, ct);
                            if (!eligible.IsCompleted)
                            {
                                // An uncached package check can involve storage I/O.
                                if (room.Modified) room.Clear();
                                keep = true;
                                lease.Dispose();
                                if (!await eligible) return new(501);
                                checkedIndex = head.Package.ZipIndexSha256;
                                continue;
                            }
                            if (!await eligible) return new(501);
                        }
                        reply = Join(room, ticket, authorized, client, existing, offer);
                    }
                    else
                    {
                        keep = !room.Modified;
                        if (room.IsEmpty || session != room.Id || !room.Matches(head)) return new(410);
                        if (!room.AdmitSession(command, time.GetUtcNow())) return new(409);
                        if (operation is "PUT_BLOBS" or "UPDATE" && (!ticket.CanWrite || !room.CanWrite(participant)))
                            return new(403);
                        keep = false;
                        bool leavingWithEdits = operation == "LEAVE_SESSION" && room.Format == OcsFormats.Word &&
                            room.Pending && room.CanWrite(participant);
                        if (room.Main.Count == 0 && room.Word is null && (leavingWithEdits ||
                            operation is not ("PUT_BLOBS" or "LEAVE_SESSION")))
                        {
                            if (manifest is null || !room.Matches(source!))
                            {
                                // The same live session can publish a checkpoint during this read.
                                if (manifest is not null && retriedManifest) return new(409);
                                // Read the immutable package outside the gate.
                                if (room.Modified) room.Clear();
                                keep = true;
                                lease.Dispose();
                                if (manifest is not null)
                                {
                                    manifest.Dispose();
                                    manifest = null;
                                    retriedManifest = true;
                                }
                                source = head;
                                manifest = await package.ReadManifestAsync(head, ct);
                                continue;
                            }
                            var selected = manifest;
                            manifest = null;
                            room.InstallManifest(selected);
                        }
                        reply = await ExecuteMemberAsync(room, authorized, command, limits, ct);
                    }

                    if (reply.Status != 200 && !reply.ParticipantLeft)
                    {
                        // A competing graph checkpoint or a join can move the room between
                        // preparation and commit. Retry only if the selected cursor changed.
                        if (room.ContentVersion != head.ContentVersion &&
                            (await repository.ReadCollaborationAsync(ticket.ResourceId, room.Cursor, ct)).State?.Cursor != room.Cursor)
                        {
                            collisions++;
                            continue;
                        }
                        keep = !room.Modified;
                        return reply;
                    }
                    if (room.Modified)
                    {
                        // A rejected join or ticket renewal must not leave the caller
                        // registered with a session proof it never received.
                        if (reply.Status == 200) reply.PrepareResponse(limits);
                        var change = room.PrepareChange();
                        if (!await repository.TryApplyCollaborationAsync(ticket.ResourceId, head.StateVersion, change, ct))
                        {
                            rejected = (head.StateVersion, change.Expected);
                            collisions++;
                            continue;
                        }
                        room.Committed(change);
                    }
                    keep = true;
                    return reply;
                }
                finally
                {
                    if (!keep)
                    {
                        room.Clear();
                        if (reply is not null) await reply.DisposeAsync();
                    }
                }
            }
        }
        finally { manifest?.Dispose(); }
    }

    private async ValueTask<OcsReply> ExecuteMemberAsync(OcsRoom room, OfficeRealTimeAdmission authorized,
        OcsCommand command, OcsFrameLimits limits, CancellationToken ct)
    {
        var (operation, ticket, client, session, participant, proof, control, upload) = command;
        var json = control.RootElement;
        var head = authorized.Control.Head;
        if (operation == "LEAVE_SESSION")
        {
            OcsControl.ValidateRequestMetadata(json);
            foreach (var field in json.EnumerateObject())
            {
                if (field.Name == "LastKnownHostStateRequired" ||
                    field.Name == "AwaitLockReleaseIfLast" && room.Format == OcsFormats.Word)
                    OcsControl.Boolean(field.Value);
                else if (!OcsControl.IsMetadata(field.Name)) return new(400);
            }
            return await updates.LeaveAsync(room, authorized, ticket, participant, client, limits, ct);
        }

        var rotated = proof == ticket.Id ? null : access.IssueSession(ticket, client, session, participant);
        if (rotated is not null && !room.TryRenew(participant, ticket,
            operation == "UPDATE" ? OcsUpdate.FingerprintOf(control) : null)) return new(409);
        var reply = operation switch
        {
            "PUT_BLOBS" => upload!.Matches(json) ? room.Stage(participant, upload, time.GetUtcNow()) : new OcsReply(400),
            "GET_BLOBS" => await GetBlobsAsync(room, head, json, ct),
            "GET_REVISION" => await GetRevisionAsync(room, authorized, command, limits, ct),
            "UPDATE" => await updates.ExecuteAsync(room, authorized, ticket, participant, client, control, upload!, limits, ct),
            _ => new OcsReply(501),
        };
        if (rotated is null || reply.Status != 200) return reply;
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

    private sealed record Offer(string? Requested, JsonElement Formats, bool ReadOnly);

    private static Offer ReadJoin(JsonElement json, bool canWrite)
    {
        bool readOnly = !canWrite;
        string? requested = null;
        foreach (var field in json.EnumerateObject())
        {
            switch (field.Name)
            {
                case "SupportedFormats" or "SupportedReadOnlyFormats":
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
                    if (OcsControl.OptionalScalar(json, field.Name) is { } scenario)
                    {
                        _ = OcsControl.Number(scenario);
                        readOnly = true;
                    }
                    break;
                default:
                    if (!OcsControl.IsMetadata(field.Name)) throw new OcsUnsupportedException();
                    break;
            }
        }
        var formats = readOnly && json.TryGetProperty("SupportedReadOnlyFormats", out var readers) &&
            readers.GetArrayLength() != 0 ? readers : OcsControl.Required(json, "SupportedFormats", JsonValueKind.Array);
        if (formats.GetArrayLength() == 0) throw new InvalidDataException("A supported OCS format is required.");
        return new(requested, formats, readOnly);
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
        string client, bool existing, Offer offer)
    {
        var (requested, formats, readOnly) = offer;
        var head = admission.Control.Head;
        bool active = !room.IsEmpty && room.Matches(head);
        if (existing && (!active || requested is not null && requested != room.Id)) return new(410);
        var format = active ? room.Format :
            head.Path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) ? OcsFormats.Word :
            !head.Path.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase) ? OcsFormats.Excel :
            Offers(OcsFormats.SlidesV2) ? OcsFormats.SlidesV2 : OcsFormats.SlidesV1;
        if (!Offers(format)) return new(501);
        var member = room.Join(head, ticket, client, requested, existing, format, readOnly);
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
        OcsCommand command, OcsFrameLimits limits, CancellationToken ct)
    {
        var json = command.Control.RootElement;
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
        if (room.Word is not null && room.Pending && room.CanWrite(command.Participant) &&
            (flush || room.WordSaveDue(time.GetUtcNow(), idle: true) && OcsCheckpoint.IsWriter(admission, command.Client)))
        {
            return await updates.SaveWordAsync(room, admission, command.Ticket, command.Client, serial, ReadRevisionAsync, limits, ct);
        }
        // A workbook needs the native main/ changes to publish a checkpoint.
        if (flush && room.Pending) return new(409);
        return await ReadRevisionAsync(serial);

        ValueTask<OcsReply> ReadRevisionAsync(ulong knowledge)
        {
            var items = room.Select(from?.SequenceNumber, out var overlay);
            return package.ReadAsync(room, admission.Control.Head, items, options, new
            {
                RevisionContent = new { Items = items },
                NewRevisionId = room.Revision,
                RevisionContentFormat = overlay ? 1 : 2,
                RevisionFormat = room.Format,
                LastKnownHostState = room.HostState(knowledge),
            }, ct);
        }
    }
}
