using CellBridge.Client;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal sealed class OcsUpdates(OcsPackage package, OcsCheckpoint checkpoint, TimeProvider time)
{
    internal async ValueTask<OcsReply> ExecuteAsync(OcsRoom room, OfficeCollaborationAdmission admission,
        OcsTicket ticket, string participant, string client, OcsPipeCodec.ControlDocument control, OcsUpload upload,
        OcsFrameLimits limits, CancellationToken ct)
    {
        if (!ticket.CanWrite || !room.CanWrite(participant)) return new(403);
        if (!OcsCheckpoint.IsWriter(admission, client)) return new(409);
        var update = OcsUpdate.Parse(control, room.Format);
        var options = OcsBlobOptions.Parse(control.RootElement, update: true);
        var index = admission.Control.FileKnowledge;
        if (index is null || update.Base.OCSSessionId != room.Id || update.Base.SequenceNumber < 1 ||
            update.Base.SequenceNumber > room.Sequence) return new(409);

        if (upload.Blobs.Count != 0)
        {
            // Validate the envelope even for a replay or a stale base. The replay
            // fingerprint covers the dictionary, including each referenced blob ID.
            var referenced = new HashSet<string>(StringComparer.Ordinal);
            foreach (var change in update.Changes)
                if (change.Value is { } value) referenced.Add(value.BlobReference);
            if (!referenced.IsSupersetOf(upload.Blobs.Keys)) return new(400);
        }
        if (room.IsReplay(participant, update, out var accepted))
        {
            if (accepted == 0) return new(409);
            return Acknowledge(room, update, options, accepted, index.Value, true);
        }
        if (update.Changes.Length == 0 && upload.Blobs.Count == 0 && room.Sequence == update.Base.SequenceNumber)
            return new(200, new { });
        if (room.Sequence != update.Base.SequenceNumber)
            return await DeclineAsync(room, admission, update, options, index.Value, ct);
        if (!room.AcceptsClock(participant, update.Clock)) return new(409);
        var word = room.Word;
        if (room.Main.Count == 0 && word is null) return new(409);

        using var presentation = room.Presentation?.BeginEdit(
            update.Changes.Any(c => c.Value is null || !room.Main.ContainsKey(c.Key)));
        var main = new Dictionary<string, CompressedPackagePart?>(StringComparer.Ordinal);
        var alternate = new Dictionary<string, OcsStoredPart?>(StringComparer.Ordinal);
        var keys = new List<string>();
        int mainCount = room.Main.Count, altCount = room.Alternate.Count;
        long stored = room.AlternateBytes, expanded = room.ExpandedBytes;
        long validationBytes = 0;
        OcsRevisionMetadata? metadata = null;
        long? workbookRevision = null;
        foreach (var change in update.Changes)
        {
            ct.ThrowIfCancellationRequested();
            var key = change.Key;
            bool document = presentation is not null || key.StartsWith("main/", StringComparison.Ordinal);
            var prior = document ? null : room.Alternate.GetValueOrDefault(key);
            var existing = prior?.Value ?? (document || word is not null ? room.Main.GetValueOrDefault(key) : null);
            if (existing == change.Value)
            {
                if (existing is null) return new(400);
                continue;
            }

            keys.Add(key);
            if (word is not null && prior is null && existing is not null) mainCount--;
            if (prior is not null)
            {
                stored -= prior.Blob.ReservedBytes;
                expanded -= prior.ExpandedBytes;
                altCount--;
            }
            string path = room.Presentation?.HostName(key) ?? (document ? key[5..] : key);
            if (change.Value is not { } value)
            {
                if (presentation is not null && OcsPresentation.IsMetadata(key)) presentation.Record(key, null);
                if (document) { main.Add(path, null); mainCount--; }
                else alternate.Add(key, null);
                continue;
            }

            // PowerPoint can attach a merge hash to a part the client and host
            // already share. The ZIP bytes and the original ZIP fields must agree.
            if (presentation is not null && existing is not null && existing.BlobReference == value.BlobReference &&
                OcsZipAttributes.Decode(existing.Attributes, allowMergeHash: true) == change.Attributes)
                continue;

            var incoming = upload.Blobs.GetValueOrDefault(value.BlobReference);
            var staged = room.FindUpload(participant, value.BlobReference);
            if (staged is not null && incoming is not null && !staged.SameBytes(incoming)) return new(409);
            var blob = incoming ?? staged;
            if (blob is null && word is not null && key.StartsWith(OcsWord.Clock, StringComparison.Ordinal) &&
                room.FindClock(value.BlobReference) is { } clock)
            {
                upload.Borrow(clock);
                blob = clock;
            }
            if (blob is null && presentation is not null && OcsPresentation.IsMetadata(key))
                blob = presentation.FindMetadata(value, change.Attributes);
            if (blob is null) return new(400) { FailureReason = "BlobsMissing" };
            if (value.BlobSize != blob.Length) return new(400);
            var attr = change.Attributes;
            if (document)
            {
                if (existing is null) mainCount++;
                main.Add(path, new(attr.Method, blob.Blocks, attr.Crc32, attr.UncompressedBytes));
                if (presentation is not null && OcsPresentation.IsMetadata(key))
                    presentation.Record(key, new(value, blob, attr.UncompressedBytes));
                if (key == OcsRevisionMetadata.WorkbookPath)
                    workbookRevision = OcsRevisionMetadata.ReadSavedRevision(attr, blob, ct);
            }
            else
            {
                stored += blob.ReservedBytes;
                expanded += attr.UncompressedBytes;
                altCount++;
                validationBytes += attr.UncompressedBytes;
                if (validationBytes > OcsBlobBudget.MaxExpandedBytes) return new(413);
                var part = new OcsStoredPart(value, blob, attr.UncompressedBytes);
                if (word is null && OcsRevisionMetadata.ValidateAlternate(key, attr, blob, ct) is { } hint)
                    metadata = new(Math.Max(metadata?.Last ?? 0, hint.Last), hint.Saved ?? metadata?.Saved);
                alternate.Add(key, part);
            }
        }
        if (mainCount + altCount > OfficePackageValidation.MaxCollaborationEntries ||
            stored > OcsBlobBudget.MaxRoomBytes || expanded > OcsBlobBudget.MaxExpandedBytes) return new(413);

        var now = time.GetUtcNow();
        bool unchangedWordFile = false;
        if (word is not null && keys.Count > 0)
        {
            await word.EnsureSourceAsync(package, admission.Control.Head, ct);
            // Direct Word back to CellStorage if the binary change cannot be
            // represented in the host file. A 400 would tell Word to pull the
            // unchanged OCS revision and leave the edit only on the client.
            if (!word.TryPrepareUpdate(checked(room.Sequence + 1), room.Alternate, alternate, ct, out var projected))
            {
                if (room.ShouldReportWordCheckpoint(participant, update.Fingerprint))
                {
                    if (room.Pending)
                        return await SaveWordAsync(room, admission, ticket, client, index.Value,
                            serial => DeclineAsync(room, admission, update, options, serial, ct), limits, ct);
                    return await DeclineAsync(room, admission, update, options, index.Value, ct);
                }
                room.Leave(participant);
                return new(410) { ParticipantLeft = true };
            }
            // During continuous typing publish at most once per save interval.
            unchangedWordFile = projected is null;
            if (projected is not null)
            {
                room.CheckWordCheckpointBudget(stored, expanded, alternate);
                // Word can retry a declined edit with supported streams instead of leaving.
                // Publish that replacement before reporting the recovered revision.
                if (room.IsWordTransitionRetry(participant) || room.WordSaveDue(now, idle: false))
                    main.Add(OcsWord.DocumentPath, projected);
            }
        }

        if (main.Count != 0)
        {
            // The local view is provisional until the repository accepts the graph
            // and the room together. A lost race invalidates this host's cache.
            return await checkpoint.PublishAsync(room, admission, ticket, client, main, presentation, () =>
            {
                presentation?.Commit();
                room.Apply(participant, update, alternate, metadata, workbookRevision,
                    checked(admission.Control.Head.ContentVersion + 1), keys.ToArray());
                if (presentation is not null && main.ContainsKey(OcsPresentation.Manifest))
                    room.PreservePresentationManifest();
                if (word is not null) room.ApplyWordCheckpoint(room.ContentVersion);
            }, serial => ValueTask.FromResult(Acknowledge(room, update, options, room.Sequence, serial, false)), limits, ct);
        }
        room.Apply(participant, update, alternate, metadata, workbookRevision, null, keys.ToArray(), word is null ? null : now);
        if (unchangedWordFile) room.WordMatchesHost();
        return Acknowledge(room, update, options, room.Sequence, index.Value, false);
    }

    private async ValueTask<OcsReply> DeclineAsync(OcsRoom room, OfficeCollaborationAdmission admission,
        OcsUpdate update, OcsBlobOptions options, ulong serial, CancellationToken ct)
    {
        if (!update.ReturnContent)
            return new(200, new
            {
                ChangeAccepted = false,
                UpdateSkippedDueToReplay = false,
                ContainsChangeOnlyFromThisUpdate = new[] { false },
                NewRevisionId = room.Revision,
                LastKnownHostState = new[] { room.HostState(serial) },
            });
        var items = room.Select(update.Base.SequenceNumber, out var overlay);
        var reply = OcsPackage.Select(room, items, options, new
        {
            ChangeAccepted = false,
            UpdateSkippedDueToReplay = false,
            ContainsChangeOnlyFromThisUpdate = new[] { false },
            NewRevisionId = room.Revision,
            NewRevisionContent = new[] { new { Items = items } },
            NewRevisionContentFormat = overlay ? 1 : 2,
            RevisionFormat = room.Format,
            LastKnownHostState = new[] { room.HostState(serial) },
        }, ct);
        return await package.OpenAsync(reply, admission.Control.Head, ct);
    }

    internal async ValueTask<OcsReply> LeaveAsync(OcsRoom room, OfficeCollaborationAdmission admission,
        OcsTicket ticket, string participant, string client, OcsFrameLimits limits, CancellationToken ct)
    {
        var writer = room.CanWrite(participant);
        var index = admission.Control.FileKnowledge;
        if (index is null) return new(409);
        // Include the departure in the Word checkpoint's room change. A failed
        // publication discards this provisional state along with the save.
        room.Leave(participant);
        if (writer && room.Pending && room.Word is not null)
            return await SaveWordAsync(room, admission, ticket, client, index.Value,
                serial => ValueTask.FromResult(Left(serial)), limits, ct);
        if (writer && room.Pending && room.Count == 0) return new(409) { ParticipantLeft = true };
        return Left(index.Value);

        OcsReply Left(ulong serial) => new(200, new { LastKnownHostState = new[] { room.HostState(serial) } });
    }

    internal async ValueTask<OcsReply> SaveWordAsync(OcsRoom room, OfficeCollaborationAdmission admission,
        OcsTicket ticket, string client, ulong serial, Func<ulong, ValueTask<OcsReply>> createReply,
        OcsFrameLimits limits, CancellationToken ct)
    {
        if (!ticket.CanWrite || !OcsCheckpoint.IsWriter(admission, client)) return new(409);
        var word = room.Word!;
        await word.EnsureSourceAsync(package, admission.Control.Head, ct);
        var part = word.Prepare(room.Sequence, room.Alternate, null, ct);
        if (part is null)
        {
            room.WordMatchesHost();
            return await createReply(serial);
        }
        room.CheckWordCheckpointBudget(room.AlternateBytes, room.ExpandedBytes);
        return await checkpoint.PublishAsync(room, admission, ticket, client,
            new(StringComparer.Ordinal) { [OcsWord.DocumentPath] = part }, null,
            () => room.ApplyWordCheckpoint(checked(admission.Control.Head.ContentVersion + 1)), createReply, limits, ct);
    }

    private static OcsReply Acknowledge(OcsRoom room, OcsUpdate update, OcsBlobOptions options,
        long sequence, ulong serial, bool replay)
    {
        var control = new Dictionary<string, object>
        {
            ["ChangeAccepted"] = true,
            ["UpdateSkippedDueToReplay"] = replay,
            ["ContainsChangeOnlyFromThisUpdate"] = new[] { sequence == room.Sequence },
            ["NewRevisionId"] = new OcsRevision(sequence, room.Id),
            ["RevisionFormat"] = room.Format,
            ["LastKnownHostState"] = new[] { room.HostState(serial) },
        };
        if (update.ReturnContent)
        {
            var items = update.Changes.Select(c => new OcsItem(c.Key, c.Value is null ? null : [c.Value])).ToArray();
            control["NewRevisionContent"] = new[] { new { Items = items } };
            control["NewRevisionContentFormat"] = 1;
        }
        return room.Presentation is null ? new(200, control) : OcsPresentation.Acknowledge(control, options);
    }
}
