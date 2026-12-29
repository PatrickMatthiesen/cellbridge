using CellBridge.Client;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal sealed class OcsUpdates(OcsPackage package, OcsCheckpoint checkpoint)
{
    internal async ValueTask<OcsReply> ExecuteAsync(OcsRoom room, OfficeRealTimeAdmission admission,
        OcsTicket ticket, string participant, string client, OcsPipeCodec.ControlDocument control, OcsUpload upload,
        CancellationToken ct)
    {
        if (!OcsCheckpoint.IsWriter(admission, client)) return new(409);
        var update = OcsUpdate.Parse(control, room.Format);
        var options = OcsBlobOptions.Parse(control.RootElement, update: true);
        var index = admission.Control.Partitions.FirstOrDefault(p => p.Kind == 0)?.Knowledge;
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
        {
            if (!update.ReturnContent)
                return new(200, new
                {
                    ChangeAccepted = false,
                    UpdateSkippedDueToReplay = false,
                    ContainsChangeOnlyFromThisUpdate = new[] { false },
                    NewRevisionId = room.Revision,
                    LastKnownHostState = new[] { room.HostState(index.Value) },
                });
            var items = room.Select(update.Base.SequenceNumber, out var overlay);
            return await package.ReadAsync(room, admission.Control.Head, items, options, new
            {
                ChangeAccepted = false,
                UpdateSkippedDueToReplay = false,
                ContainsChangeOnlyFromThisUpdate = new[] { false },
                NewRevisionId = room.Revision,
                NewRevisionContent = new[] { new { Items = items } },
                NewRevisionContentFormat = overlay ? 1 : 2,
                RevisionFormat = room.Format,
                LastKnownHostState = new[] { room.HostState(index.Value) },
            }, ct);
        }
        if (!room.AcceptsClock(participant, update.Clock)) return new(409);
        if (room.Main.Count == 0) return new(409);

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
            var existing = document ? room.Main.GetValueOrDefault(key) : prior?.Value;
            if (existing == change.Value)
            {
                if (existing is null) return new(400);
                continue;
            }

            keys.Add(key);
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
                if (key == "main/xl/workbook.xml")
                    workbookRevision = OcsRevisionMetadata.ReadSavedRevision(attr, blob, ct);
            }
            else
            {
                stored += blob.ReservedBytes;
                expanded += attr.UncompressedBytes;
                altCount++;
                validationBytes += attr.UncompressedBytes;
                if (validationBytes > OcsBlobBudget.MaxExpandedBytes) return new(413);
                var hint = OcsRevisionMetadata.ValidateAlternate(key, attr, blob, ct);
                if (key == OcsRevisionMetadata.IndexPath) metadata = hint;
                alternate.Add(key, new(value, blob, attr.UncompressedBytes));
            }
        }
        if (mainCount + altCount > OfficePackageValidation.MaxCollaborationEntries ||
            stored > OcsBlobBudget.MaxRoomBytes || expanded > OcsBlobBudget.MaxExpandedBytes) return new(413);

        AcceptedSave? receipt = null;
        if (main.Count != 0)
        {
            receipt = await checkpoint.PublishAsync(admission, ticket, client, main, presentation, ct);
            if (receipt is null) return new(409);
            presentation?.Commit();
        }
        room.Apply(participant, update, alternate, metadata, workbookRevision, receipt?.ContentVersion, keys.ToArray());
        return Acknowledge(room, update, options, room.Sequence, receipt?.FileKnowledge ?? index.Value, false);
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
