using CellBridge.Client;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal sealed class OcsUpdates(OcsPackage package, OcsCheckpoint checkpoint, OcsAccess access, TimeProvider time)
{
    internal async ValueTask<OcsReply> ExecuteAsync(OcsRoom room, OfficeRealTimeAdmission admission,
        OcsTicket ticket, string participant, string client, OcsPipeCodec.ControlDocument control, OcsUpload upload,
        CancellationToken ct)
    {
        if (!OcsCheckpoint.IsWriter(admission, client)) return new(409);
        var update = OcsUpdate.Parse(control);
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
            return Acknowledge(room, update, accepted, index.Value, true);
        }
        if (update.Changes.Length == 0 && upload.Blobs.Count == 0 && room.Sequence == update.Base.SequenceNumber)
            return new(200, new { });
        if (room.Sequence != update.Base.SequenceNumber)
        {
            if (!update.ReturnContent) return new(409);
            var items = room.Select(update.Base.SequenceNumber, out var overlay);
            return await package.ReadAsync(room, admission.Control.Head, items, options, new
            {
                ChangeAccepted = false,
                UpdateSkippedDueToReplay = false,
                ContainsChangeOnlyFromThisUpdate = new[] { false },
                NewRevisionId = room.Revision,
                NewRevisionContent = new[] { new { Items = items } },
                NewRevisionContentFormat = overlay ? 1 : 2,
                RevisionFormat = "revStream",
                LastKnownHostState = new[] { room.HostState(index.Value) },
            }, ct);
        }
        if (!room.AcceptsClock(participant, update.Clock)) return new(409);
        if (room.Main.Count == 0) return new(409);

        var main = new Dictionary<string, CompressedPackagePart?>(StringComparer.Ordinal);
        var alternate = new Dictionary<string, OcsLogBlob>(room.Alternate, StringComparer.Ordinal);
        var keys = new List<string>();
        bool logChanged = false;
        OcsLogPart? workbook = null;
        int mainCount = room.Main.Count;
        foreach (var change in update.Changes)
        {
            ct.ThrowIfCancellationRequested();
            var key = change.Key;
            bool document = key.StartsWith("main/", StringComparison.Ordinal);
            var existing = document ? room.Main.GetValueOrDefault(key) : alternate.GetValueOrDefault(key)?.Value;
            if (existing == change.Value)
            {
                if (existing is null) return new(400);
                continue;
            }

            keys.Add(key);
            logChanged |= !document;
            if (change.Value is null)
            {
                if (document) { main.Add(key[5..], null); mainCount--; }
                else alternate.Remove(key);
                continue;
            }

            var value = change.Value;
            var incoming = upload.Blobs.GetValueOrDefault(value.BlobReference);
            var staged = room.FindUpload(participant, value.BlobReference);
            if (staged is not null && incoming is not null && !staged.SameBytes(incoming)) return new(409);
            var blob = incoming ?? staged;
            if (blob is null) return new(400) { FailureReason = "BlobsMissing" };
            if (value.BlobSize != blob.Length) return new(400);
            if (document)
            {
                if (existing is null) mainCount++;
                var attr = change.Attributes;
                main.Add(key[5..], new(attr.Method, blob.Blocks, attr.Crc32, attr.UncompressedBytes));
                if (key == "main/xl/workbook.xml") workbook = new(attr, blob.OpenRead);
            }
            else alternate[key] = new(value, blob);
        }
        if (mainCount + alternate.Count > 4094) return new(400);
        if (keys.Count == 0) return new(200, new { });

        var log = room.Log;
        if (logChanged)
        {
            var parts = alternate.ToDictionary(p => p.Key, p => new OcsLogPart(
                OcsZipAttributes.Decode(p.Value.Value.Attributes), p.Value.Blob.OpenRead), StringComparer.Ordinal);
            log = OcsExcelLog.Read(parts, ct);
            if (room.Log is { } previous && !log.Extends(previous)) return new(409);
        }

        var head = admission.Control.Head;
        bool save = main.Count != 0;
        if (log is not null)
        {
            if (room.Log is null && !log.StartsAt(await package.ReadWorkbookRevisionAsync(head, ct))) return new(409);
            if (!save && log.SavedRevision != (room.Log?.SavedRevision ?? log.LoadedFrom?.Revision ?? 0)) return new(409);
            if (save && (workbook is null || !log.SavedIn(OcsExcelLog.ReadWorkbookRevision(workbook, ct)))) return new(409);
            if (!save && log.LastRevision > log.SavedRevision && !await checkpoint.CanProjectAsync(room, head, log, ct))
                return new(501);
        }
        if (save)
        {
            var published = await checkpoint.PublishAsync(admission, ticket, client, main, log, ct);
            if (published is null) return new(409);
            head = published;
        }
        room.Apply(participant, update, alternate, log, save ? head : null, keys.ToArray(), ticket, time.GetUtcNow());
        if (save)
        {
            var current = await access.AuthorizeAsync(ticket, ct);
            if (current is null) return new(403);
            index = current.Control.Partitions.FirstOrDefault(p => p.Kind == 0)?.Knowledge;
            if (index is null || !room.Matches(current.Control.Head)) return new(409);
        }
        return Acknowledge(room, update, room.Sequence, index.Value, false);
    }

    private static OcsReply Acknowledge(OcsRoom room, OcsUpdate update, long sequence, ulong serial, bool replay) =>
        new(200, new
        {
            ChangeAccepted = true,
            UpdateSkippedDueToReplay = replay,
            ContainsChangeOnlyFromThisUpdate = new[] { true },
            NewRevisionId = new OcsRevision(sequence, room.Id),
            NewRevisionContent = new[] { new { Items = update.Changes.Select(c =>
                new OcsItem(c.Key, c.Value is null ? null : [c.Value])).ToArray() } },
            NewRevisionContentFormat = 1,
            RevisionFormat = "revStream",
            LastKnownHostState = new[] { room.HostState(serial) },
        });
}
