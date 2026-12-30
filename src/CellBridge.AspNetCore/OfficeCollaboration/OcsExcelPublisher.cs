using System.Xml;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

internal sealed class OcsExcelPublisher(StorageProvider provider, ICollaborationRepository repository,
    OcsRoomRegistry registry, OcsBlobBudget budget, TimeProvider time) : IExcelCollaborationPublisher
{
    public async ValueTask<ExcelCollaborationEdit?> PrepareAsync(DocumentControlRead control, Guid writer,
        ValidatedZipIndex previous, ValidatedZipIndex candidate, Func<ChunkMapStream> openWorkbook, CancellationToken ct)
    {
        if (writer == Guid.Empty || !control.Coordination.CoauthorClients.Any(c =>
            Guid.TryParse(c, out var client) && client == writer)) return null;

        var head = control.Head;
        try
        {
            var edit = await OcsExcelWorkbookEdit.ReadAsync(provider, head, previous, candidate, openWorkbook, ct);
            if (edit is null) return null;

            // An editor can join and save in one request. Allow Excel to finish its
            // initial GET_REVISION before replacing the version it opened. Never
            // hold a room lease, staging transaction or document guard while waiting.
            bool opening = (edit.Previous is not null || control.Coordination.CoauthorTransitionPending) &&
                control.Editors.Any(e => e.ClientId != writer && e.AsEditor && e.ExpiresUtc > control.UtcNow &&
                    e.Metadata.Count != 0);
            int waits = 0, collisions = 0;
            while (true)
            {
                bool awaitingFirstRead = false;
                // A projection needs only committed parts and members. The poll
                // view omits private staged uploads and past response pages.
                using (var reader = registry.OpenReader(head.ResourceId, ct))
                {
                    var after = reader.ReadCursor();
                    var read = repository is ICollaborationSnapshotRepository snapshots
                        ? (await snapshots.ReadCollaborationPollAsync(head.ResourceId, after, ct))?.Room
                        : await repository.ReadCollaborationAsync(head.ResourceId, after, ct);
                    if (read is null || read.State is { Pending: true }) return null;
                    if (read.State is not null)
                    {
                        if (!reader.TryRead(after, read, budget, ct, out var lease))
                        {
                            if (++collisions == 4) return null;
                            continue;
                        }
                        using (lease)
                        {
                            var room = lease.Room;
                            if (!room.Matches(head) || room.Format != OcsFormats.Excel) return null;
                            var now = time.GetUtcNow();
                            if (room.ActiveExcelWriter(control, writer, now, out awaitingFirstRead) is { } excel)
                                return room.PrepareExcelEdit(edit, excel, candidate.Entries.Length, budget, now, ct);
                        }
                    }
                }
                // A slow first dictionary can still be in flight after JOIN_SESSION.
                // Extend the wait only for a matching editor and a native pointer.
                int limit = awaitingFirstRead && edit.Previous is not null ? 6 : 3;
                if (!opening || waits >= limit) return null;
                int delay = waits switch { 0 => 75, 1 => 150, _ => 300 };
                waits++;
                await Task.Delay(TimeSpan.FromMilliseconds(delay), ct);
            }
        }
        catch (Exception error) when (error is OcsCapacityException or OcsUnsupportedException or XmlException)
        {
            // An unrecognized or over-budget edit takes the ordinary publication
            // path. The repository still checks for pending edits under its guard.
            return null;
        }
    }
}

internal sealed partial class OcsRoom
{
    private sealed record ExcelBaseline(long Sequence, DateTime? WriterJoinedUtc, long StateVersion);
    private long? excelBase;

    internal bool NeedsExcelBaseline(OcsCommand command, long stateVersion)
    {
        if (Format != OcsFormats.Excel || command.Operation != "GET_REVISION") return false;
        // A full read replaces the merge base after a projected edit. The
        // editor can also obtain or replace its lease without rejoining OCS.
        // Unchanged reads and overlays stay on the committed view.
        var member = members[command.Participant];
        if (member.Baseline is { } prior && (excelBase is null || prior.Sequence > excelBase) &&
            (!member.CanWrite || prior.StateVersion == stateVersion)) return false;
        return !IsOverlay(OcsControl.ReadBase(command.Control.RootElement)?.SequenceNumber);
    }

    internal void RecordExcelBaseline(string participant, DateTime? joined, long stateVersion)
    {
        var member = members[participant];
        var baseline = new ExcelBaseline(Sequence, joined, stateVersion);
        if (member.Baseline == baseline) return;
        member.Baseline = baseline;
        RecordMember(participant);
    }

    internal Guid? ActiveExcelWriter(DocumentControlRead control, Guid writer, DateTimeOffset now,
        out bool awaitingFirstRead)
    {
        awaitingFirstRead = false;
        foreach (var member in members.Values)
        {
            if (!member.CanWrite || member.Expires <= now ||
                !Guid.TryParse(member.ClientId, out var client) || client == writer) continue;
            var editor = control.Editors.FirstOrDefault(e => e.ClientId == client && e.AsEditor &&
                e.ExpiresUtc > control.UtcNow);
            if (editor is null || !control.Coordination.CoauthorClients.Any(c =>
                Guid.TryParse(c, out var id) && id == client)) continue;
            if (member.Baseline?.WriterJoinedUtc == editor.JoinedUtc) return client;
            if (member.Baseline is null && editor.Metadata.Count > 0) awaitingFirstRead = true;
        }
        return null;
    }

    internal ExcelCollaborationEdit? PrepareExcelEdit(OcsExcelWorkbookEdit edit, Guid excel, int mainCount,
        OcsBlobBudget budget, DateTimeOffset now, CancellationToken ct)
    {
        // A newly opened copy of a client-written file has no native pointer.
        // Never feed that copy a stream anchored to another client's open file.
        var start = edit.Previous is not null ? Sequence : excelBase;
        if (Pending || Cursor is null || Format != OcsFormats.Excel) return null;
        // The writer fetched the workbook, but without a native pointer there
        // is no safe revision stream to append. Keep the ordinary file refresh.
        if (start is null) return Alternate.Count == 0 ? new(excel) : null;
        if (members.Values.Any(m => m.Expires > now && (m.Baseline is null || m.Baseline.Sequence > start)))
            return null;

        var parts = OcsExcelRevisionParts.Create(edit, this, budget, now, ct);
        if (parts is null) return null;
        bool transfer = false;
        try
        {
            long bytes = AlternateBytes, expanded = ExpandedBytes;
            int count = mainCount + Alternate.Count;
            foreach (var (key, part) in parts.Entries)
            {
                if (Alternate.TryGetValue(key, out var prior))
                {
                    bytes -= prior.Blob.ReservedBytes;
                    expanded -= prior.ExpandedBytes;
                }
                else count++;
                bytes += part.Blob.ReservedBytes;
                expanded += part.ExpandedBytes;
            }
            if (count > OfficePackageValidation.MaxCollaborationEntries || bytes > OcsBlobBudget.MaxRoomBytes ||
                expanded > OcsBlobBudget.MaxExpandedBytes) return null;

            // Journal just the new pages. The live room remains untouched until
            // storage accepts both the file and this exact cursor in one commit.
            var draft = new OcsRoom
            {
                Cursor = Cursor, Id = Id, Generation = Generation, ContentVersion = checked(ContentVersion + 1),
                Format = Format, path = path, policy = policy, excelBase = start,
                Sequence = checked(Sequence + 1), HostSequence = checked(Sequence + 1),
                lastRevision = parts.Last, indexSavedRevision = parts.Saved,
            };
            foreach (var pair in history) draft.history.Add(pair.Key, pair.Value);
            foreach (var (key, part) in parts.Entries) draft.RecordAlternate(key, part);
            // Existing peers consume the revision stream. Sending the replacement
            // workbook as a second edit would discard their runtime merge base.
            // Full dictionary reads load main/ from the new validated ZIP index.
            draft.RecordDelta(parts.Entries.Keys.ToArray());
            draft.RecordSession();
            var change = draft.PrepareChange(deadlines.Max.Expires.UtcDateTime);
            transfer = true;
            return new(excel, change, parts);
        }
        finally
        {
            if (!transfer) parts.Dispose();
        }
    }
}
