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
            for (int attempt = 0; ; attempt++)
            {
                if (attempt != 0) await Task.Delay(TimeSpan.FromMilliseconds(75 << (attempt - 1)), ct);
                using var lease = await registry.EnterAsync(head.ResourceId, ct);
                var room = lease.Room;
                var read = await repository.ReadCollaborationAsync(head.ResourceId, room.Cursor, ct);
                if (read.State is { Pending: true }) return null;
                try { lease.Refresh(read, budget, ct); }
                catch
                {
                    room.Clear();
                    throw;
                }
                if (!room.IsEmpty && (!room.Matches(head) || room.Format != OcsFormats.Excel)) return null;
                var now = time.GetUtcNow();
                if (room.ActiveExcelWriter(control, writer, now) is { } excel)
                    return room.PrepareExcelEdit(edit, excel, candidate.Entries.Length, budget, now, ct);
                if (!opening || attempt == 3) return null;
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
    private sealed record ExcelBaseline(long Sequence, DateTime? WriterJoinedUtc);
    private long? excelBase;

    internal bool NeedsExcelBaseline(OcsCommand command)
    {
        if (Format != OcsFormats.Excel || command.Operation != "GET_REVISION") return false;
        // A full read after a projected edit replaces the original merge base.
        // Repeated reads of the same workbook and ordinary overlays stay on the
        // committed view even when a checkpoint is stalled on the writer.
        var prior = members[command.Participant].Baseline;
        if (prior is not null && (excelBase is null || prior.Sequence > excelBase)) return false;
        return !IsOverlay(OcsControl.ReadBase(command.Control.RootElement)?.SequenceNumber);
    }

    internal void RecordExcelBaseline(string participant, DateTime? joined)
    {
        var member = members[participant];
        var baseline = new ExcelBaseline(Sequence, joined);
        if (member.Baseline == baseline) return;
        member.Baseline = baseline;
        RecordMember(participant);
    }

    internal Guid? ActiveExcelWriter(DocumentControlRead control, Guid writer, DateTimeOffset now)
    {
        foreach (var member in members.Values)
        {
            if (member.Baseline?.WriterJoinedUtc is not { } joined || member.Expires <= now ||
                !Guid.TryParse(member.ClientId, out var client) || client == writer) continue;
            if (control.Editors.Any(e => e.ClientId == client && e.AsEditor && e.JoinedUtc == joined &&
                e.ExpiresUtc > control.UtcNow) && control.Coordination.CoauthorClients.Any(c =>
                Guid.TryParse(c, out var id) && id == client)) return client;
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
