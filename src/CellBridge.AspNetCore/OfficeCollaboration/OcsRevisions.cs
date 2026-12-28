using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

internal sealed record OcsPendingSave(OcsTicket Ticket, string Client, DateTimeOffset Due);

internal sealed partial class OcsRoom
{
    // Old overlays need only the changed names. The latest values and all deletions can be resolved
    // under this room's gate, and a client older than the history receives the current dictionary.
    private const int MaxHistory = 64;
    private const int MaxHistoryKeys = 4096;
    private sealed record Delta(long Sequence, string Participant, string RequestId, string Fingerprint,
        string[] ChangedKeys, long LastRevision);

    private readonly Queue<Delta> history = new();
    internal Dictionary<string, OcsValue> Main { get; set; } = new(StringComparer.Ordinal);
    internal Dictionary<string, OcsLogBlob> Alternate { get; private set; } = new(StringComparer.Ordinal);
    internal OcsExcelLog? Log { get; private set; }
    internal OcsPendingSave? Pending { get; private set; }
    internal Guid? VerifiedSheet { get; set; }
    internal long HostSequence { get; private set; }
    internal OcsRevision Revision => new(Sequence, Id);

    internal OcsKnownState HostState(ulong serial)
    {
        var saved = new OcsRevision(HostSequence, Id);
        return new(OcsHostVersion.Encode(serial), saved, [saved]);
    }

    internal List<OcsItem> Select(long? from, out bool overlay)
    {
        overlay = from == Sequence || from.HasValue && history.TryPeek(out var oldest) && from >= oldest.Sequence - 1;
        if (!overlay)
        {
            var full = new List<OcsItem>(Main.Count + Alternate.Count);
            foreach (var (key, value) in Main) full.Add(new(key, [value]));
            foreach (var (key, log) in Alternate) full.Add(new(key, [log.Value]));
            return full;
        }

        if (from == Sequence) return [];
        var keys = new HashSet<string>(StringComparer.Ordinal);
        foreach (var delta in history)
            if (delta.Sequence > from) keys.UnionWith(delta.ChangedKeys);
        var items = new List<OcsItem>(keys.Count);
        foreach (var key in keys)
        {
            var value = Main.GetValueOrDefault(key) ?? Alternate.GetValueOrDefault(key)?.Value;
            items.Add(new(key, value is null ? null : [value]));
        }
        return items;
    }

    internal bool IsReplay(string participant, OcsUpdate update, out long sequence)
    {
        sequence = 0;
        foreach (var delta in history)
        {
            if (delta.Participant != participant || delta.RequestId != update.RequestId) continue;
            if (delta.Fingerprint == update.Fingerprint) sequence = delta.Sequence;
            return true;
        }
        return false;
    }

    internal bool AcceptsClock(string participant, OcsClock? clock) =>
        members[participant].Clock is not { } last || clock is not null &&
        clock.Prefix == last.Prefix && clock.Client == last.Client && clock.Value > last.Value;

    internal OcsBlob? FindUpload(string participant, string id) => members[participant].Staged.GetValueOrDefault(id);

    internal void Apply(string participant, OcsUpdate update, Dictionary<string, OcsLogBlob> alternate,
        OcsExcelLog? log, DocumentHead? published, string[] changedKeys, OcsTicket ticket, DateTimeOffset now)
    {
        Sequence++;
        if (published is not null)
        {
            VerifiedSheet = null;
            ContentVersion = published.ContentVersion;
            if (log is null || log.LastRevision == log.SavedRevision) HostSequence = Sequence;
            else
                foreach (var delta in history)
                    if (delta.LastRevision <= log.SavedRevision && delta.Sequence > HostSequence)
                        HostSequence = delta.Sequence;
            foreach (var change in update.Changes)
            {
                if (!change.Key.StartsWith("main/", StringComparison.Ordinal)) continue;
                if (change.Value is null) Main.Remove(change.Key);
                else Main[change.Key] = change.Value;
            }
        }

        foreach (var part in alternate.Values) part.Blob.Retain();
        foreach (var part in Alternate.Values) part.Blob.Dispose();
        Alternate = alternate;
        Log = log;
        var member = members[participant];
        if (log is not null && log.LastRevision > log.SavedRevision)
        {
            var due = Pending?.Due ?? now.AddMinutes(1);
            var beforeExpiry = ticket.ExpiresUtc.AddSeconds(-15);
            Pending = new(ticket, member.ClientId, due < beforeExpiry ? due : beforeExpiry);
        }
        else Pending = null;
        member.Clock = update.Clock;
        foreach (var change in update.Changes)
        {
            if (change.Value is not { } value || !member.Staged.Remove(value.BlobReference, out var blob)) continue;
            stagedBytes -= blob.ReservedBytes;
            stagedCount--;
            blob.Dispose();
        }
        Record(new(Sequence, participant, update.RequestId, update.Fingerprint, changedKeys, log?.LastRevision ?? 0));
    }

    internal void FinishCheckpoint(DocumentHead head, Dictionary<string, OcsValue> main, OcsLogBlob index)
    {
        var log = Log!;
        var keys = new List<string> { OcsExcelLog.IndexPath };
        foreach (var (key, value) in main)
            if (value != Main.GetValueOrDefault(key)) keys.Add(key);
        foreach (var key in Main.Keys)
            if (!main.ContainsKey(key)) keys.Add(key);
        Main = main;
        Alternate[OcsExcelLog.IndexPath].Blob.Dispose();
        Alternate[OcsExcelLog.IndexPath] = index with { Blob = index.Blob.Retain() };
        Log = log with { SavedRevision = log.LastRevision };
        Pending = null;
        VerifiedSheet = null;
        ContentVersion = head.ContentVersion;
        HostSequence = ++Sequence;
        Record(new(Sequence, "", "", "", keys.ToArray(), log.LastRevision));
    }

    private void Record(Delta delta)
    {
        history.Enqueue(delta);
        while (history.Count > MaxHistory || history.Sum(d => d.ChangedKeys.Length) > MaxHistoryKeys)
            history.Dequeue();
    }
}
