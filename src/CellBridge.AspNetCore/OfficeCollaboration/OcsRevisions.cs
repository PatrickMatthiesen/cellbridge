using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal sealed partial class OcsRoom
{
    // Old overlays need only the changed names. The latest values and all deletions can be resolved
    // under this room's gate, and a client older than the history receives the current dictionary.
    private const int MaxHistory = 64;
    private const int MaxHistoryKeys = 4096;
    private sealed record Delta(long Sequence, string[] ChangedKeys, long? LastRevision);
    private sealed record Receipt(string Participant, string RequestId, string Fingerprint, long Sequence);
    private readonly Queue<Receipt> receipts = new();

    private readonly Queue<Delta> history = new();
    internal Dictionary<string, OcsValue> Main { get; set; } = new(StringComparer.Ordinal);
    internal OcsPresentation? Presentation { get; set; }
    internal Dictionary<string, OcsStoredPart> Alternate { get; } = new(StringComparer.Ordinal);
    internal int AlternateBytes { get; private set; }
    internal long ExpandedBytes { get; private set; }
    private long? lastRevision;
    internal bool Pending => Sequence > HostSequence;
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
        foreach (var delta in receipts)
        {
            if (delta.Participant != participant || delta.RequestId != update.RequestId) continue;
            if (delta.Fingerprint == update.Fingerprint) sequence = delta.Sequence;
            return true;
        }
        return false;
    }

    internal bool AcceptsClock(string participant, OcsClock? clock) =>
        clock is null || !members[participant].Clocks.TryGetValue((clock.Client, clock.Prefix), out long previous) ||
        clock.Value >= previous;

    internal OcsBlob? FindUpload(string participant, string id) => members[participant].Staged.GetValueOrDefault(id);

    // Excel supplies a checkpoint as changed main/ entries. The optional index only
    // identifies the prefix covered by that save. Never interpret the operations.
    internal void Apply(string participant, OcsUpdate update, Dictionary<string, OcsStoredPart?> alternate,
        OcsRevisionMetadata? index, long? pointer, uint? publishedVersion, string[] changedKeys)
    {
        if (changedKeys.Length != 0)
        {
            Sequence++;
            if (alternate.ContainsKey(OcsRevisionMetadata.IndexPath)) lastRevision = index?.Last;
            if (publishedVersion.HasValue || Presentation is not null)
            {
                ContentVersion = publishedVersion ?? ContentVersion;
                long? saved = index?.Saved ?? pointer;
                if (saved is null || lastRevision is null || saved >= lastRevision)
                    HostSequence = Sequence;
                else
                    foreach (var delta in history)
                        if (delta.LastRevision <= saved && delta.Sequence > HostSequence)
                            HostSequence = delta.Sequence;

                foreach (var change in update.Changes)
                {
                    if (Presentation is null && !change.Key.StartsWith("main/", StringComparison.Ordinal)) continue;
                    if (change.Value is null) Main.Remove(change.Key);
                    else Main[change.Key] = change.Value;
                }
            }

            foreach (var (key, part) in alternate)
            {
                if (Alternate.Remove(key, out var previous))
                {
                    AlternateBytes -= previous.Blob.ReservedBytes;
                    ExpandedBytes -= previous.ExpandedBytes;
                    previous.Blob.Dispose();
                }
                if (part is null) continue;
                Alternate[key] = part;
                part.Blob.Retain();
                AlternateBytes += part.Blob.ReservedBytes;
                ExpandedBytes += part.ExpandedBytes;
            }
            history.Enqueue(new(Sequence, changedKeys, lastRevision));
            while (history.Count > MaxHistory || history.Sum(d => d.ChangedKeys.Length) > MaxHistoryKeys)
                history.Dequeue();
        }

        // Even a dictionary whose values were already current consumes its request ID.
        receipts.Enqueue(new(participant, update.RequestId, update.Fingerprint, Sequence));
        if (receipts.Count > MaxHistory) receipts.Dequeue();
        var member = members[participant];
        if (update.Clock is { } clock)
        {
            var key = (clock.Client, clock.Prefix);
            if (member.Clocks.Count >= MaxHistory && !member.Clocks.ContainsKey(key))
                member.Clocks.Remove(member.Clocks.Keys.First());
            member.Clocks[key] = clock.Value;
        }
        foreach (var change in update.Changes)
        {
            if (change.Value is not { } value || !member.Staged.Remove(value.BlobReference, out var blob)) continue;
            stagedBytes -= blob.ReservedBytes;
            stagedCount--;
            blob.Dispose();
        }
    }
}
