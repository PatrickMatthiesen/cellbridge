using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal sealed partial class OcsRoom
{
    // Old overlays need only the changed names. The latest values and all deletions can be resolved
    // under this room's gate, and a client older than the history receives the current dictionary.
    private const int MaxHistory = 64;
    private const int MaxHistoryKeys = 4096;
    private const int MaxReceipts = 64;
    private sealed record Delta(long Sequence, string[] ChangedKeys, long? LastRevision);
    private sealed record Receipt(string RequestId, string Fingerprint, long Sequence);

    private readonly SortedDictionary<long, Delta> history = new();
    internal Dictionary<string, OcsValue> Main { get; set; } = new(StringComparer.Ordinal);
    internal OcsPresentation? Presentation { get; set; }
    internal OcsWord? Word { get; private set; }
    private readonly HashSet<string> removedWordParts = new(StringComparer.Ordinal);
    private DateTimeOffset? pendingSince;
    private DateTimeOffset? lastWordEdit;
    internal Dictionary<string, OcsStoredPart> Alternate { get; } = new(StringComparer.Ordinal);
    private readonly Dictionary<string, (OcsBlob Blob, int Count)> clockValues = new(StringComparer.Ordinal);
    internal int AlternateBytes { get; private set; }
    internal long ExpandedBytes { get; private set; }
    private long? lastRevision;
    private long? indexSavedRevision;
    private long? partialWorkbookRevision;
    internal bool Pending => Sequence > HostSequence;
    internal long HostSequence { get; private set; }
    internal OcsRevision Revision => new(Sequence, Id);

    internal bool WordSaveDue(DateTimeOffset now, bool idle) =>
        Pending && (now - pendingSince >= TimeSpan.FromSeconds(10) ||
            idle && now - lastWordEdit >= TimeSpan.FromSeconds(2));

    internal void WordMatchesHost()
    {
        restoresPublishedContent = true;
        WordSaved(ContentVersion);
    }

    internal void WordSaved(uint version)
    {
        ContentVersion = version;
        HostSequence = Sequence;
        pendingSince = lastWordEdit = null;
        RecordSession();
    }

    private void ReleaseManifest()
    {
        Main.Clear();
        Presentation?.Dispose();
        Presentation = null;
        Word?.Dispose();
        Word = null;
    }

    internal OcsKnownState HostState(ulong serial)
    {
        var saved = new OcsRevision(HostSequence, Id);
        return new(OcsHostVersion.Encode(serial), saved, [saved]);
    }

    internal List<OcsItem> Select(long? from, out bool overlay)
    {
        overlay = from == Sequence || from.HasValue && history.Count > 0 && from >= history.First().Key - 1;
        if (!overlay)
        {
            var full = new List<OcsItem>(Main.Count + Alternate.Count);
            foreach (var (key, value) in Main) full.Add(new(key, [value]));
            foreach (var (key, log) in Alternate) full.Add(new(key, [log.Value]));
            return full;
        }

        if (from == Sequence) return [];
        var keys = new HashSet<string>(StringComparer.Ordinal);
        foreach (var delta in history.Values)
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
        if (!members.TryGetValue(participant, out var member)) return false;
        foreach (var receipt in member.Receipts)
        {
            if (receipt.RequestId != update.RequestId) continue;
            if (receipt.Fingerprint == update.Fingerprint) sequence = receipt.Sequence;
            return true;
        }
        return false;
    }

    internal bool AcceptsClock(string participant, OcsClock? clock) =>
        clock is null || !members[participant].Clocks.TryGetValue((clock.Client, clock.Prefix), out long previous) ||
        clock.Value >= previous;

    internal OcsBlob? FindUpload(string participant, string id) => members[participant].Staged.GetValueOrDefault(id);

    // Word can reference the same four-byte clock from several keys and omit
    // the frame when another key already has that value.
    internal OcsBlob? FindClock(string id) => clockValues.GetValueOrDefault(id).Blob;

    private void AddAlternate(string key, OcsStoredPart part)
    {
        if (key.StartsWith(OcsWord.Clock, StringComparison.Ordinal))
        {
            var id = part.Blob.Id;
            var previous = clockValues.GetValueOrDefault(id);
            if (previous.Count != 0 && previous.Blob != part.Blob)
            {
                part.Blob.Dispose();
                part = part with { Blob = previous.Blob.Retain() };
            }
            clockValues[id] = (part.Blob, previous.Count + 1);
        }
        Alternate.Add(key, part);
        AlternateBytes += part.Blob.ReservedBytes;
        ExpandedBytes += part.ExpandedBytes;
    }

    private void RemoveAlternate(string key)
    {
        if (!Alternate.Remove(key, out var part)) return;
        if (key.StartsWith(OcsWord.Clock, StringComparison.Ordinal))
        {
            var id = part.Blob.Id;
            var count = clockValues[id].Count;
            if (count == 1) clockValues.Remove(id);
            else clockValues[id] = (part.Blob, count - 1);
        }
        AlternateBytes -= part.Blob.ReservedBytes;
        ExpandedBytes -= part.ExpandedBytes;
        part.Blob.Dispose();
    }

    private void ClearAlternates()
    {
        foreach (var part in Alternate.Values) part.Blob.Dispose();
        Alternate.Clear();
        clockValues.Clear();
        AlternateBytes = 0;
        ExpandedBytes = 0;
    }

    private void MarkPublishedSequence(bool wasPending, long? pointer, OcsChange[] changes, string[] changedKeys)
    {
        if (Format != OcsFormats.Excel || (!wasPending && lastRevision is null))
        {
            HostSequence = Sequence;
            return;
        }

        // A checkpoint can reference an already verified index without uploading it again.
        // An omitted index says nothing about the current save.
        var savedIndex = changes.Any(c => c.Key == OcsRevisionMetadata.IndexPath) ? indexSavedRevision : null;
        if (changedKeys.Contains(OcsRevisionMetadata.WorkbookPath))
            partialWorkbookRevision = pointer > savedIndex ? pointer : null;
        else if (partialWorkbookRevision.HasValue && savedIndex.HasValue &&
            changes.Any(c => c.Key == OcsRevisionMetadata.WorkbookPath) &&
            changedKeys.Any(key => key.StartsWith("main/xl/", StringComparison.Ordinal)))
        {
            // Excel can finish a partial save by publishing the remaining workbook
            // parts with the same pointer. File properties alone cannot finish it.
            pointer = partialWorkbookRevision;
        }
        if (pointer is not { } saved) return;
        if (savedIndex is { } index) saved = Math.Min(saved, index);
        if (lastRevision is null || lastRevision <= saved)
        {
            partialWorkbookRevision = null;
            HostSequence = Sequence;
            return;
        }

        foreach (var delta in history.Values)
        {
            if (delta.Sequence <= HostSequence) continue;
            if (delta.LastRevision is null || delta.LastRevision > saved) break;
            HostSequence = delta.Sequence;
        }
    }

    internal void Apply(string participant, OcsUpdate update, Dictionary<string, OcsStoredPart?> alternate,
        OcsRevisionMetadata? revisions, long? pointer, uint? publishedVersion, string[] changedKeys,
        DateTimeOffset? wordEdit = null)
    {
        if (changedKeys.Length != 0)
        {
            bool wasPending = Pending;
            if (!wasPending) lastRevision = null;
            Sequence++;
            if (wordEdit is { } now)
            {
                pendingSince ??= now;
                lastWordEdit = now;
            }
            if (revisions is { } hint && (lastRevision is null || hint.Last > lastRevision))
                lastRevision = hint.Last;
            if (alternate.ContainsKey(OcsRevisionMetadata.IndexPath))
                indexSavedRevision = revisions?.Saved;
            if (publishedVersion.HasValue || Presentation is not null)
            {
                ContentVersion = publishedVersion ?? ContentVersion;
                MarkPublishedSequence(wasPending, pointer, update.Changes, changedKeys);

                foreach (var change in update.Changes)
                {
                    if (Presentation is null && !change.Key.StartsWith("main/", StringComparison.Ordinal)) continue;
                    if (Main.TryGetValue(change.Key, out var existing) && existing == change.Value) continue;
                    if (change.Value is null) Main.Remove(change.Key);
                    else Main[change.Key] = change.Value;
                    if (Presentation is not null)
                        RecordWirePart(change.Key, change.Value, Presentation.GetOverride(change.Key));
                }
            }

            foreach (var (key, part) in alternate)
            {
                if (Word is not null)
                {
                    Main.Remove(key);
                    // A deleted package key stays hidden when another host
                    // rebuilds the dictionary from the saved DOCX.
                    if (part is null && key.StartsWith("pkg/", StringComparison.Ordinal)) removedWordParts.Add(key);
                    else removedWordParts.Remove(key);
                }
                RemoveAlternate(key);
                if (part is not null)
                {
                    part.Blob.Retain();
                    AddAlternate(key, part);
                }
                RecordAlternate(key, Alternate.GetValueOrDefault(key));
            }
            var next = new Delta(Sequence, changedKeys, lastRevision);
            history.Add(Sequence, next);
            Record($"h:{Sequence}", next);
            while (history.Count > MaxHistory || history.Values.Sum(d => d.ChangedKeys.Length) > MaxHistoryKeys)
            {
                var oldest = history.First().Key;
                history.Remove(oldest);
                Remove($"h:{oldest}");
            }
            RecordSession();
        }

        // Even a dictionary whose values were already current consumes its request ID.
        var member = members[participant];
        if (member.Receipts.Count == MaxReceipts) member.Receipts.Dequeue();
        member.Receipts.Enqueue(new(update.RequestId, update.Fingerprint, Sequence));
        Record(ReceiptKey(participant), member.Receipts);
        if (update.Clock is { } clock)
        {
            var key = (clock.Client, clock.Prefix);
            if (member.Clocks.Count >= MaxHistory && !member.Clocks.ContainsKey(key))
                member.Clocks.Remove(member.Clocks.Keys.First());
            member.Clocks[key] = clock.Value;
            RecordMember(participant);
        }
        foreach (var change in update.Changes)
        {
            if (change.Value is not { } value || !member.Staged.Remove(value.BlobReference, out var blob)) continue;
            DropUpload(participant, blob);
        }
    }
}
