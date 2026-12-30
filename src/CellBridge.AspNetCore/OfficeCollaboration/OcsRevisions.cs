using System.Text.Json.Serialization;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal sealed partial class OcsRoom
{
    // Overlays need only the changed names. Workbook checkpoints also carry the
    // values of changed main/ entries, in key order, so peers can patch a warm index.
    private const int MaxHistory = 64;
    private const int MaxHistoryKeys = 4096;
    private const int MaxReceipts = 64;
    private sealed record Delta(long Sequence, string[] ChangedKeys, long? LastRevision,
        [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] OcsValue?[]? Workbook = null);
    private sealed record Receipt(string RequestId, string Fingerprint, long Sequence, long Ordinal = 0);

    private readonly SortedDictionary<long, Delta> history = new();
    internal Dictionary<string, OcsValue> Main { get; set; } = new(StringComparer.Ordinal);
    internal OcsPresentation? Presentation { get; set; }
    internal OcsWord? Word { get; private set; }
    private DateTimeOffset? pendingSince;
    private DateTimeOffset? lastWordEdit;
    internal Dictionary<string, OcsStoredPart> Alternate { get; } = new(StringComparer.Ordinal);
    private readonly Dictionary<string, (OcsBlob Blob, int Count)> clockValues = new(StringComparer.Ordinal);
    internal int AlternateBytes { get; private set; }
    internal long ExpandedBytes { get; private set; }
    private long? lastRevision;
    private long? indexSavedRevision;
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

    private bool IsOverlay(long? from) =>
        from == Sequence || from.HasValue && history.Count > 0 && from >= history.First().Key - 1;

    internal List<OcsItem> Select(long? from, out bool overlay)
    {
        overlay = IsOverlay(from);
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

    private void MarkPublishedSequence(bool wasPending, long? pointer, OcsChange[] changes)
    {
        if (Format != OcsFormats.Excel || (!wasPending && lastRevision is null))
        {
            HostSequence = Sequence;
            return;
        }

        // Only a newly published workbook supplies a save pointer. An explicitly
        // referenced index can lower it even if the index bytes were already stored.
        if (pointer is not { } saved) return;
        if (indexSavedRevision is { } index && changes.Any(c => c.Key == OcsRevisionMetadata.IndexPath))
            saved = Math.Min(saved, index);
        if (lastRevision is null || lastRevision <= saved)
        {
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
                // A native checkpoint supersedes the earlier open-workbook
                // baseline. A later projection must observe its own save pointer.
                excelBase = null;
                ContentVersion = publishedVersion ?? ContentVersion;
                MarkPublishedSequence(wasPending, pointer, update.Changes);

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
                if (Word is not null) Main.Remove(key);
                RemoveAlternate(key);
                if (part is not null)
                {
                    part.Blob.Retain();
                    AddAlternate(key, part);
                }
                RecordAlternate(key, Alternate.GetValueOrDefault(key));
            }
            var workbook = publishedVersion.HasValue && Format == OcsFormats.Excel
                ? changedKeys.Where(IsWorkbookPart).Select(key => Main.GetValueOrDefault(key)).ToArray()
                : null;
            RecordDelta(changedKeys, workbook);
            RecordSession();
        }

        // Even a dictionary whose values were already current consumes its request ID.
        var member = members[participant];
        RecordReceipt(participant, member, new(update.RequestId, update.Fingerprint, Sequence,
            checked(member.ReceiptOrdinal + 1)));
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

    private static bool IsWorkbookPart(string name) => name.StartsWith("main/", StringComparison.Ordinal);

    private bool RefreshWorkbook(long previous, uint version)
    {
        // A missing revision, an older journal or a page too large to include
        // the ZIP attributes requires a fresh index. Never serve a partial patch.
        if (previous >= Sequence || Sequence - previous > MaxHistory) return false;
        for (long sequence = previous; sequence < Sequence;)
        {
            if (!history.TryGetValue(++sequence, out var delta) || delta.Sequence != sequence) return false;
            if (delta.Workbook is not { } values)
            {
                if (delta.ChangedKeys.Any(IsWorkbookPart)) return false;
                continue;
            }
            if (version >= ContentVersion) return false;
            version++;
            int i = 0;
            foreach (var key in delta.ChangedKeys)
            {
                if (!IsWorkbookPart(key)) continue;
                if (i == values.Length) return false;
                if (values[i++] is { } value) Main[key] = value;
                else Main.Remove(key);
            }
            if (i != values.Length) return false;
        }
        return version == ContentVersion;
    }

    private void RecordDelta(string[] changedKeys, OcsValue?[]? workbook = null)
    {
        var next = new Delta(Sequence, changedKeys, lastRevision, workbook);
        history.Add(Sequence, next);
        Record($"h:{Sequence}", next);
        // Keep the names for every projected stream while Excel can merge it.
        // A full dictionary would replace the open workbook's native pointer.
        int limit = excelBase.HasValue ? OcsExcelRevisionParts.MaxStreams : MaxHistory;
        while (history.Count > limit || history.Values.Sum(d => d.ChangedKeys.Length) > MaxHistoryKeys)
        {
            var oldest = history.First().Key;
            history.Remove(oldest);
            Remove($"h:{oldest}");
        }
    }
}
