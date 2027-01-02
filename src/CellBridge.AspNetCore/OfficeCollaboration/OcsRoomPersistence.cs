using System.Buffers;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

// Retain only mutable room information. The document's verified ZIP index supplies the
// published dictionary. Each participant has its own keys for membership and replay receipts.
internal sealed partial class OcsRoom(Action<CollaborationChange>? publish = null,
    Action<OcsRoom, OcsPackageIndex?>? onPackageIndexChanged = null, Action? onPackageIndexUsed = null)
{
    private sealed record SessionData(string Id, string Format, string Path, DocumentAuthorizationBinding? Policy,
        long Sequence, long HostSequence, long? LastRevision, long? IndexSavedRevision,
        DateTimeOffset? PendingSince, DateTimeOffset? LastWordEdit, long? ExcelBase);
    private sealed record ParticipantData(Guid Ticket, string ClientId, DateTimeOffset Expires,
        bool CanWrite, OcsClock[] Clocks, HostTransition? Transition, Renewal? Retry, ExcelBaseline? Baseline);
    private sealed record PartData(string Name, OcsValue Value, uint? ExpandedBytes);
    private sealed record WirePart(OcsValue Value, OcsStoredPart? Override);

    private readonly Dictionary<string, CollaborationRecord> writes = new(StringComparer.Ordinal);
    private readonly HashSet<string> removals = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> partNames = new(StringComparer.Ordinal);
    private readonly Dictionary<string, WirePart> wireChanges = new(StringComparer.Ordinal);

    private bool restoresPublishedContent;
    internal CollaborationCursor? Cursor { get; private set; }
    private OcsPackageIndex? packageIndex;
    internal OcsPackageIndex? PackageIndex
    {
        get => Volatile.Read(ref packageIndex);
        private set
        {
            if (onPackageIndexChanged is null) WritePackageIndex(value);
            else onPackageIndexChanged(this, value);
        }
    }

    internal void WritePackageIndex(OcsPackageIndex? index) => Volatile.Write(ref packageIndex, index);

    internal OcsPackageIndex? TakePackageIndex()
    {
        var index = PackageIndex;
        if (index is not null) onPackageIndexUsed?.Invoke();
        return index;
    }

    // Restoring an empty view must leave the other view's index available to reuse.
    private void ClearPackageIndex()
    {
        if (PackageIndex is not null) PackageIndex = null;
    }

    internal void RememberPackageIndex(OcsPackageIndex index) => PackageIndex = index;
    internal bool Modified => writes.Count != 0 || removals.Count != 0;

    private static string UploadKey(string participant, string id) =>
        "s:" + participant + ":" + Convert.ToHexString(Convert.FromBase64String(id));

    private static string LegacyReceiptKey(string participant) => "r:" + participant;
    private static string ReceiptKey(string participant, int slot) =>
        "r:" + participant + ":" + slot.ToString("D2", CultureInfo.InvariantCulture);

    private static int ReceiptSlot(long ordinal) => (int)((ordinal - 1) % MaxReceipts);

    private void RecordReceipt(string participant, Member member, Receipt receipt)
    {
        // A participant's ordinal advances even when the revision stays the same.
        // Reusing the slot evicts the oldest receipt without producing a tombstone.
        var slot = ReceiptSlot(receipt.Ordinal);
        member.ReceiptSlots[slot] = receipt;
        member.ReceiptOrdinal = receipt.Ordinal;
        Record(ReceiptKey(participant, slot), receipt);
        // New slots displace the oldest entries in the old queue. Once the ring
        // fills, no entries from the queue are needed and its row can be removed.
        if (member.ReceiptSlots.Count != MaxReceipts || member.LegacyReceipts is null) return;
        member.LegacyReceipts = null;
        Remove(LegacyReceiptKey(participant));
    }

    private void RestoreReceipt(CollaborationRecord row)
    {
        var (participant, slot) = ReceiptIdentity(row.Key);
        if (!members.TryGetValue(participant, out var member)) throw Corrupt();
        if (slot is null)
        {
            var saved = Decode<Receipt[]>(row);
            if (saved.Length is 0 or > MaxReceipts) throw Corrupt();
            member.LegacyReceipts = saved;
            return;
        }

        var receipt = Decode<Receipt>(row);
        if (receipt.Ordinal <= 0 || ReceiptSlot(receipt.Ordinal) != slot) throw Corrupt();
        member.ReceiptSlots[slot.Value] = receipt;
        member.ReceiptOrdinal = Math.Max(member.ReceiptOrdinal, receipt.Ordinal);
    }

    private static (string Participant, int? Slot) ReceiptIdentity(string key)
    {
        const int participantEnd = 38; // Prefix plus the 36-character participant ID.
        if (key.Length == participantEnd) return (key[2..], null);
        if (key.Length != participantEnd + 3 || key[participantEnd] != ':' ||
            !int.TryParse(key.AsSpan(participantEnd + 1), NumberStyles.None, CultureInfo.InvariantCulture, out var slot) ||
            slot >= MaxReceipts)
            throw Corrupt();
        return (key[2..participantEnd], slot);
    }

    private static string PartKey(string prefix, string name) =>
        prefix + Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(name)));

    private void Record<T>(string key, T value, OcsBlob? blob = null)
    {
        removals.Remove(key);
        byte[] header;
        if (value is Delta delta)
        {
            try
            {
                using var encoded = OcsResponseControl.Serialize(delta, CollaborationChange.MaxPageBytes);
                header = encoded.Bytes.ToArray();
            }
            catch (InvalidDataException) when (delta.Workbook is not null)
            {
                // Preserve the overlay even when a peer will need the ZIP index.
                var namesOnly = delta with { Workbook = null };
                history[delta.Sequence] = namesOnly;
                Record(key, namesOnly);
                return;
            }
            catch (InvalidDataException)
            {
                // Escaped keys can exceed the journal page. A client older than the
                // remaining history will receive the complete current dictionary.
                foreach (var sequence in history.Keys) Remove($"h:{sequence}");
                history.Clear();
                return;
            }
        }
        else header = JsonSerializer.SerializeToUtf8Bytes(value);
        if (header.Length > CollaborationChange.MaxPageBytes) throw new OcsCapacityException();
        writes[key] = new(key, header, blob?.Blocks ?? []);
    }

    private void Remove(string key)
    {
        writes.Remove(key);
        removals.Add(key);
    }

    private void ClearJournal()
    {
        restoresPublishedContent = false;
        Cursor = null;
        writes.Clear();
        removals.Clear();
        partNames.Clear();
        foreach (var part in wireChanges.Values) part.Override?.Blob.Dispose();
        wireChanges.Clear();
    }

    private void ResetSession()
    {
        if (Pending) return;

        foreach (var key in history.Keys) Remove($"h:{key}");
        history.Clear();
        foreach (var (key, name) in partNames)
            if (key[0] == 'a' || key[0] == 'w' && wireChanges.ContainsKey(name)) Remove(key);
        partNames.Clear();
        ClearAlternates();
        foreach (var part in wireChanges.Values) part.Override?.Blob.Dispose();
        wireChanges.Clear();
        ReleaseManifest();
        ClearPackageIndex();
        pendingSince = lastWordEdit = null;
        excelBase = null;
        lastRevision = indexSavedRevision = null;
        Sequence = HostSequence = 1;
    }

    private void RecordSession() => Record("room", new SessionData(Id, Format, path!, policy, Sequence, HostSequence,
        lastRevision, indexSavedRevision, pendingSince, lastWordEdit, excelBase));

    private void RecordMember(string participant)
    {
        var member = members[participant];
        Record(PendingCollaborationRead.MemberPrefix + participant, new ParticipantData(member.Ticket, member.ClientId, member.Expires,
            member.CanWrite, member.Clocks.Select(c => new OcsClock(c.Key.Client, c.Key.Prefix, c.Value)).ToArray(),
            member.Transition, member.Retry, member.Baseline));
    }

    private void RecordAlternate(string name, OcsStoredPart? part)
    {
        var key = PartKey("a:", name);
        if (part is null)
        {
            partNames.Remove(key);
            Remove(key);
            return;
        }
        partNames[key] = name;
        Record(key, new PartData(name, part.Value, part.ExpandedBytes), part.Blob);
    }

    // PowerPoint may include merge hashes or relationships that differ from the
    // stored ZIP. Other changed parts need only their new dictionary attributes.
    private void RecordWirePart(string name, OcsValue? value, OcsStoredPart? part)
    {
        var key = PartKey("w:", name);
        if (wireChanges.Remove(name, out var previous)) previous.Override?.Blob.Dispose();
        if (value is null)
        {
            partNames.Remove(key);
            Remove(key);
            if (Presentation!.RemovePartAlias(name))
            {
                // A peer can receive the restored wire record without seeing its removal.
                // Keep the alias removal under its own key so it survives that refresh.
                var aliasKey = PartKey("p:", name);
                partNames.Remove(aliasKey);
                Remove(aliasKey);
            }
            return;
        }
        partNames[key] = name;
        part?.Blob.Retain();
        wireChanges[name] = new(value, part);
        Record(key, new PartData(name, value, part?.ExpandedBytes), part?.Blob);
    }

    internal void PreservePresentationManifest()
    {
        // Adding or removing a slide can rewrite the host's content types
        // without a wire change. Keep the client's version for cold peers.
        const string key = OcsPresentation.Manifest;
        if (!wireChanges.ContainsKey(key))
            RecordWirePart(key, Main[key], Presentation!.GetOverride(key));
    }

    internal void ReuseManifest(OcsRoom source)
    {
        if (!source.HasManifest || Id != source.Id || Generation != source.Generation ||
            ContentVersion != source.ContentVersion || Format != source.Format) return;
        // A PowerPoint wire name can change without republishing the ZIP.
        if (source.Presentation is not null && Cursor != source.Cursor) return;
        InstallManifest(source.Word?.CopyManifest() ??
            new(new(source.Main, StringComparer.Ordinal), source.Presentation?.Copy(),
                PackageIndex: source.PackageIndex));
    }

    internal void InstallManifest(OcsManifest manifest)
    {
        Main = manifest.Entries;
        Presentation = manifest.Presentation;
        Word = manifest.Word;
        if (manifest.PackageIndex is { } index) PackageIndex = index;
        else ClearPackageIndex();
        if (Word is not null)
            foreach (var name in Alternate.Keys) Main.Remove(name);
        // A remote deletion carries only the record key, even when the
        // removed part has never changed since this manifest was opened.
        if (Presentation is not null)
        {
            foreach (var name in Main.Keys) partNames[PartKey("w:", name)] = name;
            foreach (var name in Presentation.AliasedParts) partNames[PartKey("p:", name)] = name;
        }
        foreach (var (name, part) in wireChanges)
        {
            if (!Main.ContainsKey(name) || Presentation is null) throw Corrupt();
            Main[name] = part.Value;
            if (part.Override is { } stored) Presentation.RestoreOverride(name, stored);
        }
    }

    internal CollaborationChange PrepareChange()
    {
        if (IsEmpty) return new(Cursor, null, [], []) { RestoresPublishedContent = restoresPublishedContent };
        return PrepareChange(Pending ? null : deadlines.Max.Expires.UtcDateTime);
    }

    private CollaborationChange PrepareChange(DateTime? expires)
    {
        var cursor = new CollaborationCursor(Cursor?.Epoch ?? Guid.NewGuid(), checked((Cursor?.Version ?? 0) + 1));
        var state = new CollaborationState(cursor, Generation, ContentVersion, expires);
        return new(Cursor, state, writes.Values.ToArray(), removals.ToArray())
        {
            RestoresPublishedContent = restoresPublishedContent,
        };
    }

    internal void Committed(CollaborationChange change)
    {
        restoresPublishedContent = false;
        Cursor = change.Next?.Cursor;
        writes.Clear();
        removals.Clear();
        publish?.Invoke(change);
    }

    internal void ApplyCommitted(CollaborationRead read, OcsRoom writer)
    {
        Restore(read, null, CancellationToken.None, forPoll: true, writer);
        if (!HasManifest) ReuseManifest(writer);
    }

    internal void Refresh(CollaborationRead read, OcsBlobBudget budget, CancellationToken ct, bool forPoll = false) =>
        Restore(read, budget, ct, forPoll, writer: null);

    private void Restore(CollaborationRead read, OcsBlobBudget? budget, CancellationToken ct, bool forPoll,
        OcsRoom? writer)
    {
        if (read.State?.Cursor == Cursor) return;
        var previousVersion = ContentVersion;
        var previousSequence = Sequence;
        var previousSession = Id;
        if (read.IsSnapshot)
        {
            // Membership and receipts can exhaust cursor retention without a
            // single file edit. Session identity and the revision journal below
            // still determine whether the cached dictionary can be advanced.
            Reset(keepManifest: Presentation is null && read.State is { } next &&
                next.Cursor.Epoch == Cursor?.Epoch && next.LifecycleGeneration == Generation);
        }
        if (read.State is not { } state) return;
        Generation = state.LifecycleGeneration;
        ContentVersion = state.ContentVersion;
        foreach (var key in read.Removed)
            if (!forPoll || key[0] is not ('r' or 's')) Forget(key);
        // Uploads refer to their participant. Materialize membership before reading pages.
        foreach (var row in read.Records)
        {
            ct.ThrowIfCancellationRequested();
            switch (row.Key)
            {
                case "room":
                    var session = Decode<SessionData>(row);
                    if (session.Id != previousSession)
                    {
                        if (Presentation is not null) partNames.Clear();
                        ReleaseManifest();
                        ClearPackageIndex();
                    }
                    Id = session.Id;
                    Format = session.Format;
                    path = session.Path;
                    policy = session.Policy;
                    Sequence = session.Sequence;
                    HostSequence = session.HostSequence;
                    lastRevision = session.LastRevision;
                    indexSavedRevision = session.IndexSavedRevision;
                    pendingSince = session.PendingSince;
                    lastWordEdit = session.LastWordEdit;
                    excelBase = session.ExcelBase;
                    break;
                case ['m', ':', ..]:
                    var participant = row.Key[2..];
                    var saved = Decode<ParticipantData>(row);
                    var member = members.TryGetValue(participant, out var prior)
                        ? prior with { Ticket = saved.Ticket, Expires = saved.Expires }
                        : new Member(saved.Ticket, saved.ClientId, saved.Expires, saved.CanWrite);
                    if (member.ClientId != saved.ClientId || member.CanWrite != saved.CanWrite) throw Corrupt();
                    member.Transition = saved.Transition;
                    member.Retry = saved.Retry;
                    member.Baseline = saved.Baseline;
                    member.Clocks.Clear();
                    foreach (var clock in saved.Clocks) member.Clocks.Add((clock.Client, clock.Prefix), clock.Value);
                    SetMember(participant, member);
                    break;
                case ['h', ':', ..]:
                    history[Number(row.Key)] = Decode<Delta>(row);
                    break;
                case ['a' or 'r' or 'w' or 's', ':', ..]:
                    break;
                default: throw Corrupt();
            }
        }
        foreach (var row in read.Records)
        {
            ct.ThrowIfCancellationRequested();
            if (forPoll && row.Key[0] is 'r' or 's') continue;
            if (row.Key is ['r', ':', ..]) RestoreReceipt(row);
            else if (row.Key[0] == 's')
            {
                var (participant, id) = UploadIdentity(row.Key);
                var staged = members[participant].Staged;
                if (staged.Remove(id, out var old)) DropUpload(participant, old);
                var blob = RestoreBlob(row, id, Decode<int>(row), budget!);
                staged.Add(id, blob);
                stagedBytes += blob.ReservedBytes;
                stagedCount++;
            }
            else if (row.Key[0] is 'a' or 'w')
            {
                Forget(row.Key);
                var part = Decode<PartData>(row);
                if (PartKey(row.Key[..2], part.Name) != row.Key) throw Corrupt();
                partNames[row.Key] = part.Name;
                OcsStoredPart? stored = null;
                if (part.ExpandedBytes is { } expanded)
                {
                    // Local commits already own the validated immutable pages.
                    // A peer supplies serialized pages that need verification.
                    var blob = writer is null
                        ? RestoreBlob(row, part.Value.BlobReference, checked((int)part.Value.BlobSize), budget!)
                        : (row.Key[0] == 'w' ? writer.wireChanges[part.Name].Override! : writer.Alternate[part.Name]).Blob.Retain();
                    stored = new(part.Value, blob, expanded);
                }
                if (row.Key[0] == 'w')
                {
                    wireChanges.Add(part.Name, new(part.Value, stored));
                    if (Presentation is not null)
                    {
                        Main[part.Name] = part.Value;
                        if (stored is not null) Presentation.RestoreOverride(part.Name, stored);
                    }
                }
                else
                {
                    if (stored is null) throw Corrupt();
                    if (Word is not null) Main.Remove(part.Name);
                    AddAlternate(part.Name, stored);
                }
            }
        }
        if (HasManifest && previousVersion != ContentVersion && Presentation is null)
        {
            // PowerPoint was refreshed by its wire records above. Word checkpoints
            // journal all document-dependent streams. A writer will need the new
            // document.xml, but a reader can use the streams immediately.
            if (Word is { } word && word.CheckpointParts().All(part => Alternate.ContainsKey(part.Key)))
                word.InvalidateSource();
            else if (Format != OcsFormats.Excel || !RefreshWorkbook(previousSequence, previousVersion))
                ReleaseManifest();
        }
        if (participants.Count != members.Count || Id.Length == 0 || HostSequence < 1 ||
            Sequence < HostSequence || state.Pending != Pending ||
            AlternateBytes > OcsBlobBudget.MaxRoomBytes || ExpandedBytes > OcsBlobBudget.MaxExpandedBytes ||
            stagedBytes > OcsBlobBudget.MaxRoomBytes || stagedCount > OcsBlobBudget.MaxBlobCount)
            throw Corrupt();
        writes.Clear();
        removals.Clear();
        Cursor = state.Cursor;
    }

    private void Forget(string key)
    {
        switch (key)
        {
            case ['m', ':', ..]:
                Leave(key[2..]);
                break;
            case ['s', ':', ..]:
                var (participant, id) = UploadIdentity(key);
                if (members.TryGetValue(participant, out var member) && member.Staged.Remove(id, out var blob))
                    DropUpload(participant, blob);
                break;
            case ['a' or 'w', ':', ..]:
                if (!partNames.Remove(key, out var name)) break;
                if (key[0] == 'w')
                {
                    if (wireChanges.Remove(name, out var wire)) wire.Override?.Blob.Dispose();
                    Main.Remove(name);
                    Presentation?.RestoreOverride(name, null);
                }
                else RemoveAlternate(name);
                break;
            case ['p', ':', ..]:
                if (partNames.Remove(key, out var source)) Presentation?.RemovePartAlias(source);
                break;
            case ['r', ':', ..]:
                var (owner, slot) = ReceiptIdentity(key);
                if (!members.TryGetValue(owner, out var receiptOwner)) break;
                if (slot is { } index) receiptOwner.ReceiptSlots.Remove(index);
                else receiptOwner.LegacyReceipts = null;
                break;
            case ['h', ':', ..]:
                history.Remove(Number(key));
                break;
            default: throw Corrupt();
        }
    }

    private static long Number(string key) => long.Parse(key.AsSpan(2), NumberStyles.None, CultureInfo.InvariantCulture);
    private static (string Participant, string Id) UploadIdentity(string key) =>
        (key[2..38], Convert.ToBase64String(Convert.FromHexString(key.AsSpan(39))));

    private static T Decode<T>(CollaborationRecord row) =>
        JsonSerializer.Deserialize<T>(row.Header.Span) ?? throw Corrupt();

    private static OcsBlob RestoreBlob(CollaborationRecord row, string id, int length, OcsBlobBudget budget)
    {
        if (length is < 0 or > OcsBlobBudget.MaxRoomBytes) throw Corrupt();
        var blob = new OcsBlob(id, length, budget);
        try
        {
            var hash = new OcsBlobHash();
            foreach (var page in row.Pages)
            {
                blob.Append(page.Span);
                hash.Append(page.Span);
            }
            if (!blob.Complete || hash.Finish() != id) throw Corrupt();
            return blob;
        }
        catch
        {
            blob.Dispose();
            throw;
        }
    }

    private static StorageCorruptionException Corrupt() => new("Inconsistent Office collaboration state.");
}
