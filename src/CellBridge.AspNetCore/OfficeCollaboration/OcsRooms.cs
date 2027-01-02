using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;

namespace CellBridge.AspNetCore;

// A writer can prepare an edit or publish a package for a long time.
// Readers pin the same slot but only consult its committed view. The
// registry lock protects slot lifetime and never waits on the slot locks.
internal sealed class OcsRoomRegistry(TimeProvider time, int maxRooms = OcsRoomRegistry.MaxRooms,
    int maxRetainedPackageIndexWeight = OcsRoomRegistry.MaxRetainedPackageIndexWeight) : IDisposable
{
    internal const int MaxRooms = 128;
    internal const int MaxRetainedPackageIndexWeight = 16 * 1024;
    private readonly object sync = new();
    private readonly Dictionary<Guid, Slot> rooms = [];
    private readonly LinkedList<Slot> idle = [];
    private readonly PackageIndexBudget packageIndexes = new(maxRetainedPackageIndexWeight);
    private bool disposed;

    internal long RetainedPackageIndexWeight => packageIndexes.RetainedWeight;

    // This leaf lock can be taken from either the registry or a slot. Index
    // references are updated inside it without waiting for any slot locks.
    internal sealed class PackageIndexBudget(int maxWeight)
    {
        private readonly object budgetSync = new();
        private readonly LinkedList<Slot> indexed = [];
        private long retainedWeight;

        internal long RetainedWeight
        {
            get { lock (budgetSync) return retainedWeight; }
        }

        internal bool TryRetainPackageIndex(Slot slot, OcsRoom room, OcsPackageIndex? index)
        {
            if (index is null)
            {
                ReleasePackageIndex(slot);
                return false;
            }

            int weight = index.Weight;
            lock (budgetSync)
            {
                Remove(slot);
                if (weight > maxWeight)
                {
                    slot.ClearRetainedPackageIndex();
                    return false;
                }

                while (retainedWeight + weight > maxWeight && indexed.First is { } oldest)
                {
                    Remove(oldest.Value);
                    oldest.Value.ClearRetainedPackageIndex();
                }

                indexed.AddLast(slot.IndexedNode);
                slot.RetainedIndexWeight = weight;
                retainedWeight += weight;
                slot.SetRetainedPackageIndex(room, index);
                return true;
            }
        }

        internal void ReleasePackageIndex(Slot slot)
        {
            lock (budgetSync)
            {
                Remove(slot);
                slot.ClearRetainedPackageIndex();
            }
        }

        internal void TouchPackageIndex(Slot slot)
        {
            lock (budgetSync)
            {
                if (slot.IndexedNode.List is null || slot.IndexedNode == indexed.Last) return;
                indexed.Remove(slot.IndexedNode);
                indexed.AddLast(slot.IndexedNode);
            }
        }

        private void Remove(Slot slot)
        {
            if (slot.IndexedNode.List is null) return;
            indexed.Remove(slot.IndexedNode);
            retainedWeight -= slot.RetainedIndexWeight;
            slot.RetainedIndexWeight = 0;
        }
    }

    internal sealed class Slot
    {
        private readonly PackageIndexBudget packageIndexes;

        internal Slot(Guid id, PackageIndexBudget packageIndexes)
        {
            this.packageIndexes = packageIndexes;
            Id = id;
            Idle = new(this);
            IndexedNode = new(this);
            Mutable = new(Publish, ChangePackageIndex);
        }

        internal readonly Guid Id;
        internal readonly SemaphoreSlim Writer = new(1, 1);
        internal readonly OcsRoom Mutable;
        internal readonly ReaderWriterLockSlim Cache = new();
        internal volatile OcsRoom? Published;
        internal OcsStoredPart? WordDownloadPart;
        internal readonly LinkedListNode<Slot> Idle;
        internal readonly LinkedListNode<Slot> IndexedNode;
        internal int RetainedIndexWeight;
        internal int Users;
        internal DateTimeOffset LastUse;

        internal OcsRoom GetOrCreatePublished() => Published ??= new(onPackageIndexChanged: ChangePackageIndex);

        internal void TouchPackageIndex(OcsRoom room)
        {
            if (room.PackageIndex is not null) packageIndexes.TouchPackageIndex(this);
        }

        private void ChangePackageIndex(OcsRoom room, OcsPackageIndex? index) =>
            packageIndexes.TryRetainPackageIndex(this, room, index);

        internal void SetRetainedPackageIndex(OcsRoom room, OcsPackageIndex index)
        {
            // The writer and reader can see different package versions. The
            // slot retains at most one index, even when both views share it.
            var other = room == Mutable ? Published : Mutable;
            if (other is not null && !ReferenceEquals(other.PackageIndex, index)) other.WritePackageIndex(null);
            room.WritePackageIndex(index);
        }

        internal void ClearRetainedPackageIndex()
        {
            Mutable.WritePackageIndex(null);
            Published?.WritePackageIndex(null);
        }

        private void Publish(CollaborationChange change) =>
            Publish(change.Expected, new(change.Next, false, change.Records, change.Removed), localCommit: true);

        // The writer can also learn of a peer's commit while retrying. Only
        // advance from the selected base. A full reload can replace an older
        // cursor of the same epoch, but never a racing reader's newer view.
        internal void Publish(CollaborationCursor? after, CollaborationRead read, bool localCommit = false)
        {
            Cache.EnterWriteLock();
            try
            {
                if (Published?.Cursor != after &&
                    !(read.IsSnapshot && Published?.Cursor is { } current && read.State is { } next &&
                      current.Epoch == next.Cursor.Epoch && current.Version < next.Cursor.Version)) return;
                SetWordDownloadPart(null);
                if (read.State is null)
                {
                    DiscardPublished();
                    return;
                }
                var room = GetOrCreatePublished();
                room.ApplyCommitted(read, Mutable);
                // Only a successful local commit proves its prepared candidate was accepted.
                if (localCommit && room.Pending)
                    SetWordDownloadPart(Mutable.Word?.ProjectionAt(room.Sequence));
            }
            catch (Exception error) when (error is StorageCorruptionException or OcsCapacityException)
            {
                // Storage already committed. Discard a view that cannot be
                // advanced and let the next poll fetch the authoritative pages.
                DiscardPublished();
            }
            finally { Cache.ExitWriteLock(); }
        }

        private void DiscardPublished()
        {
            if (Published is { } room) room.Clear();
            else packageIndexes.ReleasePackageIndex(this);
            Published = null;
        }

        internal void SetWordDownloadPart(OcsStoredPart? part)
        {
            part?.Blob.Retain();
            WordDownloadPart?.Blob.Dispose();
            WordDownloadPart = part;
        }
    }

    internal sealed class Lease(OcsRoomRegistry owner, Slot slot) : IDisposable
    {
        private OcsRoomRegistry? store = owner;
        internal OcsRoom Room => slot.Mutable;

        internal void Refresh(CollaborationRead read, OcsBlobBudget budget, CancellationToken ct)
        {
            var after = Room.Cursor;
            if (read.State?.Cursor == after) return;
            Room.Refresh(read, budget, ct);
            slot.Publish(after, read);
        }

        internal bool TryReuseManifest()
        {
            slot.Cache.EnterReadLock();
            try
            {
                if (slot.Published is { } view) Room.ReuseManifest(view);
                return Room.HasManifest;
            }
            finally { slot.Cache.ExitReadLock(); }
        }

        internal void InstallManifest(OcsManifest manifest)
        {
            Room.InstallManifest(manifest);
            slot.Cache.EnterWriteLock();
            try
            {
                if (slot.Published is { HasManifest: false } view && view.Cursor == Room.Cursor)
                    view.ReuseManifest(Room);
            }
            finally { slot.Cache.ExitWriteLock(); }
        }

        public void Dispose() => Interlocked.Exchange(ref store, null)?.Release(slot, entered: true);
    }

    // Only synchronous selection can hold this lease. The reply retains its own pages.
    internal readonly ref struct ReadLease(Slot slot, OcsRoom room)
    {
        internal OcsRoom Room => room;
        internal OcsStoredPart? RetainWordDownloadPart()
        {
            var part = slot.WordDownloadPart;
            part?.Blob.Retain();
            return part;
        }
        public void Dispose() => slot.Cache.ExitReadLock();
    }

    internal sealed class Reader(OcsRoomRegistry owner, Slot slot) : IDisposable
    {
        private OcsRoomRegistry? store = owner;

        public void Dispose() => Interlocked.Exchange(ref store, null)?.Release(slot, entered: false);

        internal CollaborationCursor? ReadCursor()
        {
            slot.Cache.EnterReadLock();
            try { return slot.Published?.Cursor; }
            finally { slot.Cache.ExitReadLock(); }
        }

        internal void RememberWordDownloadPart(CollaborationCursor cursor, OcsStoredPart part)
        {
            slot.Cache.EnterWriteLock();
            try
            {
                if (slot.Published?.Cursor == cursor && slot.WordDownloadPart is null)
                    slot.SetWordDownloadPart(part);
            }
            finally { slot.Cache.ExitWriteLock(); }
        }

        internal void RememberPackageIndex(DocumentHead head, OcsPackageIndex index)
        {
            slot.Cache.EnterWriteLock();
            try
            {
                if (slot.Published is { HasManifest: true } room && room.Matches(head) &&
                    room.PackageIndex?.Package != index.Package)
                    room.RememberPackageIndex(index);
            }
            finally { slot.Cache.ExitWriteLock(); }
        }

        internal bool TryRead(CollaborationCursor? after, CollaborationRead read, OcsBlobBudget budget,
            CancellationToken ct, out ReadLease lease, OcsPackage.ManifestLoad? loaded = null)
        {
            lease = default;
            var cursor = read.State!.Cursor;
            slot.Cache.EnterReadLock();
            if (slot.Published is { } cached && cached.Cursor == cursor && (cached.HasManifest || loaded is null))
            {
                slot.TouchPackageIndex(cached);
                lease = new(slot, cached);
                return true;
            }
            slot.Cache.ExitReadLock();

            slot.Cache.EnterWriteLock();
            try
            {
                var room = slot.GetOrCreatePublished();
                // Never apply a delta to another base, or answer for a newer
                // cursor using the grant selected for this one.
                if (room.Cursor != cursor)
                {
                    if (room.Cursor != after) return false;
                    slot.SetWordDownloadPart(null);
                    room.Refresh(read, budget, ct, forPoll: true);
                }
                if (!room.HasManifest && loaded is not null) room.InstallManifest(loaded.CopyManifest());
            }
            catch
            {
                slot.SetWordDownloadPart(null);
                slot.Published?.Clear();
                throw;
            }
            finally { slot.Cache.ExitWriteLock(); }

            // Select revisions and retain response pages under a shared lock,
            // even when several polls raced to refresh the same cursor.
            slot.Cache.EnterReadLock();
            if (slot.Published is { } current && current.Cursor == cursor)
            {
                slot.TouchPackageIndex(current);
                lease = new(slot, current);
                return true;
            }
            slot.Cache.ExitReadLock();
            return false;
        }
    }

    internal Reader OpenReader(Guid id, CancellationToken ct) => new(this, Acquire(id, ct));

    private Slot Acquire(Guid id, CancellationToken ct)
    {
        Slot slot;
        lock (sync)
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            ct.ThrowIfCancellationRequested();
            if (!rooms.TryGetValue(id, out slot!))
            {
                if (rooms.Count >= maxRooms)
                {
                    if (idle.First is not { } oldest) throw new OfficeRealTimeAdmissionBusyException();
                    Evict(oldest.Value);
                }
                rooms.Add(id, slot = new(id, packageIndexes));
            }
            RemoveIdle(slot);
            // Pin readers and queued writers too. Only an unpinned slot can be evicted.
            slot.Users++;
            return slot;
        }
    }

    internal async ValueTask<Lease> EnterAsync(Guid id, CancellationToken ct)
    {
        var slot = Acquire(id, ct);
        try
        {
            await slot.Writer.WaitAsync(ct);
        }
        catch
        {
            Release(slot, entered: false);
            throw;
        }
        slot.TouchPackageIndex(slot.Mutable);
        return new(this, slot);
    }

    private void Release(Slot slot, bool entered)
    {
        lock (sync)
        {
            if (entered) slot.Writer.Release();
            if (--slot.Users != 0) return;
            var room = slot.Mutable;
            if (disposed || room.IsEmpty && (slot.Published is null or { IsEmpty: true } || slot.Published.Id == room.Id))
                Evict(slot);
            else
            {
                slot.LastUse = time.GetUtcNow();
                idle.AddLast(slot.Idle);
            }
        }
    }

    // Called only under sync, with no holder or waiter using the slot.
    private void Evict(Slot slot)
    {
        RemoveIdle(slot);
        rooms.Remove(slot.Id);
        slot.SetWordDownloadPart(null);
        slot.Published?.Clear();
        slot.Mutable.Clear();
        slot.Cache.Dispose();
        slot.Writer.Dispose();
    }

    private void RemoveIdle(Slot slot)
    {
        if (slot.Idle.List is not null) idle.Remove(slot.Idle);
    }

    internal bool TryReserveUnderPressure(OcsBlobBudget budget, int bytes)
    {
        lock (sync)
        {
            while (!budget.TryReserve(bytes))
            {
                if (idle.First is not { } oldest) return false;
                // Clear releases the room's references. Bytes retained by a
                // response still count, so retry against the actual budget.
                Evict(oldest.Value);
            }
            return true;
        }
    }

    // The repository still has the room after eviction.
    internal void Sweep()
    {
        var cutoff = time.GetUtcNow().AddMinutes(-1);
        lock (sync)
        {
            var node = idle.First;
            while (node is not null)
            {
                var next = node.Next;
                var slot = node.Value;
                if (slot.LastUse <= cutoff || slot.Mutable.Count == 0 && slot.Published is null or { Count: 0 })
                    Evict(slot);
                node = next;
            }
        }
    }

    public void Dispose()
    {
        lock (sync)
        {
            disposed = true;
            while (idle.First is { } oldest) Evict(oldest.Value);
        }
    }
}

internal sealed class OcsRoomMaintenance(OcsRoomRegistry rooms, ICollaborationRepository repository,
    TimeProvider time, ILogger<OcsRoomMaintenance> logger) : BackgroundService
{
    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        using var timer = new PeriodicTimer(TimeSpan.FromSeconds(15), time);
        try
        {
            while (await timer.WaitForNextTickAsync(stoppingToken))
            {
                rooms.Sweep();
                try { await repository.ExpireCollaborationAsync(time.GetUtcNow().UtcDateTime, 128, stoppingToken); }
                catch (StorageUnavailableException)
                {
                    logger.LogWarning("Cannot expire idle Office sessions while the document repository is unavailable.");
                }
            }
        }
        catch (OperationCanceledException) when (stoppingToken.IsCancellationRequested) { }
    }
}

internal sealed partial class OcsRoom
{
    private readonly Dictionary<string, Member> members = new(StringComparer.Ordinal);
    private readonly Dictionary<(Guid Ticket, string Client), string> participants = [];
    private readonly SortedSet<(DateTimeOffset Expires, string Participant)> deadlines = [];
    private sealed record HostTransition(long Sequence, string Fingerprint);
    private sealed record Renewal(Guid PreviousTicket, string Fingerprint);
    private sealed record Member(Guid Ticket, string ClientId, DateTimeOffset Expires, bool CanWrite)
    {
        internal HostTransition? Transition { get; set; }
        internal Renewal? Retry { get; set; }
        internal ExcelBaseline? Baseline { get; set; }
        internal Dictionary<string, OcsBlob> Staged { get; } = new(StringComparer.Ordinal);
        internal Dictionary<(Guid Client, Guid Prefix), long> Clocks { get; } = [];
        internal Dictionary<int, Receipt> ReceiptSlots { get; } = [];
        internal long ReceiptOrdinal { get; set; }
        internal Receipt[]? LegacyReceipts { get; set; }
        internal IEnumerable<Receipt> Receipts => LegacyReceipts is { } legacy
            ? legacy.TakeLast(MaxReceipts - ReceiptSlots.Count).Concat(ReceiptSlots.Values)
            : ReceiptSlots.Values;
    }

    private int stagedBytes;
    private int stagedCount;

    internal string Id { get; private set; } = "";
    internal string Format { get; private set; } = OcsFormats.Excel;
    internal long Generation { get; private set; }
    private uint contentVersion;
    internal uint ContentVersion
    {
        get => contentVersion;
        private set
        {
            // Checkpoints can patch the wire dictionary without reloading the ZIP ranges.
            if (contentVersion != value) ClearPackageIndex();
            contentVersion = value;
        }
    }
    private DocumentAuthorizationBinding? policy;
    private string? path;
    internal long Sequence { get; private set; }
    internal int Count => members.Count;
    internal bool IsEmpty => Count == 0 && !Pending;
    internal bool HasManifest => Main.Count != 0 || Word is not null;
    internal bool NeedsRenewalAcknowledgement(string participant) => members.GetValueOrDefault(participant)?.Retry is not null;

    internal bool CanWrite(string participant) => members[participant].CanWrite;

    internal bool IsWordTransitionRetry(string participant) =>
        members[participant].Transition?.Sequence == Sequence;

    internal bool ShouldReportWordCheckpoint(string participant, string fingerprint)
    {
        // The initial host file is already Word's merge base. For any later
        // revision, send the saved version before directing Word to CellStorage.
        // The retry can reach another host. Replaying a lost reply must still
        // return that version rather than ending participation prematurely.
        if (Sequence == 1) return false;
        var member = members[participant];
        if (member.Transition is { } prior && prior.Sequence == Sequence)
            return prior.Fingerprint == fingerprint;
        member.Transition = new(Sequence, fingerprint);
        RecordMember(participant);
        return true;
    }

    private void SetMember(string id, Member member)
    {
        if (members.TryGetValue(id, out var prior))
        {
            // A peer may report the new owner of a ticket before the previous
            // owner's renewal. Remove only this participant's old mapping.
            var key = (prior.Ticket, prior.ClientId);
            if (participants.GetValueOrDefault(key) == id) participants.Remove(key);
            deadlines.Remove((prior.Expires, id));
        }
        members[id] = member;
        participants[(member.Ticket, member.ClientId)] = id;
        deadlines.Add((member.Expires, id));
    }

    internal void Leave(string participant)
    {
        if (!members.Remove(participant, out var member)) return;
        participants.Remove((member.Ticket, member.ClientId));
        deadlines.Remove((member.Expires, participant));
        Remove(PendingCollaborationRead.MemberPrefix + participant);
        if (member.LegacyReceipts is not null) Remove(LegacyReceiptKey(participant));
        foreach (var slot in member.ReceiptSlots.Keys) Remove(ReceiptKey(participant, slot));
        foreach (var blob in member.Staged.Values)
            DropUpload(participant, blob);
    }

    private void DropUpload(string participant, OcsBlob blob)
    {
        Remove(UploadKey(participant, blob.Id));
        stagedBytes -= blob.ReservedBytes;
        stagedCount--;
        blob.Dispose();
    }

    internal void Clear()
    {
        PackageIndex = null;
        Reset(keepManifest: false);
    }

    private void Reset(bool keepManifest)
    {
        foreach (var member in members.Values)
            foreach (var blob in member.Staged.Values) blob.Dispose();
        members.Clear();
        participants.Clear();
        deadlines.Clear();
        stagedBytes = stagedCount = 0;
        ClearAlternates();
        // A retained manifest keeps its base version until Restore reads the next one.
        if (!keepManifest)
        {
            ReleaseManifest();
            ClearPackageIndex();
            ContentVersion = 0;
        }
        pendingSince = lastWordEdit = null;
        history.Clear();
        excelBase = null;
        lastRevision = indexSavedRevision = null;
        Sequence = HostSequence = 0;
        Id = "";
        Generation = 0;
        path = null;
        policy = null;
        ClearJournal();
    }

    internal OcsReply Stage(string participant, OcsUpload upload, DateTimeOffset now)
    {
        var staged = members[participant].Staged;
        int size = stagedBytes, count = stagedCount;
        foreach (var (id, blob) in upload.Blobs)
        {
            if (staged.TryGetValue(id, out var prior))
            {
                if (!blob.SameBytes(prior)) return new(409);
                continue;
            }
            size += blob.ReservedBytes;
            count++;
        }
        if (size > OcsBlobBudget.MaxRoomBytes || count > OcsBlobBudget.MaxBlobCount) return new(413);
        foreach (var (id, blob) in upload.Blobs)
        {
            if (!staged.TryAdd(id, blob)) continue;
            blob.Retain();
            Record(UploadKey(participant, id), blob.Length, blob);
        }
        stagedBytes = size;
        stagedCount = count;
        return new(200, new { BlobTtl = Math.Max(0, (int)(members[participant].Expires - now).TotalSeconds) });
    }

    internal void Expire(DateTimeOffset now)
    {
        while (deadlines.Count != 0 && deadlines.Min.Expires <= now) Leave(deadlines.Min.Participant);
    }

    internal bool MatchesContent(DocumentHead head) =>
        Generation == head.LifecycleGeneration && ContentVersion == head.ContentVersion && path == head.Path;

    internal bool Matches(DocumentHead head) => MatchesContent(head) && policy == head.Security.AuthorizationPolicy;

    internal string? Join(DocumentHead head, OcsTicket ticket, string client, string? requestedSession, bool existing,
        string format = OcsFormats.Excel, bool readOnly = false)
    {
        if (IsEmpty || !Matches(head))
        {
            if (existing || requestedSession is not null) return null;
            // A fresh grant after a policy change can recover the same pending bytes.
            if (Pending && (Generation != head.LifecycleGeneration || ContentVersion != head.ContentVersion ||
                format != Format)) return null;
            foreach (var old in members.Keys) Leave(old);
            ResetSession();
            Generation = head.LifecycleGeneration;
            ContentVersion = head.ContentVersion;
            path = head.Path;
            policy = head.Security.AuthorizationPolicy;
            Format = format;
            Id = Guid.NewGuid().ToString("D");
            RecordSession();
        }
        else if (format != Format || requestedSession is not null && requestedSession != Id) return null;

        bool writable = !readOnly && ticket.CanWrite;
        if (participants.TryGetValue((ticket.Id, client), out var prior))
            return members[prior].CanWrite == writable ? prior : null;
        var id = Guid.NewGuid().ToString("D");
        SetMember(id, new(ticket.Id, client, ticket.ExpiresUtc, writable));
        RecordMember(id);
        return id;
    }

    internal bool IsMember(string client, string session, string participant, Guid proofTicket, DateTimeOffset now) =>
        session == Id && members.TryGetValue(participant, out var member) &&
        member.ClientId == client && member.Ticket == proofTicket && member.Expires > now;

    internal bool AdmitSession(OcsCommand command, DateTimeOffset now)
    {
        var (operation, ticket, client, session, id, proof, control, _) = command;
        if (IsMember(client, session, id, proof, now))
        {
            if (members[id].Retry is not null)
            {
                members[id].Retry = null;
                RecordMember(id);
            }
            return true;
        }

        // The reply carrying the replacement proof may have been lost. The
        // old proof must still be live and paired with the exact new grant.
        // Only a committed receipt may be replayed, never a new edit.
        return operation == "UPDATE" && IsMember(client, session, id, ticket.Id, now) &&
            members[id].Retry is { } retry && retry.PreviousTicket == proof &&
            retry.Fingerprint == OcsUpdate.FingerprintOf(control) &&
            members[id].Receipts.Any(receipt => receipt.Fingerprint == retry.Fingerprint);
    }

    internal bool TryRenew(string participant, OcsTicket ticket, string? updateFingerprint = null)
    {
        var member = members[participant];
        if (member.Ticket == ticket.Id) return true;
        if (participants.ContainsKey((ticket.Id, member.ClientId))) return false;
        SetMember(participant, member with
        {
            Ticket = ticket.Id,
            Expires = ticket.ExpiresUtc,
            Retry = updateFingerprint is null ? null : new(member.Ticket, updateFingerprint),
        });
        RecordMember(participant);
        return true;
    }
}
