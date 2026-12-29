using System.Collections.Concurrent;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;

namespace CellBridge.AspNetCore;

/// <summary>Serializes local commands. The repository owns the room and arbitrates writes across hosts.</summary>
internal sealed class OcsRoomRegistry(TimeProvider time) : IDisposable
{
    private readonly ConcurrentDictionary<Guid, Slot> rooms = new();

    internal sealed class Slot
    {
        internal readonly SemaphoreSlim Gate = new(1, 1);
        internal readonly OcsRoom Room = new();
        internal DateTimeOffset LastUse;
    }

    internal sealed class Lease(OcsRoomRegistry owner, Guid id, Slot slot) : IDisposable
    {
        private OcsRoomRegistry? store = owner;
        internal OcsRoom Room => slot.Room;
        public void Dispose() => Interlocked.Exchange(ref store, null)?.Release(id, slot);
    }

    internal async ValueTask<Lease> EnterAsync(Guid id, CancellationToken ct)
    {
        while (true)
        {
            ct.ThrowIfCancellationRequested();
            var slot = rooms.GetOrAdd(id, static _ => new Slot());
            await slot.Gate.WaitAsync(ct);
            // A previous holder may have evicted this slot while we waited.
            if (rooms.TryGetValue(id, out var current) && current == slot)
                return new(this, id, slot);
            slot.Gate.Release();
        }
    }

    private void Release(Guid id, Slot slot)
    {
        try
        {
            if (slot.Room.IsEmpty) Evict(id, slot);
            else slot.LastUse = time.GetUtcNow();
        }
        finally { slot.Gate.Release(); }
    }

    private void Evict(Guid id, Slot slot)
    {
        if (rooms.TryRemove(new KeyValuePair<Guid, Slot>(id, slot))) slot.Room.Clear();
    }

    // Eviction releases only cached pages. The next operation can resume on any host.
    internal void Sweep()
    {
        var idle = time.GetUtcNow().AddMinutes(-1);
        foreach (var (id, slot) in rooms)
        {
            if (!slot.Gate.Wait(0)) continue;
            try
            {
                if (slot.LastUse <= idle || slot.Room.Count == 0) Evict(id, slot);
            }
            finally { slot.Gate.Release(); }
        }
    }

    public void Dispose()
    {
        foreach (var slot in rooms.Values)
        {
            slot.Room.Clear();
            slot.Gate.Dispose();
        }
        rooms.Clear();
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
        internal Dictionary<string, OcsBlob> Staged { get; } = new(StringComparer.Ordinal);
        internal Dictionary<(Guid Client, Guid Prefix), long> Clocks { get; } = [];
        internal Queue<Receipt> Receipts { get; } = new();
    }

    private int stagedBytes;
    private int stagedCount;

    internal string Id { get; private set; } = "";
    internal string Format { get; private set; } = OcsFormats.Excel;
    internal long Generation { get; private set; }
    internal uint ContentVersion { get; private set; }
    private DocumentAuthorizationBinding? policy;
    private string? path;
    internal long Sequence { get; private set; }
    internal int Count => members.Count;
    internal bool IsEmpty => Count == 0 && !Pending;

    internal bool CanWrite(string participant) => members[participant].CanWrite;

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
        Remove("m:" + participant);
        if (member.Receipts.Count != 0) Remove(ReceiptKey(participant));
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
        foreach (var member in members.Values)
            foreach (var blob in member.Staged.Values) blob.Dispose();
        members.Clear();
        participants.Clear();
        deadlines.Clear();
        stagedBytes = stagedCount = 0;
        ClearAlternates();
        ReleaseManifest();
        removedWordParts.Clear();
        pendingSince = lastWordEdit = null;
        history.Clear();
        lastRevision = indexSavedRevision = partialWorkbookRevision = null;
        Sequence = HostSequence = 0;
        Id = "";
        Generation = ContentVersion = 0;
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

    internal bool Matches(DocumentHead head) =>
        Generation == head.LifecycleGeneration && ContentVersion == head.ContentVersion &&
        path == head.Path && policy == head.Security.AuthorizationPolicy;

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
