using System.Collections.Concurrent;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;

namespace CellBridge.AspNetCore;

/// <summary>Owns the per-document gate shared by live edits and host publications.</summary>
internal sealed class OcsRoomRegistry(TimeProvider time, ILogger<OcsRoomRegistry>? logger = null)
    : IOfficeCollaborationWriteFence, IDisposable
{
    private const int MaxRooms = 256;
    private readonly ConcurrentDictionary<Guid, Slot> rooms = new();
    private int count;

    internal sealed class Slot
    {
        internal readonly SemaphoreSlim Gate = new(1, 1);
        internal OcsRoom? Room;
    }

    internal sealed class Lease(OcsRoomRegistry owner, Guid id, Slot slot) : IDisposable
    {
        private OcsRoomRegistry? store = owner;
        internal Slot Slot => slot;
        internal OcsRoom Room => slot.Room!;
        public void Dispose() => Interlocked.Exchange(ref store, null)?.Release(id, slot);
    }

    // An external writer needs the same gate as a concurrent first join. Its temporary
    // slot does not consume a room or keep the document in memory after publication.
    public async ValueTask<IDisposable?> TryAcquireWriteAsync(DocumentHead head, CancellationToken cancellationToken)
    {
        var lease = await AcquireAsync(head.ResourceId, create: true, cancellationToken);
        if (lease!.Slot.Room is not { Pending: true } room || room.Generation != head.LifecycleGeneration)
            return lease;
        lease.Dispose();
        return null;
    }

    public async ValueTask<IDisposable> AcquirePolicyChangeAsync(Guid resourceId, CancellationToken cancellationToken) =>
        (await AcquireAsync(resourceId, create: true, cancellationToken))!;

    internal async ValueTask<Lease?> EnterRoomAsync(Guid resourceId, bool create, CancellationToken ct)
    {
        var lease = await AcquireAsync(resourceId, create, ct);
        if (lease is null || lease.Slot.Room is not null) return lease;
        if (create)
        {
            if (Volatile.Read(ref count) >= MaxRooms) RemoveExpired();
            if (Interlocked.Increment(ref count) <= MaxRooms)
            {
                lease.Slot.Room = new();
                return lease;
            }
            Interlocked.Decrement(ref count);
        }
        lease.Dispose();
        return null;
    }

    private async ValueTask<Lease?> AcquireAsync(Guid id, bool create, CancellationToken ct)
    {
        while (true)
        {
            ct.ThrowIfCancellationRequested();
            if (!rooms.TryGetValue(id, out var slot))
            {
                if (!create) return null;
                slot = rooms.GetOrAdd(id, static _ => new Slot());
            }
            await slot.Gate.WaitAsync(ct);
            // A previous holder may have retired this slot while we waited.
            if (rooms.TryGetValue(id, out var current) && current == slot)
            {
                Expire(id, slot, time.GetUtcNow());
                return new(this, id, slot);
            }
            slot.Gate.Release();
        }
    }

    private void Release(Guid id, Slot slot)
    {
        try
        {
            if (slot.Room is not { IsEmpty: false } && rooms.TryRemove(new KeyValuePair<Guid, Slot>(id, slot)) &&
                slot.Room is { } room)
            {
                room.Clear();
                Interlocked.Decrement(ref count);
            }
        }
        finally { slot.Gate.Release(); }
    }

    private void RemoveExpired()
    {
        var now = time.GetUtcNow();
        foreach (var (id, slot) in rooms)
        {
            if (!slot.Gate.Wait(0)) continue;
            try { Expire(id, slot, now); }
            finally { Release(id, slot); }
        }
    }

    private void Expire(Guid id, Slot slot, DateTimeOffset now)
    {
        if (slot.Room?.Expire(now) == true)
            logger?.LogWarning("Discarded uncheckpointed Office revisions for {ResourceId} after the rejoin period.", id);
    }

    internal void Sweep() => RemoveExpired();

    public void Dispose()
    {
        foreach (var (id, slot) in rooms)
        {
            if (slot.Room is { Pending: true })
                logger?.LogWarning("Host stopped with uncheckpointed Office revisions for {ResourceId}.", id);
            slot.Room?.Clear();
            slot.Gate.Dispose();
        }
        rooms.Clear();
    }
}

internal sealed class OcsRoomMaintenance(OcsRoomRegistry rooms, TimeProvider time) : BackgroundService
{
    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        using var timer = new PeriodicTimer(TimeSpan.FromSeconds(5), time);
        try
        {
            while (await timer.WaitForNextTickAsync(stoppingToken)) rooms.Sweep();
        }
        catch (OperationCanceledException) when (stoppingToken.IsCancellationRequested) { }
    }
}

internal sealed partial class OcsRoom
{
    private const int MaxClients = 32;
    private readonly Dictionary<string, Member> members = new(StringComparer.Ordinal);
    private sealed record Member(Guid Ticket, string ClientId, DateTimeOffset Expires)
    {
        internal Dictionary<string, OcsBlob> Staged { get; } = new(StringComparer.Ordinal);
        internal Dictionary<(Guid Client, Guid Prefix), long> Clocks { get; } = [];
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
    private DateTimeOffset? rejoinUntil;
    internal bool IsEmpty => Count == 0 && !Pending;

    internal void Leave(string participant, DateTimeOffset now)
    {
        if (!members.Remove(participant, out var member)) return;
        if (Count == 0 && Pending) rejoinUntil = now.AddMinutes(5);
        foreach (var blob in member.Staged.Values)
        {
            stagedBytes -= blob.ReservedBytes;
            stagedCount--;
            blob.Dispose();
        }
    }

    internal void Clear()
    {
        foreach (var id in members.Keys) Leave(id, DateTimeOffset.MinValue);
        foreach (var value in Alternate.Values) value.Blob.Dispose();
        Alternate.Clear();
        Main.Clear();
        Presentation?.Dispose();
        Presentation = null;
        history.Clear();
        receipts.Clear();
        AlternateBytes = 0;
        ExpandedBytes = 0;
        lastRevision = null;
        rejoinUntil = null;
        Sequence = HostSequence = 0;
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
            if (staged.TryAdd(id, blob)) blob.Retain();
        stagedBytes = size;
        stagedCount = count;
        return new(200, new { BlobTtl = Math.Max(0, (int)(members[participant].Expires - now).TotalSeconds) });
    }

    internal bool Expire(DateTimeOffset now)
    {
        foreach (var (id, member) in members)
            if (member.Expires <= now) Leave(id, now);
        if (rejoinUntil is null || rejoinUntil > now) return false;
        Clear();
        return true;
    }

    internal bool Matches(DocumentHead head) =>
        Generation == head.LifecycleGeneration && ContentVersion == head.ContentVersion &&
        path == head.Path && policy == head.Security.AuthorizationPolicy;

    internal string? Join(DocumentHead head, OcsTicket ticket, string client, string? requestedSession, bool existing, string format = OcsFormats.Excel)
    {
        if (IsEmpty || !Matches(head))
        {
            if (existing || requestedSession is not null) return null;
            // After a policy migration retire every previous proof. A freshly
            // authorized participant can still checkpoint the same document bytes.
            if (Pending && Generation == head.LifecycleGeneration)
            {
                if (ContentVersion != head.ContentVersion) return null;
                foreach (var old in members.Keys) Leave(old, DateTimeOffset.MinValue);
                receipts.Clear();
            }
            else
            {
                Clear();
                Sequence = HostSequence = 1;
            }
            Generation = head.LifecycleGeneration;
            ContentVersion = head.ContentVersion;
            path = head.Path;
            policy = head.Security.AuthorizationPolicy;
            Format = format;
            Id = Guid.NewGuid().ToString("D");
        }
        else if (format != Format || requestedSession is not null && requestedSession != Id) return null;

        foreach (var (key, member) in members)
            if (member.Ticket == ticket.Id && member.ClientId == client) return key;
        if (Count >= MaxClients) return null;
        var id = Guid.NewGuid().ToString("D");
        rejoinUntil = null;
        members.Add(id, new(ticket.Id, client, ticket.ExpiresUtc));
        return id;
    }

    internal bool IsMember(string client, string session, string participant, Guid proofTicket, DateTimeOffset now) =>
        session == Id && members.TryGetValue(participant, out var member) &&
        member.ClientId == client && member.Ticket == proofTicket && member.Expires > now;

    // The session proof and the new write grant were checked under this gate.
    internal void Renew(string participant, OcsTicket ticket)
    {
        members[participant] = members[participant] with { Ticket = ticket.Id, Expires = ticket.ExpiresUtc };
    }
}
