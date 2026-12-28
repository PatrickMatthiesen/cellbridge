using System.Collections.Concurrent;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;

namespace CellBridge.AspNetCore;

/// <summary>Serializes one document's transitions. The caller streams the selected response after release.</summary>
internal interface IOcsRoomStore : IOfficeCollaborationWriteFence
{
    ValueTask<OcsReply> ExecuteAsync(Guid resourceId, bool create,
        Func<OcsRoom, CancellationToken, ValueTask<OcsReply>> transition, CancellationToken cancellationToken);
}

internal sealed class InMemoryOcsRoomStore(TimeProvider time) : IOcsRoomStore, IDisposable
{
    private const int MaxRooms = 256;
    private readonly ConcurrentDictionary<Guid, Slot> rooms = new();
    private int count;

    private sealed class Slot
    {
        internal readonly SemaphoreSlim Gate = new(1, 1);
        internal OcsRoom? Room;
    }

    private sealed class Lease(InMemoryOcsRoomStore owner, Guid id, Slot slot) : IDisposable
    {
        private InMemoryOcsRoomStore? store = owner;
        internal Slot Slot => slot;
        public void Dispose() => Interlocked.Exchange(ref store, null)?.Release(id, slot);
    }

    // An external writer needs the same gate as a concurrent first join. Its temporary
    // slot does not consume a room or keep the document in memory after publication.
    public async ValueTask<IDisposable?> TryAcquireWriteAsync(DocumentHead head, CancellationToken cancellationToken)
    {
        var lease = await AcquireAsync(head.ResourceId, create: true, cancellationToken);
        if (lease!.Slot.Room is not { Pending: not null } room || room.Generation != head.LifecycleGeneration)
            return lease;
        lease.Dispose();
        return null;
    }

    public async ValueTask<OcsReply> ExecuteAsync(Guid resourceId, bool create,
        Func<OcsRoom, CancellationToken, ValueTask<OcsReply>> transition, CancellationToken cancellationToken)
    {
        using var lease = await AcquireAsync(resourceId, create, cancellationToken);
        if (lease is null) return new(409);
        if (lease.Slot.Room is null)
        {
            if (!create) return new(409);
            if (Volatile.Read(ref count) >= MaxRooms) RemoveExpired();
            if (Interlocked.Increment(ref count) > MaxRooms)
            {
                Interlocked.Decrement(ref count);
                return new(503);
            }
            lease.Slot.Room = new();
        }
        return await transition(lease.Slot.Room, cancellationToken);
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
                slot.Room?.Expire(time.GetUtcNow());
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
            try { slot.Room?.Expire(now); }
            finally { Release(id, slot); }
        }
    }

    internal async Task MaintainAsync(Func<OcsRoom, CancellationToken, Task> flush, bool stopping, CancellationToken ct)
    {
        foreach (var (id, slot) in rooms)
        {
            if (!await slot.Gate.WaitAsync(stopping ? Timeout.Infinite : 0, ct)) continue;
            try
            {
                if (!rooms.TryGetValue(id, out var current) || current != slot || slot.Room is not { } room) continue;
                var now = time.GetUtcNow();
                if (room.Pending is { } pending && (stopping || pending.Due <= now))
                    await flush(room, ct);
                room.Expire(now);
            }
            finally { Release(id, slot); }
        }
    }

    public void Dispose()
    {
        foreach (var slot in rooms.Values)
        {
            slot.Room?.Clear();
            slot.Gate.Dispose();
        }
        rooms.Clear();
    }
}

/// <summary>Releases expired staging pages and checkpoints quiet rooms while the writer still has a lease.</summary>
internal sealed class OcsRoomMaintenance(InMemoryOcsRoomStore rooms, OcsCheckpoint checkpoint, TimeProvider time,
    ILogger<OcsRoomMaintenance> logger) : BackgroundService
{
    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        using var timer = new PeriodicTimer(TimeSpan.FromSeconds(5), time);
        try
        {
            while (await timer.WaitForNextTickAsync(stoppingToken))
                await rooms.MaintainAsync(FlushAsync, stopping: false, stoppingToken);
        }
        catch (OperationCanceledException) when (stoppingToken.IsCancellationRequested)
        {
            // StopAsync makes a final checkpoint attempt with the host's shutdown deadline.
        }
    }

    public override async Task StopAsync(CancellationToken cancellationToken)
    {
        await base.StopAsync(cancellationToken);
        await rooms.MaintainAsync(FlushAsync, stopping: true, cancellationToken);
    }

    private async Task FlushAsync(OcsRoom room, CancellationToken ct)
    {
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(ct);
        deadline.CancelAfter(TimeSpan.FromSeconds(10));
        try
        {
            if (await checkpoint.FlushAsync(room, deadline.Token)) return;
            logger.LogWarning("Office collaboration could not checkpoint pending revisions for {ResourceId}.",
                room.Pending?.Ticket.ResourceId);
        }
        catch (Exception error) when (!ct.IsCancellationRequested)
        {
            logger.LogWarning("Office collaboration checkpoint for {ResourceId} failed with {ErrorType}.",
                room.Pending?.Ticket.ResourceId, error.GetType().Name);
        }
        room.RetryAfter(time.GetUtcNow().AddMinutes(1));
    }
}

internal sealed partial class OcsRoom
{
    private const int MaxClients = 32;
    private readonly Dictionary<string, Member> members = new(StringComparer.Ordinal);
    private sealed record Member(Guid Ticket, string ClientId, DateTimeOffset Expires)
    {
        internal Dictionary<string, OcsBlob> Staged { get; } = new(StringComparer.Ordinal);
        internal OcsClock? Clock { get; set; }
    }

    private int stagedBytes;
    private int stagedCount;

    internal string Id { get; private set; } = "";
    internal long Generation { get; private set; }
    internal uint ContentVersion { get; private set; }
    private DocumentAuthorizationBinding? policy;
    private string? path;
    internal long Sequence { get; private set; }
    internal int Count => members.Count;
    internal void RetryAfter(DateTimeOffset due)
    {
        if (Pending is { } pending) Pending = pending with { Due = due };
    }
    internal bool IsEmpty => Count == 0;
    internal void Leave(string participant)
    {
        if (!members.Remove(participant, out var member)) return;
        foreach (var blob in member.Staged.Values)
        {
            stagedBytes -= blob.ReservedBytes;
            stagedCount--;
            blob.Dispose();
        }
    }

    internal void Clear()
    {
        foreach (var id in members.Keys) Leave(id);
        foreach (var value in Alternate.Values) value.Blob.Dispose();
        Alternate.Clear();
        Main.Clear();
        history.Clear();
        Log = null;
        Pending = null;
        VerifiedSheet = null;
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

    internal void Expire(DateTimeOffset now)
    {
        foreach (var (id, member) in members)
            if (member.Expires <= now) Leave(id);
    }

    internal bool Matches(DocumentHead head) =>
        Generation == head.LifecycleGeneration && ContentVersion == head.ContentVersion &&
        path == head.Path && policy == head.Security.AuthorizationPolicy;

    internal string? Join(DocumentHead head, OcsTicket ticket, string client, string? requestedSession, bool existing)
    {
        if (IsEmpty || !Matches(head))
        {
            if (existing || requestedSession is not null) return null;
            Clear();
            Generation = head.LifecycleGeneration;
            ContentVersion = head.ContentVersion;
            path = head.Path;
            policy = head.Security.AuthorizationPolicy;
            Id = Guid.NewGuid().ToString("D");
            Sequence = HostSequence = 1;
        }
        else if (requestedSession is not null && requestedSession != Id) return null;

        foreach (var (key, member) in members)
            if (member.Ticket == ticket.Id && member.ClientId == client) return key;
        if (Count >= MaxClients) return null;
        var id = Guid.NewGuid().ToString("D");
        members.Add(id, new(ticket.Id, client, ticket.ExpiresUtc));
        return id;
    }

    internal bool Contains(OcsTicket ticket, string client, string session, string participant) =>
        session == Id && members.TryGetValue(participant, out var member) &&
        member.Ticket == ticket.Id && member.ClientId == client;

    // Called under the room gate after validating the session proof and the new write grant.
    // Keep the participant's staged blobs, replay history and clock across the handoff.
    internal bool TryRenew(OcsTicket ticket, string client, string session, string participant, DateTimeOffset now)
    {
        if (session != Id || !members.TryGetValue(participant, out var member) || member.ClientId != client ||
            member.Expires <= now || !OcsAccess.CanRenew(ticket, member.Expires)) return false;
        members[participant] = member with { Ticket = ticket.Id, Expires = ticket.ExpiresUtc };
        if (Pending is { } pending && pending.Ticket.Id == member.Ticket && pending.Client == client)
            Pending = pending with { Ticket = ticket };
        return true;
    }
}
