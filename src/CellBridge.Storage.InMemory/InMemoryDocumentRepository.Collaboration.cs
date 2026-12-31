using System.Collections.Immutable;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Storage.InMemory;

public sealed partial class InMemoryDocumentRepository : ICollaborationStateReader
{
    async ValueTask<CollaborationState?> ICollaborationStateReader.ReadRoomStateAsync(Guid resourceId, CancellationToken ct)
    {
        if (!TryDocument(resourceId, ct, out var entry)) return null;
        await entry.Guard.WaitAsync(ct);
        try { return entry.Collaboration?.State; }
        finally { entry.Guard.Release(); }
    }

    private ImmutableSortedSet<(DateTime ExpiresUtc, Guid ResourceId)> _collaborationExpirations = [];

    private sealed record CollaborationRoom(CollaborationState State,
        ImmutableDictionary<string, CollaborationRecord> Records,
        ImmutableDictionary<long, ImmutableList<string>> Changes);

    public async ValueTask<PendingCollaborationRead?> ReadPendingCollaborationAsync(Guid resourceId,
        CancellationToken cancellationToken = default)
    {
        if (!TryDocument(resourceId, cancellationToken, out var entry)) return null;
        CollaborationRoom? room;
        await entry.Guard.WaitAsync(cancellationToken);
        try { room = entry.Collaboration; }
        finally { entry.Guard.Release(); }
        if (room is not { State.Pending: true }) return null;

        DateTime? latest = null;
        foreach (var record in room.Records.Values)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (record.Key.StartsWith(PendingCollaborationRead.MemberPrefix, StringComparison.Ordinal))
                latest = PendingCollaborationRead.LatestExpiry(latest, record.Header.Span);
        }
        return new(room.State, latest);
    }

    public async ValueTask<CollaborationRead> ReadCollaborationAsync(Guid resourceId, CollaborationCursor? after,
        CancellationToken cancellationToken = default)
    {
        if (!TryDocument(resourceId, cancellationToken, out var entry)) return CollaborationRead.Empty;
        CollaborationRoom? room;
        await entry.Guard.WaitAsync(cancellationToken);
        try { room = entry.Collaboration; }
        finally { entry.Guard.Release(); }
        if (room is null) return CollaborationRead.Empty;

        var current = room.State.Cursor;
        if (after is not { } cursor || cursor.Epoch != current.Epoch || cursor.Version > current.Version ||
            cursor.Version < current.Version - CollaborationChange.RetainedVersions)
        {
            var snapshot = ImmutableList.CreateBuilder<CollaborationRecord>();
            foreach (var record in room.Records.Values)
            {
                cancellationToken.ThrowIfCancellationRequested();
                snapshot.Add(record);
            }
            return new(room.State, true, snapshot.ToImmutable(), []);
        }
        if (cursor.Version == current.Version) return new(room.State, false, [], []);

        var records = ImmutableList.CreateBuilder<CollaborationRecord>();
        var removed = ImmutableList.CreateBuilder<string>();
        var seen = ImmutableHashSet.CreateBuilder<string>(StringComparer.Ordinal);
        for (var version = current.Version; version > cursor.Version; version--)
        {
            if (!room.Changes.TryGetValue(version, out var keys)) continue;
            foreach (var key in keys)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!seen.Add(key)) continue;
                if (room.Records.TryGetValue(key, out var record)) records.Add(record);
                else removed.Add(key);
            }
        }
        return new(room.State, false, records.ToImmutable(), removed.ToImmutable());
    }

    public async ValueTask<bool> TryApplyCollaborationAsync(Guid resourceId, long expectedStateVersion,
        CollaborationChange change, CancellationToken cancellationToken = default)
    {
        if (!TryDocument(resourceId, cancellationToken, out var entry)) return false;
        await entry.Guard.WaitAsync(cancellationToken);
        try
        {
            var head = entry.Head;
            if (head.StateVersion != expectedStateVersion ||
                !change.Matches(entry.Collaboration?.State, head, head.ContentVersion)) return false;
            var room = PrepareCollaborationRoom(entry.Collaboration, change, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            SetCollaborationRoom(entry, room);
            return true;
        }
        finally { entry.Guard.Release(); }
    }

    public async ValueTask<int> ExpireCollaborationAsync(DateTime utcNow, int limit,
        CancellationToken cancellationToken = default)
    {
        EnsureOnline(cancellationToken);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(limit);
        if (utcNow.Kind != DateTimeKind.Utc) throw new ArgumentException("The expiry cutoff must be UTC.", nameof(utcNow));
        // Inspect a stable prefix and recheck each deadline under its own
        // document guard. Renewals and other rooms can proceed during a sweep.
        var expired = 0;
        var inspected = 0;
        foreach (var candidate in Volatile.Read(ref _collaborationExpirations))
        {
            if (candidate.ExpiresUtc > utcNow || inspected++ == limit) break;
            if (!TryDocument(candidate.ResourceId, cancellationToken, out var entry)) continue;
            await entry.Guard.WaitAsync(cancellationToken);
            try
            {
                if (entry.Collaboration?.State.ExpiresUtc != candidate.ExpiresUtc) continue;
                cancellationToken.ThrowIfCancellationRequested();
                SetCollaborationRoom(entry, null);
                expired++;
            }
            finally { entry.Guard.Release(); }
        }
        return expired;
    }

    private static CollaborationRoom? PrepareCollaborationRoom(CollaborationRoom? current, CollaborationChange change,
        CancellationToken cancellationToken)
    {
        if (change.Next is not { } next) return null;
        var records = current?.Records ?? ImmutableDictionary.Create<string, CollaborationRecord>(StringComparer.Ordinal);
        var changes = current?.Changes ?? ImmutableDictionary<long, ImmutableList<string>>.Empty;
        var keys = ImmutableList.CreateBuilder<string>();
        foreach (var record in change.Records)
        {
            cancellationToken.ThrowIfCancellationRequested();
            // Store owned copies. A record and its page list can then be shared across reads and room versions.
            var pages = ImmutableList.CreateBuilder<ReadOnlyMemory<byte>>();
            foreach (var page in record.Pages)
            {
                cancellationToken.ThrowIfCancellationRequested();
                pages.Add(page.ToArray());
            }
            records = records.SetItem(record.Key, new(record.Key, record.Header.ToArray(), pages.ToImmutable()));
            keys.Add(record.Key);
        }
        foreach (var key in change.Removed)
        {
            cancellationToken.ThrowIfCancellationRequested();
            records = records.Remove(key);
            keys.Add(key);
        }
        // The log only retains keys. A key missing from the current records is a removal.
        changes = changes.Remove(next.Cursor.Version - CollaborationChange.RetainedVersions);
        if (keys.Count != 0) changes = changes.Add(next.Cursor.Version, keys.ToImmutable());
        return new(next, records, changes);
    }

    private void SetCollaborationRoom(Entry entry, CollaborationRoom? room)
    {
        var previousExpiry = entry.Collaboration?.State.ExpiresUtc;
        var nextExpiry = room?.State.ExpiresUtc;
        if (previousExpiry != nextExpiry)
        {
            ImmutableInterlocked.Update(ref _collaborationExpirations, static (index, update) =>
            {
                if (update.previousExpiry is { } previous) index = index.Remove((previous, update.ResourceId));
                if (update.nextExpiry is { } next) index = index.Add((next, update.ResourceId));
                return index;
            }, (previousExpiry, nextExpiry, entry.Head.ResourceId));
        }
        entry.Collaboration = room;
    }
}
