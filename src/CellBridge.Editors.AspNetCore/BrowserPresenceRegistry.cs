using System.Diagnostics.CodeAnalysis;
using System.Security.Cryptography;
using System.Text.Json;
using System.Threading.Channels;
using CellBridge.AspNetCore;
using Microsoft.AspNetCore.WebUtilities;

namespace CellBridge.Editors.AspNetCore;

internal sealed class BrowserPresenceRegistry : IDisposable
{
    private const int MaxHostTabs = 2048;
    private const int MaxRoomTabs = 32;
    private const int MaxSubjectTabs = 8;
    private const int MaxPendingHandshakes = 64;
    private static readonly TimeSpan Lifetime = TimeSpan.FromSeconds(20);
    private static readonly TimeSpan CleanupInterval = TimeSpan.FromSeconds(5);

    private readonly Dictionary<Room, Dictionary<Tab, Entry>> _rooms = [];
    private readonly Dictionary<(string Scope, Tab Tab), Connection> _live = [];
    private readonly byte[] _scopeKey = RandomNumberGenerator.GetBytes(32);
    // The public collaborator ID and the actor's subscription scope have separate keys.
    private readonly byte[] _personKey = RandomNumberGenerator.GetBytes(32);
    private readonly TimeProvider _clock;
    private readonly ITimer _cleanup;
    private int _tabCount;
    private long _activity;
    private int _pendingHandshakes;

    internal BrowserPresenceRegistry(TimeProvider clock)
    {
        _clock = clock;
        _cleanup = clock.CreateTimer(_ => Expire(), null, CleanupInterval, CleanupInterval);
    }

    internal DateTimeOffset UtcNow => _clock.GetUtcNow();

    internal static string Mount(HttpRequest request, Guid mapping, int trailingSegments)
    {
        // Include the concrete route prefix as a group can have route parameters.
        var path = request.Path.Value.AsSpan().TrimEnd('/');
        for (var index = 0; index < trailingSegments; index++)
            path = path[..path.LastIndexOf('/')];
        var prefix = request.PathBase.Add(new PathString(path.ToString()));
        return WebEncoders.Base64UrlEncode(SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(new
        {
            mapping,
            path = prefix.Value,
        })));
    }

    internal string Scope(Room room, string subject) => Identifier(_scopeKey, room, subject);

    private static string Identifier(byte[] key, Room room, string subject) => WebEncoders.Base64UrlEncode(
        HMACSHA256.HashData(key, JsonSerializer.SerializeToUtf8Bytes(new { room.Mount, room.ResourceId, room.Generation, subject })));

    internal bool Update(Room room, CellBridgeActor actor, Guid? tabId, bool leave, DateTimeOffset? authExpiry,
        bool hasLocation, Position? position, string version)
    {
        var tab = new Tab(actor.Identity.Subject, tabId);
        lock (_rooms)
        {
            var now = UtcNow;
            if (!_rooms.TryGetValue(room, out var tabs))
            {
                if (leave || authExpiry <= now || _tabCount >= MaxHostTabs) return false;
                _rooms.Add(room, tabs = []);
            }

            ExpireTabs(tabs, now);
            if (leave || authExpiry <= now)
            {
                RemoveTab(tabs, tab);
                if (tabs.Count == 0) _rooms.Remove(room);
                return false;
            }

            var expiresAt = now + Lifetime;
            if (authExpiry is { } ticketExpiry && ticketExpiry < expiresAt) expiresAt = ticketExpiry;
            var changed = false;
            if (!tabs.TryGetValue(tab, out var entry))
            {
                if (_tabCount >= MaxHostTabs || tabs.Count >= MaxRoomTabs ||
                    tabs.Keys.Count(other => other.Subject == tab.Subject) >= MaxSubjectTabs)
                {
                    if (tabs.Count == 0) _rooms.Remove(room);
                    return false;
                }

                tabs.Add(tab, entry = new(new(tab, actor), Identifier(_personKey, room, tab.Subject)));
                _tabCount++;
                changed = true;
            }
            else if (entry.Participant.Actor.Identity != actor.Identity || entry.Participant.Actor.CanCreate != actor.CanCreate)
            {
                entry.Participant = new(tab, actor);
                changed = true;
            }

            // Renewal preserves the participant checked by in-flight reads. A timer in
            // a second tab must not take over the cursor of the tab that just moved.
            entry.ExpiresAt = expiresAt;
            // An HTTP request sent before the socket published can arrive after it.
            // Keep renewing the lease, but let the live connection own the cursor.
            if (hasLocation && entry.Connection?.HasPublishedPosition != true)
            {
                var current = position?.Version == version ? position : null;
                changed |= entry.Position != current;
                entry.Position = current;
            }
            if (changed)
            {
                entry.Activity = ++_activity;
                Notify(tabs, exceptSubject: tab.Subject);
            }
            return tabId is { } id && id != Guid.Empty;
        }
    }

    internal Participant[] Peers(Room room, string subject)
    {
        lock (_rooms)
        {
            if (!_rooms.TryGetValue(room, out var tabs)) return [];
            var now = UtcNow;
            return tabs.Values.Where(entry => entry.Participant.Tab.Subject != subject && entry.ExpiresAt > now)
                .Select(entry => entry.Participant).ToArray();
        }
    }

    internal Collaborator[] Collaborators(Room room, HashSet<Participant> allowed, string version)
    {
        if (allowed.Count == 0) return [];
        lock (_rooms)
        {
            if (!_rooms.TryGetValue(room, out var tabs)) return [];
            var now = UtcNow;
            var collaborators = new List<Collaborator>();
            var subjects = new HashSet<string>(StringComparer.Ordinal);
            foreach (var entry in tabs.Values.OrderByDescending(entry => entry.Activity))
            {
                var participant = entry.Participant;
                if (entry.ExpiresAt <= now || !allowed.Contains(participant)) continue;
                var identity = participant.Actor.Identity;
                var name = identity.DisplayName?.Trim();
                if (string.IsNullOrEmpty(name) || StringComparer.OrdinalIgnoreCase.Equals(name, identity.Subject.Trim()) ||
                    StringComparer.OrdinalIgnoreCase.Equals(name, identity.Login.Trim()) || !subjects.Add(identity.Subject))
                    continue;

                collaborators.Add(new(entry.PersonId, name.Length <= 160 ? name : name[..160],
                    entry.Position is { } position && position.Version == version ? position.Location : null));
            }

            return collaborators.OrderBy(peer => peer.Name, StringComparer.Ordinal)
                .ThenBy(peer => peer.Id, StringComparer.Ordinal).ToArray();
        }
    }

    internal bool TryBeginHandshake()
    {
        if (Interlocked.Increment(ref _pendingHandshakes) <= MaxPendingHandshakes) return true;
        EndHandshake();
        return false;
    }

    internal void EndHandshake() => Interlocked.Decrement(ref _pendingHandshakes);

    internal Connection? Attach(Room room, Tab tab, string scope)
    {
        lock (_rooms)
        {
            if (!TryGetTab(room, tab, out _, out var entry) || entry.ExpiresAt <= UtcNow ||
                entry.Connection is not null) return null;
            entry.Connection = new(room, tab, scope);
            _live.Add((scope, tab), entry.Connection);
            return entry.Connection;
        }
    }

    internal bool TryRenew(string mount, Guid id, CellBridgeActor actor, string scope, Guid tabId, DateTimeOffset? authExpiry)
    {
        var tab = new Tab(actor.Identity.Subject, tabId);
        lock (_rooms)
        {
            var now = UtcNow;
            if (!_live.TryGetValue((scope, tab), out var connection) ||
                connection.Room.Mount != mount || connection.Room.ResourceId != id ||
                !TryGetTab(connection.Room, tab, out _, out var entry) || entry.ExpiresAt <= now || authExpiry <= now ||
                entry.Participant.Actor.Identity != actor.Identity || entry.Participant.Actor.CanCreate != actor.CanCreate)
                return false;

            var expiresAt = now + Lifetime;
            entry.ExpiresAt = authExpiry is { } expiry && expiry < expiresAt ? expiry : expiresAt;
            return true;
        }
    }

    internal bool IsAttached(Connection connection)
    {
        lock (_rooms)
        {
            return TryGetTab(connection.Room, connection.Tab, out _, out var entry) &&
                ReferenceEquals(entry.Connection, connection) && entry.ExpiresAt > UtcNow;
        }
    }

    internal void UpdatePosition(Connection connection, Position position, string version)
    {
        lock (_rooms)
        {
            if (!TryGetTab(connection.Room, connection.Tab, out var tabs, out var entry) ||
                !ReferenceEquals(entry.Connection, connection) || entry.ExpiresAt <= UtcNow) return;

            connection.HasPublishedPosition = true;
            var current = position.Location is not null && position.Version == version ? position : null;
            var wasActive = !tabs.Values.Any(other => other.Participant.Tab.Subject == connection.Tab.Subject &&
                other.Activity > entry.Activity && other.ExpiresAt > UtcNow);
            entry.Activity = ++_activity;
            if (Equals(entry.Position, current) && wasActive) return;
            entry.Position = current;
            Notify(tabs, exceptSubject: connection.Tab.Subject);
        }
    }

    internal void Detach(Connection connection)
    {
        lock (_rooms)
        {
            if (!TryGetTab(connection.Room, connection.Tab, out var tabs, out var entry) ||
                !ReferenceEquals(entry.Connection, connection)) return;

            entry.Connection = null;
            entry.Position = null;
            Stop(connection);
            Notify(tabs, exceptSubject: connection.Tab.Subject);
        }
    }

    internal bool IsRegistered(Room room, Tab tab)
    {
        lock (_rooms)
        {
            return TryGetTab(room, tab, out _, out var entry) && entry.ExpiresAt > UtcNow;
        }
    }

    internal void RemoveActor(string mount, Guid resourceId, string subject)
    {
        lock (_rooms)
        {
            foreach (var (room, tabs) in _rooms)
            {
                if (room.Mount != mount || room.ResourceId != resourceId) continue;
                foreach (var tab in tabs.Keys)
                    if (tab.Subject == subject) RemoveTab(tabs, tab);
                if (tabs.Count == 0) _rooms.Remove(room);
            }
        }
    }

    internal void Remove(Room room, Participant participant)
    {
        lock (_rooms)
        {
            // A heartbeat can replace the entry while its earlier access check is in flight.
            if (!TryGetTab(room, participant.Tab, out var tabs, out var entry) ||
                !ReferenceEquals(entry.Participant, participant)) return;

            RemoveTab(tabs, participant.Tab);
            if (tabs.Count == 0) _rooms.Remove(room);
        }
    }

    private bool TryGetTab(Room room, Tab tab,
        [NotNullWhen(true)] out Dictionary<Tab, Entry>? tabs, [NotNullWhen(true)] out Entry? entry)
    {
        entry = null;
        return _rooms.TryGetValue(room, out tabs) && tabs.TryGetValue(tab, out entry);
    }

    private void Expire()
    {
        lock (_rooms)
        {
            var now = UtcNow;
            foreach (var (room, tabs) in _rooms)
            {
                ExpireTabs(tabs, now);
                if (tabs.Count == 0) _rooms.Remove(room);
            }
        }
    }

    private void ExpireTabs(Dictionary<Tab, Entry> tabs, DateTimeOffset now)
    {
        foreach (var (tab, entry) in tabs)
            if (entry.ExpiresAt <= now) RemoveTab(tabs, tab);
    }

    private void RemoveTab(Dictionary<Tab, Entry> tabs, Tab tab)
    {
        if (!tabs.Remove(tab, out var entry)) return;
        _tabCount--;
        if (entry.Connection is { } connection) Stop(connection);
        Notify(tabs);
    }

    private void Stop(Connection connection)
    {
        _live.Remove((connection.Scope, connection.Tab));
        connection.Stop();
    }

    private static void Notify(Dictionary<Tab, Entry> tabs, string? exceptSubject = null)
    {
        foreach (var entry in tabs.Values)
        {
            if (entry.Participant.Tab.Subject != exceptSubject)
                entry.Connection?.Signal();
        }
    }

    public void Dispose() => _cleanup.Dispose();

    internal readonly record struct Room(string Mount, Guid ResourceId, long Generation);
    internal readonly record struct Tab(string Subject, Guid? Id);
    internal sealed record Participant(Tab Tab, CellBridgeActor Actor);
    internal sealed record Position(string Version, BrowserPresenceLocation? Location);
    internal sealed record Collaborator(string Id, string Name, BrowserPresenceLocation? Location);

    private sealed class Entry(Participant participant, string personId)
    {
        internal Participant Participant { get; set; } = participant;
        internal DateTimeOffset ExpiresAt { get; set; }
        internal string PersonId { get; } = personId;
        internal long Activity { get; set; }
        internal Position? Position { get; set; }
        internal Connection? Connection { get; set; }
    }

    internal sealed class Connection(Room room, Tab tab, string scope)
    {
        private readonly Channel<byte> _changes = Channel.CreateBounded<byte>(new BoundedChannelOptions(1)
        {
            FullMode = BoundedChannelFullMode.DropWrite,
            SingleReader = true,
        });
        private readonly TaskCompletionSource _closed = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private Position? _pendingPosition;

        internal string Scope { get; } = scope;
        internal Room Room { get; } = room;
        internal Tab Tab { get; } = tab;
        internal bool HasPublishedPosition { get; set; }
        internal Task Closed => _closed.Task;
        internal void Stop() => _closed.TrySetResult();
        internal void Signal() => _changes.Writer.TryWrite(0);

        internal ValueTask<byte> WaitForChangeAsync(CancellationToken ct) => _changes.Reader.ReadAsync(ct);
        internal Position? TakePosition() => Interlocked.Exchange(ref _pendingPosition, null);

        internal void Receive(Position position)
        {
            Interlocked.Exchange(ref _pendingPosition, position);
            Signal();
        }
    }
}
