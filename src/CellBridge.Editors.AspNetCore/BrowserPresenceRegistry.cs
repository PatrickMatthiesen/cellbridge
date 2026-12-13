using System.Security.Cryptography;
using System.Text.Json;
using CellBridge.AspNetCore;
using Microsoft.AspNetCore.WebUtilities;

namespace CellBridge.Editors.AspNetCore;

internal sealed class BrowserPresenceRegistry : IDisposable
{
    private const int MaxHostTabs = 2048;
    private const int MaxRoomTabs = 32;
    private const int MaxSubjectTabs = 8;
    private static readonly TimeSpan Lifetime = TimeSpan.FromSeconds(20);
    private static readonly TimeSpan CleanupInterval = TimeSpan.FromSeconds(5);

    private readonly Dictionary<Room, Dictionary<Tab, Participant>> _rooms = [];
    private readonly byte[] _scopeKey = RandomNumberGenerator.GetBytes(32);
    private readonly TimeProvider _clock;
    private readonly ITimer _cleanup;
    private int _tabCount;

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

    internal string Scope(Room room, string subject) => WebEncoders.Base64UrlEncode(HMACSHA256.HashData(_scopeKey,
        JsonSerializer.SerializeToUtf8Bytes(new { room.Mount, room.ResourceId, room.Generation, subject })));

    internal Participant[] Update(Room room, CellBridgeActor actor, Guid? tabId, bool leave, DateTimeOffset? authExpiry)
    {
        var tab = new Tab(actor.Identity.Subject, tabId);
        lock (_rooms)
        {
            var now = UtcNow;
            if (!_rooms.TryGetValue(room, out var tabs))
            {
                if (leave || authExpiry <= now || _tabCount >= MaxHostTabs) return [];
                _rooms.Add(room, tabs = []);
            }

            ExpireTabs(tabs, now);
            if (leave || authExpiry <= now)
                RemoveTab(tabs, tab);
            else if (tabs.ContainsKey(tab) || (_tabCount < MaxHostTabs && tabs.Count < MaxRoomTabs &&
                tabs.Keys.Count(other => other.Subject == tab.Subject) < MaxSubjectTabs))
            {
                var expiresAt = now + Lifetime;
                if (authExpiry is { } ticketExpiry && ticketExpiry < expiresAt) expiresAt = ticketExpiry;
                var participant = new Participant(tab, actor, expiresAt);
                if (tabs.TryAdd(tab, participant)) _tabCount++;
                else tabs[tab] = participant;
            }

            if (tabs.Count == 0) _rooms.Remove(room);
            return tabs.Values.Where(peer => peer.Tab.Subject != tab.Subject).ToArray();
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
            if (!_rooms.TryGetValue(room, out var tabs) || !tabs.TryGetValue(participant.Tab, out var current) ||
                !ReferenceEquals(current, participant)) return;
            RemoveTab(tabs, participant.Tab);
            if (tabs.Count == 0) _rooms.Remove(room);
        }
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

    private void ExpireTabs(Dictionary<Tab, Participant> tabs, DateTimeOffset now)
    {
        foreach (var (tab, participant) in tabs)
            if (participant.ExpiresAt <= now) RemoveTab(tabs, tab);
    }

    private void RemoveTab(Dictionary<Tab, Participant> tabs, Tab tab)
    {
        if (tabs.Remove(tab)) _tabCount--;
    }

    public void Dispose() => _cleanup.Dispose();

    internal readonly record struct Room(string Mount, Guid ResourceId, long Generation);
    internal readonly record struct Tab(string Subject, Guid? Id);
    internal sealed record Participant(Tab Tab, CellBridgeActor Actor, DateTimeOffset ExpiresAt);
}
