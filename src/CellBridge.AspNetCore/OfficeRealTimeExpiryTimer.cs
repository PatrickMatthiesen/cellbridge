namespace CellBridge.AspNetCore;

// Arm only the earliest deadline. The callback schedules the next deadline.
internal sealed class OfficeRealTimeExpiryTimer(TimeProvider time, Action expire) : IDisposable
{
    private readonly object _sync = new();
    private DateTimeOffset _next = DateTimeOffset.MaxValue;
    private ITimer? _timer;
    private bool _disposed;

    internal void Schedule(DateTimeOffset deadline)
    {
        lock (_sync)
        {
            if (_disposed || deadline >= _next) return;
            _next = deadline;
            if (_timer is null)
            {
                // The singleton timer must not retain the first HTTP request.
                using var flow = ExecutionContext.SuppressFlow();
                _timer = time.CreateTimer(OnElapsed, null, Timeout.InfiniteTimeSpan, Timeout.InfiniteTimeSpan);
            }
            var delay = deadline - time.GetUtcNow();
            _timer.Change(delay < TimeSpan.FromMilliseconds(1) ? TimeSpan.FromMilliseconds(1) : delay,
                Timeout.InfiniteTimeSpan);
        }
    }

    private void OnElapsed(object? state)
    {
        lock (_sync)
        {
            if (_disposed) return;
            _next = DateTimeOffset.MaxValue;
        }
        expire();
    }

    public void Dispose()
    {
        lock (_sync)
        {
            _disposed = true;
            _timer?.Dispose();
        }
    }
}

// Both stores update the index alongside membership under their own lock.
internal sealed class OfficeRealTimeTicketExpirations
{
    private readonly SortedSet<(DateTimeOffset Expires, string ConnectionId)> deadlines = new(
        Comparer<(DateTimeOffset Expires, string ConnectionId)>.Create((left, right) =>
        {
            int order = left.Expires.CompareTo(right.Expires);
            return order != 0 ? order : StringComparer.Ordinal.Compare(left.ConnectionId, right.ConnectionId);
        }));

    internal DateTimeOffset Next => deadlines.Count == 0 ? DateTimeOffset.MaxValue : deadlines.Min.Expires;

    internal void Add(OfficeRealTimeTicket ticket, string connectionId) => deadlines.Add((ticket.ExpiresUtc, connectionId));

    internal void Remove(OfficeRealTimeTicket ticket, string connectionId) => deadlines.Remove((ticket.ExpiresUtc, connectionId));

    internal bool TryGetExpired(DateTimeOffset now, out string connectionId)
    {
        var first = deadlines.Min;
        if (deadlines.Count > 0 && first.Expires <= now)
        {
            connectionId = first.ConnectionId;
            return true;
        }
        connectionId = "";
        return false;
    }
}
