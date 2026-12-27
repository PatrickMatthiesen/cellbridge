namespace CellBridge.AspNetCore;

// Arm only the earliest deadline. The callback scans bounded state and
// schedules the next deadline, including any renewed tickets.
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
