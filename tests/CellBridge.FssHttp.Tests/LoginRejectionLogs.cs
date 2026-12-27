using System.Collections.Concurrent;
using CellBridge.AspNetCore;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;

namespace CellBridge.FssHttp.Tests;

internal sealed class LoginRejectionLogs : ILoggerProvider, ILogger
{
    private readonly ConcurrentQueue<Entry> _entries = new();

    public ILogger CreateLogger(string categoryName) =>
        categoryName == typeof(CellBridgeLogin).FullName ? this : NullLogger.Instance;

    public bool IsEnabled(LogLevel logLevel) => logLevel == LogLevel.Information;
    public IDisposable? BeginScope<TState>(TState state) where TState : notnull => null;
    public void Dispose() { }

    public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception,
        Func<TState, Exception?, string> formatter)
    {
        if (!IsEnabled(logLevel)) return;
        var fields = (IReadOnlyList<KeyValuePair<string, object?>>)state!;
        _entries.Enqueue(new Entry(fields.ToArray(), formatter(state, exception), exception));
    }

    public void AssertRejections(params (string Stage, string Reason)[] expected)
    {
        Assert.Equal(expected.Length, _entries.Count);
        foreach (var (entry, (stage, reason)) in _entries.Zip(expected))
        {
            Assert.Null(entry.Exception);
            Assert.Equal($"CellBridge login POST rejected at {stage}: {reason}.", entry.Message);
            Assert.Equal(new[]
            {
                new KeyValuePair<string, object?>("Stage", stage),
                new KeyValuePair<string, object?>("Reason", reason),
                new KeyValuePair<string, object?>("{OriginalFormat}", "CellBridge login POST rejected at {Stage}: {Reason}.")
            }, entry.Fields);
        }
    }

    private sealed record Entry(KeyValuePair<string, object?>[] Fields, string Message, Exception? Exception);
}
