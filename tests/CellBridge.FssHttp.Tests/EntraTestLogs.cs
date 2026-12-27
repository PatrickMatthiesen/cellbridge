using System.Collections.Concurrent;
using Microsoft.Extensions.Logging;

namespace CellBridge.FssHttp.Tests;

internal sealed class EntraTestLogs : ILoggerProvider
{
    public ConcurrentQueue<Entry> Entries { get; } = new();

    public ILogger CreateLogger(string categoryName) => new Recorder(categoryName, Entries);
    public void Dispose() { }

    internal sealed record Entry(string Category, LogLevel Level, string Message, Exception? Exception,
        IReadOnlyList<KeyValuePair<string, object?>> Properties);

    private sealed class Recorder(string category, ConcurrentQueue<Entry> entries) : ILogger
    {
        public IDisposable? BeginScope<TState>(TState state) where TState : notnull => null;
        public bool IsEnabled(LogLevel logLevel) => true;
        public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception,
            Func<TState, Exception?, string> formatter)
        {
            var properties = state is IReadOnlyList<KeyValuePair<string, object?>> values ? values.ToArray() : [];
            entries.Enqueue(new Entry(category, logLevel, formatter(state, exception), exception, properties));
        }
    }
}
