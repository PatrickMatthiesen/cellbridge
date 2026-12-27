using CellBridge.AspNetCore;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;

namespace CellBridge.FssHttp.Tests;

public sealed class HostingOptionsTests
{
    [Fact]
    public void RegistrationNamesInvalidOptionsBeforeAddingServices()
    {
        Check(nameof(CellBridgeOptions.Hashing), o => o.Hashing = null!);
        Check(nameof(CellBridgeOptions.MaxRequestBytes), o => o.MaxRequestBytes = 0);
        Check(nameof(CellBridgeOptions.MaxRequestBytes), o => o.MaxRequestBytes = (long)Array.MaxLength + 1);
        Check(nameof(CellBridgeOptions.MaxConcurrentRequests), o => o.MaxConcurrentRequests = 0);
        Check(nameof(CellBridgeOptions.MaxConcurrentRequestsPerSubject), o => o.MaxConcurrentRequestsPerSubject = 0);
        Check(nameof(CellBridgeOptions.MaxQueuedRequests), o => o.MaxQueuedRequests = -1);
        Check(nameof(CellBridgeOptions.MaxQueuedRequestsPerSubject), o => o.MaxQueuedRequestsPerSubject = -1);
        Check(nameof(CellBridgeOptions.MaxCaptureBytes), o => o.MaxCaptureBytes = 0);
        Check(nameof(CellBridgeOptions.MaxMtomParts), o => o.MaxMtomParts = 0);
        Check(nameof(CellBridgeOptions.MaxMtomHeaderBytes), o => o.MaxMtomHeaderBytes = 0);
        Check(nameof(CellBridgeOptions.RequestTimeout), o => o.RequestTimeout = TimeSpan.Zero);
        Check(nameof(CellBridgeOptions.RequestTimeout), o => o.RequestTimeout = TimeSpan.FromHours(2));
        Check(nameof(CellBridgeOptions.DocumentLibraryId), o => o.DocumentLibraryId = Guid.Empty);
        Check(nameof(CellBridgeOptions.PublicOrigin), o => o.PublicOrigin = "https://office.example/path");

        static void Check(string name, Action<CellBridgeOptions> configure)
        {
            var services = new ServiceCollection();
            var error = Assert.ThrowsAny<ArgumentException>(() => services.AddCellBridge(
                TestStorage.Memory(), requireDurability: false, configure: configure));
            Assert.Equal(name, error.ParamName);
            Assert.Empty(services);
        }
    }

    [Fact]
    public void MultiHostValidationNamesMissingRedisPropertiesOnlyWhenRtcIsEnabled()
    {
        var options = new CellBridgeOptions();
        Assert.Equal(nameof(options.OfficeRealTimeRedisConnectionString),
            Assert.Throws<ArgumentException>(() => options.Validate(multipleInstances: true)).ParamName);
        options.OfficeRealTimeRedisConnectionString = "server";
        options.OfficeRealTimeRedisNamespace = new string('a', 257);
        Assert.Equal(nameof(options.OfficeRealTimeRedisNamespace),
            Assert.Throws<ArgumentException>(() => options.Validate(multipleInstances: true)).ParamName);
        options.EnableOfficeRealTime = false;
        options.Validate(multipleInstances: true);
    }

    [Fact]
    public void UntrustedOriginWarningProvidesConfigurationAdviceWithoutEchoingTheRequest()
    {
        var logs = new Warnings();
        using var services = new ServiceCollection().AddLogging(builder => builder.AddProvider(logs))
            .AddSingleton(new CellBridgeOptions()).BuildServiceProvider();
        Assert.Equal("https://localhost", CellBridgePublicOrigin.Resolve(services, "https", new HostString("localhost")));
        Assert.Empty(logs.Messages);
        Assert.Null(CellBridgePublicOrigin.Resolve(services, "https", new HostString("untrusted.example")));
        var message = Assert.Single(logs.Messages);
        Assert.Contains("PublicOrigin", message);
        Assert.Contains("AllowedHosts", message);
        Assert.DoesNotContain("untrusted.example", message);
    }

    private sealed class Warnings : ILoggerProvider, ILogger
    {
        public List<string> Messages { get; } = [];
        public ILogger CreateLogger(string categoryName) => this;
        public void Dispose() { }
        public IDisposable? BeginScope<TState>(TState state) where TState : notnull => null;
        public bool IsEnabled(LogLevel logLevel) => logLevel == LogLevel.Warning;
        public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception,
            Func<TState, Exception?, string> formatter) => Messages.Add(formatter(state, exception));
    }
}
