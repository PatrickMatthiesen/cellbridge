using System.Net;
using System.Text.Json.Nodes;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
    [Fact]
    public void Registration_rejects_missing_actor_resolver_and_names_invalid_options()
    {
        Assert.Throws<ArgumentNullException>("ActorResolver", () => new ServiceCollection().AddCellBridgeLists(_ => { }));
        Assert.Throws<ArgumentNullException>("Limits", () => Register(o => o.Limits = null!));
        Assert.Throws<ArgumentOutOfRangeException>("MaxRequestBodyBytes", () => Register(o => o.MaxRequestBodyBytes = 1023));
        Assert.Throws<ArgumentOutOfRangeException>("MaxPageSize", () => Register(o => o.Limits = new() { MaxPageSize = 10001 }));
        Assert.Throws<ArgumentOutOfRangeException>("MaxFilters", () => Register(o => o.Limits = new() { MaxFilters = 0 }));

        static void Register(Action<CellBridgeListsOptions> configure) => new ServiceCollection().AddCellBridgeLists(o =>
        {
            o.ActorResolver = _ => null;
            configure(o);
        });
    }

    [Theory]
    [InlineData(ListFailure.Validation, HttpStatusCode.BadRequest)]
    [InlineData(ListFailure.Limit, HttpStatusCode.RequestEntityTooLarge)]
    [InlineData(ListFailure.Conflict, HttpStatusCode.Conflict)]
    public async Task Client_errors_explain_the_failure_without_disclosing_store_messages(ListFailure failure, HttpStatusCode status)
    {
        await using var host = await Host.Create();
        host.Engine.QueryWait = _ => throw new ListException(failure, "private record data");
        using var response = await host.Client.GetAsync(host.Path + "/export.csv");
        Assert.Equal(status, response.StatusCode);
        var body = await response.Content.ReadAsStringAsync();
        Assert.DoesNotContain("private", body);
        var error = JsonNode.Parse(body)!;
        Assert.Equal(failure.ToString(), error["error"]!.GetValue<string>());
        Assert.False(string.IsNullOrWhiteSpace(error["detail"]!.GetValue<string>()));
    }

    [Fact]
    public async Task Known_conflict_has_specific_detail()
    {
        await using var host = await Host.Create();
        host.Engine.QueryWait = _ => throw new ListException(ListFailure.Conflict, "The record revision changed.");
        using var response = await host.Client.GetAsync(host.Path + "/export.csv");
        Assert.Equal(HttpStatusCode.Conflict, response.StatusCode);
        var error = JsonNode.Parse(await response.Content.ReadAsStringAsync())!;
        Assert.Equal("The record revision changed.", error["detail"]!.GetValue<string>());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Unavailable_logs_only_diagnostic_metadata(bool expected)
    {
        var logs = new ListLogs();
        await using var host = await Host.Create(
            requestSetup: context => context.TraceIdentifier = "test-trace",
            configureServices: services => services.AddLogging(builder => builder.AddProvider(logs)));
        Exception failure = expected ? new ListException(ListFailure.Unavailable, "private store failure")
            : new InvalidOperationException("private unexpected failure");
        host.Engine.QueryWait = _ => throw failure;
        using var response = await host.Client.GetAsync(host.Path + $"/export.csv?filter=f_{host.Engine.Text:N}%20eq%20'private'");
        Assert.Equal(HttpStatusCode.ServiceUnavailable, response.StatusCode);
        Assert.Equal("{\"error\":\"Unavailable\"}", await response.Content.ReadAsStringAsync());
        var message = Assert.Single(logs.Errors);
        Assert.Contains("GET /{listId:guid}/export.csv", message);
        Assert.Contains("test-trace", message);
        Assert.Contains(failure.GetType().Name, message);
        Assert.DoesNotContain("private", message);
        Assert.DoesNotContain("issuer:reader", message);
        Assert.DoesNotContain(host.Engine.Workspace.ToString(), message);
        Assert.DoesNotContain(host.Engine.Definition.Id.ToString(), message);
    }

    private sealed class ListLogs : ILoggerProvider, ILogger
    {
        public List<string> Errors { get; } = [];
        public ILogger CreateLogger(string categoryName) => this;
        public bool IsEnabled(LogLevel level) => level == LogLevel.Error;
        public IDisposable? BeginScope<TState>(TState state) where TState : notnull => null;
        public void Dispose() { }
        public void Log<TState>(LogLevel level, EventId id, TState state, Exception? exception, Func<TState, Exception?, string> formatter)
        {
            if (level == LogLevel.Error) Errors.Add(formatter(state, exception) + exception);
        }
    }
}
