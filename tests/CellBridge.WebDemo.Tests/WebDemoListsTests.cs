using System.Security.Claims;
using CellBridge.AspNetCore;
using CellBridge.Lists;
using CellBridge.Lists.AspNetCore;
using CellBridge.WebDemo;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.WebDemo.Tests;

public sealed class WebDemoListsTests
{
    [Theory]
    [InlineData(null)]
    [InlineData(nameof(CellBridgeListsOptions.EnableChangeFeed))]
    [InlineData(nameof(CellBridgeListsOptions.EnableRecordDiscussions))]
    [InlineData(nameof(CellBridgeListsOptions.EnableRecordBatchMutations))]
    [InlineData(nameof(CellBridgeListsOptions.EnableSummaries))]
    [InlineData(nameof(CellBridgeListsOptions.EnableRollups))]
    public void ListFeaturesRequireIndependentOptIns(string? enabled)
    {
        var configuration = new ConfigurationManager();
        if (enabled is not null) configuration["Lists:" + enabled] = "true";
        var services = new ServiceCollection();
        services.AddWebDemoLists(configuration);
        using var provider = services.BuildServiceProvider();
        var options = provider.GetRequiredService<CellBridgeListsOptions>();
        Assert.Equal(enabled == nameof(options.EnableChangeFeed), options.EnableChangeFeed);
        Assert.Equal(enabled == nameof(options.EnableRecordDiscussions), options.EnableRecordDiscussions);
        Assert.Equal(enabled == nameof(options.EnableRecordBatchMutations), options.EnableRecordBatchMutations);
        Assert.Equal(enabled == nameof(options.EnableSummaries), options.EnableSummaries);
        Assert.Equal(enabled == nameof(options.EnableRollups), options.EnableRollups);

        var context = new DefaultHttpContext();
        Assert.Null(options.ActorResolver!(context));
        context.User = new ClaimsPrincipal(new ClaimsIdentity([new Claim(CellBridgeActor.SubjectClaim, "test:reader")], "test"));
        Assert.Equal(new ListActor("test:reader"), options.ActorResolver(context));
    }
}
