using CellBridge.AspNetCore;
using CellBridge.Lists;
using CellBridge.Lists.AspNetCore;

namespace CellBridge.WebDemo;

internal static class WebDemoLists
{
    public static void AddWebDemoLists(this IServiceCollection services, IConfiguration configuration)
    {
        var lists = configuration.GetSection("Lists");
        services.AddCellBridgeLists(options =>
        {
            options.ActorResolver = context => CellBridgeActor.FromPrincipal(context.User) is { } actor
                ? new ListActor(actor.Identity.Subject) : null;
            options.EnableChangeFeed = lists.GetValue<bool>(nameof(options.EnableChangeFeed));
            options.EnableRecordDiscussions = lists.GetValue<bool>(nameof(options.EnableRecordDiscussions));
            options.EnableRecordBatchMutations = lists.GetValue<bool>(nameof(options.EnableRecordBatchMutations));
            options.EnableSummaries = lists.GetValue<bool>(nameof(options.EnableSummaries));
            options.EnableRollups = lists.GetValue<bool>(nameof(options.EnableRollups));
        });
    }
}
