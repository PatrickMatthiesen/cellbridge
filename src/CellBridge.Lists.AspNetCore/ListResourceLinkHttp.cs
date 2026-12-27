using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Routing;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.Lists.AspNetCore;

public static partial class CellBridgeListsExtensions
{
    private static void MapResourceLinks(RouteGroupBuilder group)
    {
        Map(group, "POST", "/{listId:guid}/resource-links/resolve", async state =>
        {
            state.CheckQuery();
            var request = await state.Read<ResolveReferencesRequest>();
            var engine = state.Engine as IListResourceLinks
                ?? throw new ListException(ListFailure.NotSupported, "The list engine does not support resource links.");
            var resolver = state.Context.RequestServices.GetService<IListResourceLinkResolver>();
            return Results.Json(await engine.ResolveResourceLinksAsync(state.Actor, state.Workspace, state.List,
                request.Lookups, resolver, state.Ct), HttpState.Json);
        });
    }
}
