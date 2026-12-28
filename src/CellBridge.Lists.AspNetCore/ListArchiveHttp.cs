using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Routing;

namespace CellBridge.Lists.AspNetCore;

public static partial class CellBridgeListsExtensions
{
    private static void MapListArchive(RouteGroupBuilder group)
    {
        Map(group, "GET", "/archived", async s =>
        {
            s.CheckQuery("continuation", "pageSize");
            var size = PositiveNumber(s.SingleQuery("pageSize")) ?? 256;
            if (size > 256) throw HttpState.Invalid();
            return Results.Json(await Archive(s).GetArchivedListsPageAsync(s.Actor, s.Workspace,
                s.SingleQuery("continuation"), (int)size, s.Ct), HttpState.Json);
        });
        Map(group, "POST", "/{listId:guid}/archive", async s =>
        {
            var request = await ReadLifecycleRequestAsync(s);
            return Results.Json(await Archive(s).ArchiveListAsync(s.Actor, s.Workspace, s.List, request, s.Ct), HttpState.Json);
        });
        Map(group, "POST", "/{listId:guid}/restore", async s =>
        {
            var request = await ReadLifecycleRequestAsync(s);
            return Results.Json(await Archive(s).RestoreListAsync(s.Actor, s.Workspace, s.List, request, s.Ct), HttpState.Json);
        });
    }

    private static IListArchive Archive(HttpState state) => state.Engine as IListArchive
        ?? throw new ListException(ListFailure.NotSupported, "The list engine does not support list archive and recovery.");

    private static async Task<ListLifecycleRequest> ReadLifecycleRequestAsync(HttpState state)
    {
        state.CheckQuery();
        var request = await state.Read<ListLifecycleRequest>();
        if (request.ExpectedSchemaVersion < 1 || request.ExpectedLifecycleVersion < 1)
            throw HttpState.Invalid();
        return request;
    }
}
