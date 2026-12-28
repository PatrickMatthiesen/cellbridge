using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Routing;

namespace CellBridge.Lists.AspNetCore;

public static partial class CellBridgeListsExtensions
{
    private static void MapListRollups(RouteGroupBuilder group) =>
        Map(group, "POST", "/{listId:guid}/records/rollup", async s =>
        {
            if (!s.Options.EnableRollups)
                throw new ListException(ListFailure.NotFound, "List rollups are disabled.");
            s.CheckQuery();
            var request = await s.Read<ListRollupRequest>();
            try
            {
                var result = await s.Engine.RollupAsync(s.Actor, s.Workspace, s.List, request, s.Options.Limits, s.Ct);
                return Results.Json(result, HttpState.Json);
            }
            catch (ListException exception) when (exception.Failure == ListFailure.Limit &&
                exception.Message is ListRollups.ParentLimit or ListRollups.RowLimit or ListRollups.MeasureLimit)
            {
                return ClientError(exception, 413, exception.Message);
            }
            catch (ListException exception) when (exception.Failure == ListFailure.Conflict && exception.Message == ListRollups.Changed)
            {
                return ClientError(exception, 409, ListRollups.Changed);
            }
        });
}
