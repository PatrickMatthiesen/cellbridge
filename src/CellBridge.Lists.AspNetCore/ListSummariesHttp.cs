using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Routing;

namespace CellBridge.Lists.AspNetCore;

public static partial class CellBridgeListsExtensions
{
    private static void MapListSummaries(RouteGroupBuilder group) =>
        Map(group, "POST", "/{listId:guid}/records/summary", async s =>
        {
            if (!s.Options.EnableSummaries)
                throw new ListException(ListFailure.NotFound, "List summaries are disabled.");
            s.CheckQuery();
            var request = await s.Read<ListSummaryRequest>();
            try
            {
                var result = await s.Engine.SummarizeAsync(s.Actor, s.Workspace, s.List, request, s.Options.Limits, s.Ct);
                return Results.Json(result, HttpState.Json);
            }
            catch (ListException exception) when (exception.Failure == ListFailure.Limit &&
                exception.Message is ListSummaries.RowLimit or ListSummaries.GroupLimit or ListSummaries.MeasureLimit)
            {
                return ClientError(exception, 413, exception.Message);
            }
            catch (ListException exception) when (exception.Failure == ListFailure.Conflict && exception.Message == ListSummaries.Changed)
            {
                return ClientError(exception, 409, ListSummaries.Changed);
            }
        });
}
