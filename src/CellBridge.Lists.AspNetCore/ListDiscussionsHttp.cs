using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Routing;

namespace CellBridge.Lists.AspNetCore;

public static partial class CellBridgeListsExtensions
{
    private static void MapRecordDiscussions(RouteGroupBuilder group)
    {
        const string path = "/{listId:guid}/records/{recordId:guid}/discussions";
        Map(group, "GET", path, async s =>
        {
            var discussions = Discussions(s);
            s.CheckQuery();
            return Results.Json(await discussions.GetRecordDiscussionsAsync(s.Actor, s.Workspace, s.List, s.Record, s.Ct),
                HttpState.Json);
        });
        Map(group, "POST", path, async s =>
        {
            var discussions = Discussions(s);
            s.CheckQuery();
            var request = await s.Read<StartRecordDiscussionRequest>();
            return Results.Json(await discussions.StartRecordDiscussionAsync(s.Actor, s.Workspace, s.List, s.Record,
                request, s.Ct), HttpState.Json, statusCode: 201);
        });
        Map(group, "POST", path + "/{threadId:guid}/replies", async s =>
        {
            var discussions = Discussions(s);
            s.CheckQuery();
            var request = await s.Read<ReplyToRecordDiscussionRequest>();
            return Results.Json(await discussions.ReplyToRecordDiscussionAsync(s.Actor, s.Workspace, s.List, s.Record,
                s.Route("threadId"), request, s.Ct), HttpState.Json, statusCode: 201);
        });
        Map(group, "PATCH", path + "/{threadId:guid}", async s =>
        {
            var discussions = Discussions(s);
            s.CheckQuery();
            var request = await s.Read<SetRecordDiscussionResolutionRequest>();
            return Results.Json(await discussions.SetRecordDiscussionResolutionAsync(s.Actor, s.Workspace, s.List,
                s.Record, s.Route("threadId"), request, s.Ct), HttpState.Json);
        });
    }

    private static IListRecordDiscussions Discussions(HttpState state)
    {
        if (!state.Options.EnableRecordDiscussions)
            throw new ListException(ListFailure.NotFound, "Record discussions are disabled.");
        return state.Engine as IListRecordDiscussions
            ?? throw new ListException(ListFailure.NotSupported, "The list engine does not support record discussions.");
    }
}
