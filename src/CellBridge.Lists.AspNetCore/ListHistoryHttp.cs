using System.Globalization;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Routing;

namespace CellBridge.Lists.AspNetCore;

public static partial class CellBridgeListsExtensions
{
    private static void MapRecordHistory(RouteGroupBuilder group)
    {
        Map(group, "GET", "/{listId:guid}/records/deleted", async s =>
        {
            s.CheckQuery("afterNumber", "limit");
            return Results.Json(await History(s).GetDeletedRecordsAsync(s.Actor, s.Workspace, s.List,
                PositiveNumber(s.SingleQuery("afterNumber")), HistoryLimit(s), s.Ct), HttpState.Json);
        });
        Map(group, "GET", "/{listId:guid}/records/{recordId:guid}/history", async s =>
        {
            s.CheckQuery("beforeRevision", "limit");
            return Results.Json(await History(s).GetRecordHistoryAsync(s.Actor, s.Workspace, s.List, s.Record,
                PositiveNumber(s.SingleQuery("beforeRevision")), HistoryLimit(s), s.Ct), HttpState.Json);
        });
        Map(group, "GET", "/{listId:guid}/records/{recordId:guid}/history/{revision:long}", async s =>
        {
            s.CheckQuery();
            var revision = PositiveNumber(s.Context.Request.RouteValues["revision"]?.ToString()) ?? throw HttpState.Invalid();
            return Results.Json(await History(s).GetRecordRevisionAsync(s.Actor, s.Workspace, s.List, s.Record,
                revision, s.Ct), HttpState.Json);
        });
        Map(group, "POST", "/{listId:guid}/records/{recordId:guid}/restore", async s =>
        {
            s.CheckQuery();
            var request = await s.Read<RestoreRecordRequest>();
            if (request.Revision < 1 || request.ExpectedRevision < 1 || request.SchemaVersion < 1)
                throw HttpState.Invalid();
            return Results.Json(await History(s).RestoreRecordAsync(s.Actor, s.Workspace, s.List, s.Record,
                request, s.Ct), HttpState.Json);
        });
    }

    private static IListRecordHistory History(HttpState state) => state.Engine as IListRecordHistory
        ?? throw new ListException(ListFailure.NotSupported, "The list engine does not support record history.");

    private static long? PositiveNumber(string? raw) => raw is null ? null
        : long.TryParse(raw, NumberStyles.None, CultureInfo.InvariantCulture, out var value) && value > 0
            ? value : throw HttpState.Invalid();

    private static int? HistoryLimit(HttpState state)
    {
        var limit = PositiveNumber(state.SingleQuery("limit"));
        if (limit > Math.Min(100, state.Options.Limits.MaxPageSize)) throw HttpState.Invalid();
        return (int?)limit;
    }
}
