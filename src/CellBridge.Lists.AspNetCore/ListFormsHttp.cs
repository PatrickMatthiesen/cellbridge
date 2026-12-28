using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Routing;

namespace CellBridge.Lists.AspNetCore;

public static partial class CellBridgeListsExtensions
{
    private static void MapListForms(RouteGroupBuilder group, ListForms? forms)
    {
        if (forms is null) return;

        const string path = "/{listId:guid}/forms/{formId:guid}/{formVersion:long}";
        Map(group, "GET", path, async s =>
        {
            s.CheckQuery();
            return Results.Json(await forms.GetAsync(s.Engine, s.Actor, s.Workspace, s.List,
                s.Route("formId"), FormVersion(s), s.Ct), HttpState.Json);
        });
        Map(group, "POST", path + "/submissions", async s =>
        {
            s.CheckQuery();
            var version = FormVersion(s);
            var request = await s.Read<SubmitListFormRequest>();
            return Results.Json(await forms.SubmitAsync(s.Engine, s.Actor, s.Workspace, s.List,
                s.Route("formId"), version, request, s.Ct), HttpState.Json, statusCode: 201);
        });
    }

    private static long FormVersion(HttpState state) =>
        long.TryParse(state.Context.Request.RouteValues["formVersion"]?.ToString(), out var version) && version > 0
            ? version : throw HttpState.Invalid();
}
