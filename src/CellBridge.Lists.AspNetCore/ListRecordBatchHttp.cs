using Microsoft.AspNetCore.Http;

namespace CellBridge.Lists.AspNetCore;

public static partial class CellBridgeListsExtensions
{
    private static async Task<IResult> ApplyRecordBatchAsync(HttpState state)
    {
        if (!state.Options.EnableRecordBatchMutations)
            throw new ListException(ListFailure.NotFound, "Record batch mutations are disabled.");
        if (state.Engine is not IListRecordBatchMutations batch)
            throw new ListException(ListFailure.NotSupported, "The list engine does not support record batch mutations.");
        state.CheckQuery();
        var request = await state.Read<ListRecordBatchRequest>();
        ListValidation.ValidateRecordBatch(request, state.Options.Limits);
        return Results.Json(await batch.ApplyRecordBatchAsync(state.Actor, state.Workspace, state.List, request, state.Ct),
            HttpState.Json);
    }
}
