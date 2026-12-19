using System.Collections.Immutable;
using System.Text.Json;

namespace CellBridge.Storage.Abstractions;

public static class CoordinationFencing
{
    /// <summary>Only authority changes advance the epoch. Graph/content/editor commits alone do not.</summary>
    public static CoordinationState Capture(CoordinationState current, CoordinationState captured) => captured with
    {
        Generation = Authority(current) == Authority(captured)
            ? current.Generation : checked(current.Generation + 1),
    };

    private static string Authority(CoordinationState state) => JsonSerializer.Serialize(state with
    {
        Generation = 0,
        // A refresh hint changes the control state, but it does not grant or revoke write authority.
        SchemaOwners = state.SchemaOwners.Any(lease => lease.BrowserRefreshPending)
            ? state.SchemaOwners.Select(lease => lease with { BrowserRefreshPending = false }).ToImmutableArray()
            : state.SchemaOwners,
    });
}
