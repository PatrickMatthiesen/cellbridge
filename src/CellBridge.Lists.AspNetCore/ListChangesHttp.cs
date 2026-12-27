using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.Lists.AspNetCore;

public static partial class CellBridgeListsExtensions
{
    private static async Task<IResult> ReadListChangesAsync(HttpState s)
    {
        if (!s.Options.EnableChangeFeed) throw new ListException(ListFailure.NotFound, "The feed is disabled.");
        if (s.Engine is not IListChangeFeed feed)
            throw new ListException(ListFailure.NotSupported, "The list engine does not support changes.");
        s.CheckQuery("cursor", "limit");
        var maximum = Math.Min(100, s.Options.Limits.MaxPageSize);
        var size = Math.Min(50, maximum);
        if (s.SingleQuery("limit") is { } raw &&
            (!int.TryParse(raw, NumberStyles.None, CultureInfo.InvariantCulture, out size) || size < 1 || size > maximum))
            throw HttpState.Invalid();

        var request = s.Context.Request;
        var protector = s.Context.RequestServices.GetRequiredService<IDataProtectionProvider>()
            .CreateProtector("CellBridge.Lists.Changes.v1", request.PathBase.Add(request.Path).ToUriComponent(),
                s.Workspace.ToString("D"), s.List.ToString("D"), s.Actor.Subject, JsonSerializer.Serialize(s.Actor.TenantId))
            .ToTimeLimitedDataProtector();
        ListChangeCheckpoint? checkpoint = null;
        if (s.SingleQuery("cursor") is { } token)
        {
            if (token.Length is 0 or > 2048) throw HttpState.Invalid();
            try
            {
                checkpoint = JsonSerializer.Deserialize<ListChangeCheckpoint>(protector.Unprotect(token), HttpState.Json)
                    ?? throw HttpState.Invalid();
            }
            catch (Exception ex) when (ex is CryptographicException or JsonException or FormatException)
            {
                throw HttpState.Invalid();
            }
        }

        var page = await feed.ReadListChangesAsync(s.Actor, s.Workspace, s.List, checkpoint, size, s.Ct);
        return Results.Json(new
        {
            changes = page.Changes.Select(e => new
            {
                e.Kind, e.RecordId, revision = e.Revision?.ToString(CultureInfo.InvariantCulture), e.CreatedUtc,
            }),
            cursor = page.Checkpoint is { } next
                ? protector.Protect(JsonSerializer.Serialize(next, HttpState.Json), TimeSpan.FromHours(24)) : null,
            page.HasMore,
            page.ResetRequired,
        }, HttpState.Json);
    }
}
