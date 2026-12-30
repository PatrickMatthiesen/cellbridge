using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.SignalR;

namespace CellBridge.AspNetCore;

internal sealed class OfficeRealTimeBusyException()
    : HubException("Office collaboration is busy. Retry the request.");

internal sealed record OfficeRealTimeTicket(Guid ResourceId, long LifecycleGeneration,
    CellBridgeActor Actor, Guid ClientId, DateTimeOffset ExpiresUtc)
{
    internal bool CanRenewWith(OfficeRealTimeTicket renewed) =>
        ResourceId == renewed.ResourceId && LifecycleGeneration == renewed.LifecycleGeneration &&
        ClientId == renewed.ClientId && Actor.Identity.Subject == renewed.Actor.Identity.Subject &&
        Actor.AccessLimit?.ResourceId == renewed.Actor.AccessLimit?.ResourceId &&
        Actor.AccessLimit?.LifecycleGeneration == renewed.Actor.AccessLimit?.LifecycleGeneration &&
        Actor.AccessLimit?.Access == renewed.Actor.AccessLimit?.Access && renewed.ExpiresUtc >= ExpiresUtc;
}
internal sealed record OfficeRealTimeTicketCheck(OfficeRealTimeTicket Ticket,
    DocumentAccess RequiredAccess, bool RequireOwnedClient);

internal sealed class OfficeRealTimeConnection(string connectionId, CancellationToken connectionAborted,
    Func<string, object?[], CancellationToken, Task> send, Action abort)
{
    internal string ConnectionId { get; } = connectionId;
    internal CancellationToken ConnectionAborted { get; } = connectionAborted;
    internal Task SendAsync(string method, object?[] arguments, CancellationToken cancellationToken) =>
        send(method, arguments, cancellationToken);
    internal void Abort() => abort();

    internal static OfficeRealTimeConnection FromSignalR(HubCallerContext context,
        IHubContext<OfficeRealTimeHub> hub) => new(context.ConnectionId, context.ConnectionAborted,
            (method, arguments, cancellationToken) => hub.Clients.Client(context.ConnectionId)
                .SendCoreAsync(method, arguments, cancellationToken), context.Abort);
}

internal interface IOfficeRealTimeSessionStore
{
    Task PublishServerNotificationAsync(OfficeRealTimeServerNotification notification, CancellationToken cancellationToken);
    Task<bool> ConnectAsync(OfficeRealTimeTicket ticket, OfficeRealTimeConnection connection, CancellationToken cancellationToken);
    Task<bool> RenewTicketAsync(OfficeRealTimeTicket currentTicket, OfficeRealTimeTicket renewedTicket,
        string connectionId, CancellationToken cancellationToken);
    Task DisconnectAsync(string connectionId, CancellationToken cancellationToken);
    Task<Dictionary<string, string>> GetCompletePresenceStateAsync(OfficeRealTimeTicket ticket, string connectionId,
        CancellationToken cancellationToken);
    Task<bool> UpdatePresenceAsync(OfficeRealTimeTicket ticket, string connectionId, string payload,
        CancellationToken cancellationToken);
    Task<bool> SendUpdateNotificationAsync(OfficeRealTimeTicket ticket, string connectionId, int channel,
        string payload, CancellationToken cancellationToken);
}

internal interface IOfficeRealTimeAuthorizer
{
    internal const int BatchSize = 32;

    ValueTask<bool> AuthorizeAsync(OfficeRealTimeTicket ticket, DocumentAccess requiredAccess,
        bool requireOwnedClient, CancellationToken cancellationToken);

    // On each valid attempt, await the callback after policy evaluation and before confirming document state.
    ValueTask<bool[]> AuthorizeTogetherAsync(IReadOnlyList<OfficeRealTimeTicketCheck> checks,
        CancellationToken cancellationToken, Func<CancellationToken, ValueTask>? beforeConfirmation = null);

    // The production authorizer fences snapshots split across separate control reads.
    // An authorizer with no versioned backing state can use the default.
    ValueTask<(bool Allowed, long StateVersion, long AuthorityGeneration)> ReadSnapshotAuthorityAsync(
        OfficeRealTimeTicket requester, CancellationToken cancellationToken) => ValueTask.FromResult((true, 0L, 0L));

    async ValueTask<bool[]?> AuthorizeSnapshotAsync(OfficeRealTimeTicket requester,
        IReadOnlyList<OfficeRealTimeTicket> sources, CancellationToken cancellationToken)
    {
        bool split = sources.Count > BatchSize;
        var before = split ? await ReadSnapshotAuthorityAsync(requester, cancellationToken).ConfigureAwait(false) : default;
        if (split && !before.Allowed) return null;

        var output = new bool[sources.Count];
        for (int start = 0; ;)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(BatchSize, sources.Count - start);
            var checks = new OfficeRealTimeTicketCheck[count + 1];
            checks[0] = new(requester, DocumentAccess.Read, true);
            for (int index = 0; index < count; index++)
                checks[index + 1] = new(sources[start + index], DocumentAccess.Read, true);

            var allowed = await AuthorizeTogetherAsync(checks, cancellationToken).ConfigureAwait(false);
            if (allowed.Length != checks.Length || !allowed[0]) return null;
            Array.Copy(allowed, 1, output, start, count);
            start += count;
            if (start == sources.Count) break;
        }

        if (split)
        {
            var after = await ReadSnapshotAuthorityAsync(requester, cancellationToken).ConfigureAwait(false);
            if (!after.Allowed) return null;
            if (before != after) throw new OfficeRealTimeBusyException();
        }

        return output;
    }
}

internal static class OfficeRealTimeRequest
{
    internal const string TicketKey = "CellBridge.OfficeRealTime.Ticket";
    internal const string AuthenticationScheme = "CellBridge.OfficeRealTime";
}
