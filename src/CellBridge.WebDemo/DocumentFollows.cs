using System.Security.Cryptography;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.DataProtection;

namespace CellBridge.WebDemo;

internal enum FollowAction { Follow, Unfollow, MarkRead }
internal enum FollowResult { Changed, Unchanged, Hidden, Invalid, Full }
internal sealed record FollowRow(Guid ResourceId, string Name, ulong Unread, string RemoveToken, string? MarkToken);
internal sealed record FollowCandidate(string Name, string Token);
internal sealed record FollowPage(FollowRow[] Rows, FollowCandidate? Candidate);

internal sealed class DocumentFollows(CellBridgeDocumentService documents, DocumentFollowStore store)
{
    internal static bool Supports(string path) =>
        path.StartsWith("/shared/", StringComparison.OrdinalIgnoreCase) &&
        (Path.GetExtension(path).ToLowerInvariant() is ".md" or ".txt" or ".one" ||
            DocumentLinks.GetApplication(path, path) != OfficeApplication.None);

    internal async ValueTask<FollowPage?> ReadAsync(Guid? candidateId, CellBridgeActor actor, CancellationToken ct)
    {
        var follows = await store.ReadAsync(actor.Identity.Subject, ct);
        var observed = new List<DocumentFollow>(follows.Length);
        foreach (var follow in follows)
        {
            var head = await CurrentAsync(follow.Key.ResourceId, actor, ct);
            if (Matches(head, follow.Key)) observed.Add(follow);
        }

        var candidate = candidateId is { } id ? await CurrentAsync(id, actor, ct) : null;
        if (candidateId is not null && candidate is null) return null;

        // Check the selected resources again after collecting the list. A revoke or
        // replace during collection must not put a name or an unread count on the page.
        var rows = new List<FollowRow>(observed.Count);
        foreach (var follow in observed)
        {
            var current = await CurrentAsync(follow.Key.ResourceId, actor, ct);
            if (!Matches(current, follow.Key)) continue;
            var head = current!;
            var unread = head.LatestRevisionNumber > follow.ReadThrough ? head.LatestRevisionNumber - follow.ReadThrough : 0;
            rows.Add(new(head.ResourceId, Path.GetFileName(head.Path), unread,
                Protect(actor, FollowAction.Unfollow, follow.Key),
                unread > 0 ? Protect(actor, FollowAction.MarkRead, follow.Key, head.LatestRevisionNumber) : null));
        }

        FollowCandidate? offer = null;
        if (candidate is not null)
        {
            var key = Key(candidate);
            var current = await CurrentAsync(candidate.ResourceId, actor, ct);
            if (!Matches(current, key)) return null;
            if (!rows.Any(row => row.ResourceId == candidate.ResourceId))
                offer = new(Path.GetFileName(current!.Path), Protect(actor, FollowAction.Follow, key));
        }
        return new(rows.OrderByDescending(row => row.Unread > 0).ThenBy(row => row.Name, StringComparer.OrdinalIgnoreCase).ToArray(), offer);
    }

    internal async ValueTask<FollowResult> ApplyAsync(FollowAction action, string? token, CellBridgeActor actor, CancellationToken ct)
    {
        if (token is not { Length: > 0 and <= 1024 }) return FollowResult.Invalid;
        FollowActionData? command;
        try
        {
            var bytes = ActionProtector(actor, action).Unprotect(Convert.FromBase64String(token), out _);
            command = JsonSerializer.Deserialize<FollowActionData>(bytes);
        }
        catch (Exception exception) when (exception is CryptographicException or JsonException or FormatException)
        {
            return FollowResult.Invalid;
        }
        if (command is null) return FollowResult.Invalid;

        var head = await CurrentAsync(command.Key.ResourceId, actor, ct);
        if (!Matches(head, command.Key)) return FollowResult.Hidden;
        var revision = action == FollowAction.Follow ? head!.LatestRevisionNumber : command.Revision;
        return await store.UpdateAsync(actor.Identity.Subject, Update, StillAuthorized, ct);

        async ValueTask<bool> StillAuthorized(CancellationToken cancellationToken)
        {
            var current = await CurrentAsync(command.Key.ResourceId, actor, cancellationToken);
            return Matches(current, command.Key) && revision <= current!.LatestRevisionNumber;
        }

        async ValueTask<FollowResult> Update(List<DocumentFollow> follows, CancellationToken cancellationToken)
        {
            var index = follows.FindIndex(follow => follow.Key == command.Key);
            switch (action)
            {
                case FollowAction.Unfollow:
                    if (index < 0) return FollowResult.Unchanged;
                    follows.RemoveAt(index);
                    break;
                case FollowAction.MarkRead:
                    if (index < 0) return FollowResult.Hidden;
                    if (revision <= follows[index].ReadThrough) return FollowResult.Unchanged;
                    follows[index] = new(command.Key, revision);
                    break;
                case FollowAction.Follow:
                    if (index >= 0) return FollowResult.Unchanged;
                    follows.RemoveAll(follow => follow.Key.ResourceId == command.Key.ResourceId);
                    if (follows.Count == DocumentFollowStore.Limit)
                    {
                        // Recover space occupied by unavailable follows only when needed.
                        for (var i = follows.Count - 1; i >= 0; i--)
                        {
                            var key = follows[i].Key;
                            if (!Matches(await CurrentAsync(key.ResourceId, actor, cancellationToken), key))
                                follows.RemoveAt(i);
                        }
                        if (follows.Count == DocumentFollowStore.Limit) return FollowResult.Full;
                    }
                    follows.Add(new(command.Key, revision));
                    break;
            }
            return FollowResult.Changed;
        }
    }

    private async ValueTask<DocumentHead?> CurrentAsync(Guid id, CellBridgeActor actor, CancellationToken ct)
    {
        try
        {
            // Resolve current metadata by ID without reading contents, history or editor presence.
            var head = await documents.ResolveAsync(new FssHttpRequest { UseResourceId = true, ResourceId = id.ToString("D") }, actor, ct);
            return head is { IsDeleted: false, LatestRevisionNumber: > 0 } && Supports(head.Path) ? head : null;
        }
        catch (UnauthorizedAccessException) { return null; }
        catch (KeyNotFoundException) { return null; }
    }

    private string Protect(CellBridgeActor actor, FollowAction action, DocumentFollowKey key, ulong revision = 0) =>
        Convert.ToBase64String(ActionProtector(actor, action).Protect(
            JsonSerializer.SerializeToUtf8Bytes(new FollowActionData(key, revision)), TimeSpan.FromHours(1)));

    private ITimeLimitedDataProtector ActionProtector(CellBridgeActor actor, FollowAction action) =>
        store.ProtectActions(actor.Identity.Subject).CreateProtector(action.ToString()).ToTimeLimitedDataProtector();

    private static DocumentFollowKey Key(DocumentHead head) => new(head.ResourceId, head.LifecycleGeneration);
    private static bool Matches(DocumentHead? head, DocumentFollowKey key) =>
        head is not null && head.ResourceId == key.ResourceId && head.LifecycleGeneration == key.LifecycleGeneration;

    private sealed record FollowActionData(DocumentFollowKey Key, ulong Revision);
}

internal static class WebDemoDocumentFollows
{
    internal static void AddWebDemoDocumentFollows(this WebApplicationBuilder builder)
    {
        var settings = builder.Configuration.GetSection("DocumentFollows");
        if (!settings.GetValue("Enabled", false)) return;
        if (builder.Configuration.GetValue("Storage:MultipleInstances", false))
            throw new InvalidOperationException("Document follows require a single WebDemo instance.");

        var root = settings["Root"];
        var scope = settings["Scope"];
        if (string.IsNullOrWhiteSpace(root) || string.IsNullOrWhiteSpace(scope) || scope.Length > 256)
            throw new InvalidOperationException("Set DocumentFollows:Root and a stable, distinct DocumentFollows:Scope.");
        var privateRoot = Path.TrimEndingDirectorySeparator(Path.GetFullPath(root, builder.Environment.ContentRootPath));
        var webRoot = builder.Environment.WebRootPath ?? Path.Combine(builder.Environment.ContentRootPath, "wwwroot");
        builder.Services.AddSingleton(new DocumentFollowDirectory(privateRoot, webRoot, scope));
        builder.Services.AddSingleton<DocumentFollowStore>();
        builder.Services.AddScoped<DocumentFollows>();
    }
}
