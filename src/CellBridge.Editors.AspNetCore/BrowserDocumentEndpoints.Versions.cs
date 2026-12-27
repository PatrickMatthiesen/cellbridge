using System.Globalization;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.FssHttp;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Antiforgery;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserDocumentEndpoints
{
    private const int VersionPageSize = 25;
    private const DocumentAccess RestoreAccess = DocumentAccess.Read | DocumentAccess.Write;

    private static void MapVersions<TContent>(RouteGroupBuilder routes, string pattern, DocumentFormat format, string mediaType,
        Func<Stream, BrowserMergeScope?, TContent> read, Func<DocumentView, TContent, string?, HistoryResponse, IResult> respond)
    {
        var versions = routes.MapGroup(pattern + "/versions");
        versions.MapGet("", (Guid id, HttpContext context, CellBridgeDocumentService documents, IAntiforgery antiforgery) =>
            RunAsync(context, id, format, actor => ListVersionsAsync(context, id, actor, documents, antiforgery, format)));
        versions.MapGet("/{revision}", (Guid id, string revision, HttpContext context, CellBridgeDocumentService documents,
            IAntiforgery antiforgery) => RunAsync(context, id, format, actor =>
                ReadVersionAsync(context, id, revision, actor, documents, format, async opened =>
                {
                    await OfficePackagePrefetch.WarmAsync(opened.Content, context.RequestAborted);
                    var content = read(opened.Content, null);
                    var view = View(context, antiforgery, opened.Current.Path, opened.Package, actor,
                        canWrite: false, mergeScope: null, mount: null);
                    return respond(view, content, ReadImageDigestHeader(context.Request), default);
                })));
        versions.MapGet("/{revision}/download", (Guid id, string revision, HttpContext context, CellBridgeDocumentService documents) =>
            RunAsync(context, id, format, actor => DownloadPackageAsync(context, id, revision, actor, documents, format, mediaType)));
        versions.MapPost("/{revision}/restore", (Guid id, string revision, HttpContext context, CellBridgeDocumentService documents,
            IAntiforgery antiforgery) => RunAsync(context, id, format, actor =>
                RestoreVersionAsync(context, id, revision, actor, documents, antiforgery, format, read)));
    }

    private static async Task<IResult> ListVersionsAsync(HttpContext context, Guid id, CellBridgeActor actor,
        CellBridgeDocumentService documents, IAntiforgery antiforgery, DocumentFormat format)
    {
        var offset = 0;
        if (context.Request.Query.TryGetValue("offset", out var offsets) &&
            (offsets.Count != 1 || !int.TryParse(offsets[0], NumberStyles.None, CultureInfo.InvariantCulture, out offset)))
            return Error(StatusCodes.Status400BadRequest, "Send a non-negative version history offset.");

        var ct = context.RequestAborted;
        var head = await ResolveVersionHeadAsync(documents, id, actor, ct);
        if (CheckDocument(head, format) is { } error) return error;
        actor = ScopeVersionActor(actor, head, RestoreAccess);
        var page = await documents.ListRevisionSummariesAsync(id, offset, VersionPageSize, actor, ct);
        var latest = await ResolveVersionHeadAsync(documents, id, actor, ct);
        if (latest.Package != head.Package || latest.Path != head.Path) return Stale(format);
        var access = await RequireAccessAsync(documents, actor, latest, DocumentAccess.Read, ct);

        return Results.Json(new
        {
            version = Version(head.Package),
            currentRevision = RevisionText(head.LatestRevisionNumber),
            canRestore = access.HasFlag(DocumentAccess.Write),
            csrfToken = antiforgery.GetAndStoreTokens(context).RequestToken!,
            items = page.Revisions.Select(item => new
            {
                revision = RevisionText(item.RevisionNumber),
                modifiedUtc = DateTime.SpecifyKind(item.CreatedUtc, DateTimeKind.Utc),
                author = item.Author.DisplayName,
                size = item.Package.Length,
            }),
            page.NextOffset,
        }, JsonSerializerOptions.Web);
    }

    private static async Task<IResult> ReadVersionAsync(HttpContext context, Guid id, string revision, CellBridgeActor actor,
        CellBridgeDocumentService documents, DocumentFormat format, Func<DocumentDownload, Task<IResult>> action)
    {
        if (!TryRevision(revision, out var number)) throw new KeyNotFoundException();
        var head = await ResolveVersionHeadAsync(documents, id, actor, context.RequestAborted);
        return await WithHistoricalVersionAsync(context, number, ScopeVersionActor(actor, head, DocumentAccess.Read),
            documents, head, format, action);
    }

    private static async Task<IResult> WithHistoricalVersionAsync(HttpContext context, ulong revision, CellBridgeActor actor,
        CellBridgeDocumentService documents, DocumentHead head, DocumentFormat format, Func<DocumentDownload, Task<IResult>> action)
    {
        if (CheckFormat(head, format) is { } error) return error;
        var ct = context.RequestAborted;
        var summary = await documents.GetRevisionSummaryAsync(head.ResourceId, revision, actor, ct);
        if (CheckPackageSize(summary.Package.Length, format) is { } sizeError) return sizeError;

        var package = await documents.OpenDocumentAsync(new DocumentIdentity.Resource(head.ResourceId), revision, actor, ct);
        return await UsePackageAsync(context, package, opened =>
        {
            if (opened.Package != summary.Package) return Task.FromResult(Stale(format));
            if (CheckFormat(opened.Current, format) is { } changed) return Task.FromResult(changed);
            return action(opened);
        });
    }

    private static async Task<IResult> RestoreVersionAsync<TContent>(HttpContext context, Guid id, string revision,
        CellBridgeActor actor, CellBridgeDocumentService documents, IAntiforgery antiforgery, DocumentFormat format,
        Func<Stream, BrowserMergeScope?, TContent> read)
    {
        if (!TryRevision(revision, out var target)) throw new KeyNotFoundException();
        var (command, requestError) = await ReadJsonCommandAsync<RestoreVersionRequest>(context, antiforgery, format,
            SaveJson, "Send the restore request as JSON.");
        if (requestError is not null) return requestError;
        if (command?.Version is not { Length: > 0 and <= 48 } version ||
            command.SourceVersion is not { Length: > 0 and <= 48 } sourceVersion ||
            !TryRevision(command.CurrentRevision, out var expected))
            return Error(StatusCodes.Status400BadRequest, "Send both the previewed version and the current document version and revision.");

        var ct = context.RequestAborted;
        var head = await ResolveVersionHeadAsync(documents, id, actor, ct);
        actor = ScopeVersionActor(actor, head, RestoreAccess);
        await RequireAccessAsync(documents, actor, head, RestoreAccess, ct);
        if (CheckDocument(head, format) is { } error) return error;
        if (head.LatestRevisionNumber != expected || Version(head.Package) != version) return Stale(format);
        if (target == expected) return Error(StatusCodes.Status409Conflict, "This revision is already current.");

        return await WithHistoricalVersionAsync(context, target, actor, documents, head, format, async opened =>
        {
            // A reloaded list can cross a lifecycle change even while the old preview is on screen.
            if (opened.Current.Package != head.Package || Version(opened.Package) != sourceVersion) return Stale(format);
            // Validate the same immutable package that native restore will publish, using the editor's normal limits.
            await OfficePackagePrefetch.WarmAsync(opened.Content, ct);
            _ = read(opened.Content, null);

            var latest = await ResolveVersionHeadAsync(documents, id, actor, ct);
            await RequireAccessAsync(documents, actor, latest, RestoreAccess, ct);
            if (latest.Package != head.Package) return Stale(format);
            if (CheckFormat(latest, format) is { } changed) return changed;

            var (_, expiresAt) = BrowserCoauthor.GetRequestIdentity(context, actor);
            var clock = context.RequestServices.GetService<TimeProvider>() ?? TimeProvider.System;
            if (expiresAt <= clock.GetUtcNow()) throw new UnauthorizedAccessException();
            return await PublishRestoreAsync(documents, id, target, expected, actor, format, ct);
        });
    }

    private static async Task<IResult> PublishRestoreAsync(CellBridgeDocumentService documents, Guid id, ulong target,
        ulong expected, CellBridgeActor actor, DocumentFormat format, CancellationToken ct)
    {
        try
        {
            var restored = await documents.RestoreRevisionAsync(id, target, expected, Guid.NewGuid().ToString("N"), actor,
                cancellationToken: ct);
            return Results.Json(new { revision = RevisionText(restored.Revision.RevisionNumber), version = Version(restored.Revision.Package) },
                JsonSerializerOptions.Web);
        }
        catch (DocumentOperationLockException error)
        {
            if (error.ErrorCode == "CoherencyFailure") return Stale(format);
            // The coordinator also uses this code for a lease held by another subject.
            if (error.ErrorCode == "FileUnauthorizedAccess")
            {
                var latest = await ResolveVersionHeadAsync(documents, id, actor, ct);
                await RequireAccessAsync(documents, actor, latest, RestoreAccess, ct);
            }
            return Locked(format);
        }
        catch (InvalidOperationException error) when (error.Message is "The current revision changed." or
            "The document lifecycle changed." or "The document changed while preparing restore.")
        {
            return Stale(format);
        }
    }

    private static async ValueTask<DocumentHead> ResolveVersionHeadAsync(CellBridgeDocumentService documents, Guid id,
        CellBridgeActor actor, CancellationToken ct) =>
        // Resolve by resource ID without running the editor-presence cleanup used by GetDocumentMetadataAsync.
        await documents.ResolveAsync(new FssHttpRequest { UseResourceId = true, ResourceId = id.ToString("D") }, actor, ct)
            ?? throw new KeyNotFoundException();

    private static CellBridgeActor ScopeVersionActor(CellBridgeActor actor, DocumentHead head, DocumentAccess access) =>
        actor with
        {
            AccessLimit = new(head.ResourceId, access & (actor.AccessLimit?.Access ?? RestoreAccess))
            {
                LifecycleGeneration = head.LifecycleGeneration,
            },
        };

    private static bool TryRevision(string? value, out ulong revision) =>
        ulong.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out revision) && revision > 0;

    private static string RevisionText(ulong revision) => revision.ToString(CultureInfo.InvariantCulture);

    private sealed record RestoreVersionRequest(string? Version, string? CurrentRevision, string? SourceVersion);
}
