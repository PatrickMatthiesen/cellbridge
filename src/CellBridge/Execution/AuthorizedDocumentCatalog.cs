using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

public sealed record AuthorizedCatalogPage(IReadOnlyList<DocumentSummary> Documents, int? NextOffset);

public static class AuthorizedDocumentCatalog
{
    /// <summary>Offset counts visible rows, never physical rows or hidden documents.</summary>
    public static async Task<AuthorizedCatalogPage> ReadAsync(CellBridgeDocumentService service,
        CellBridgeActor actor, int offset, int limit, CancellationToken cancellationToken = default)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(offset);
        var page = await ScanAsync(service, actor, null, offset, limit, null, cancellationToken);
        return new(page.Documents, page.NextKey is not null ? checked(offset + limit) : null);
    }

    /// <summary>Resume after the last visible document. The key grants no access to subsequent rows.</summary>
    public static Task<(IReadOnlyList<DocumentSummary> Documents, DocumentCatalogKey? NextKey)> ReadWindowAsync(
        CellBridgeDocumentService service, CellBridgeActor actor, DocumentCatalogKey? after, int limit,
        string? search, CancellationToken cancellationToken = default) =>
        ScanAsync(service, actor, after, 0, limit, search, cancellationToken);

    private static async Task<(IReadOnlyList<DocumentSummary> Documents, DocumentCatalogKey? NextKey)> ScanAsync(
        CellBridgeDocumentService service, CellBridgeActor actor, DocumentCatalogKey? after, int skip, int limit,
        string? search, CancellationToken cancellationToken)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(limit);
        var visible = new List<DocumentSummary>();
        DocumentCatalogKey? lastVisible = null;
        var batchSize = skip > 0 ? 256 : Math.Min(limit, 255) + 1;
        while (true)
        {
            var candidates = await service.Provider.Documents.ListAfterAsync(after, batchSize, cancellationToken);
            foreach (var candidate in candidates)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!Matches(candidate.Path)) continue;
                DocumentHead state;
                try { state = await service.ReadAuthorizedMetadataAsync(candidate, actor, cancellationToken); }
                catch (UnauthorizedAccessException) { continue; }
                catch (KeyNotFoundException) { continue; }
                // A rename during authorization must not move this page's boundary.
                if (state.PathKey != candidate.PathKey) continue;
                if (skip > 0)
                {
                    skip--;
                    continue;
                }
                // Look ahead only as far as the first authorized match. Recheck it on resume.
                if (visible.Count == limit) return (visible, lastVisible);
                visible.Add(Summarize(state));
                if (visible.Count == limit) lastVisible = new(state.PathKey, state.ResourceId);
            }
            if (candidates.Count < batchSize) return (visible, null);
            after = new(candidates[^1].PathKey, candidates[^1].ResourceId);
            batchSize = Math.Min(batchSize * 2, 256);
        }

        bool Matches(string path) => path.StartsWith("/shared/", StringComparison.OrdinalIgnoreCase) &&
            (string.IsNullOrEmpty(search) || Path.GetFileName(path.AsSpan()).Contains(search.AsSpan(), StringComparison.OrdinalIgnoreCase));
    }

    public static DocumentSummary Summarize(DocumentHead state) =>
        new(state.ResourceId, state.Path, state.Package.Length, state.ContentVersion, state.ModifiedUtc, state.ActiveEditors)
        {
            Security = state.Security,
            IsOneNoteOnline = state.Package.IsOneNoteOnline,
            PendingDeliveryCount = state.Counters.PendingDeliveries,
            DeliveryBlock = state.Delivery?.BlockedReason,
        };
}
