using System.Globalization;
using System.Security.Cryptography;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace CellBridge.WebDemo.Pages;

public sealed class HistoryModel(CellBridgeDocumentService documents, IDataProtectionProvider protection,
    ILogger<HistoryModel> logger) : PageModel
{
    private const int PageSize = 25;

    public Guid ResourceId { get; private set; }
    public string FileName { get; private set; } = "";
    public bool IsOneNoteSection => Path.GetExtension(FileName).Equals(".one", StringComparison.OrdinalIgnoreCase);
    public bool IsOneNoteIndex => Path.GetExtension(FileName).Equals(".onetoc2", StringComparison.OrdinalIgnoreCase);
    public bool IsLaterPage { get; private set; }
    public string? NextCursor { get; private set; }
    public string? ErrorMessage { get; private set; }
    public IReadOnlyList<SavedRevision> Revisions { get; private set; } = [];

    public async Task<IActionResult> OnGetAsync(Guid resourceId, string? cursor, CancellationToken cancellationToken)
    {
        Response.Headers.CacheControl = "private, no-store";
        var actor = CellBridgeActor.FromPrincipal(User);
        if (actor is null) return Unauthorized();
        ResourceId = resourceId;

        try
        {
            var request = new FssHttpRequest { UseResourceId = true, ResourceId = resourceId.ToString("D") };
            // Resolve the current head without the editor-presence cleanup performed by GetDocumentMetadataAsync.
            var head = await documents.ResolveAsync(request, actor, cancellationToken);
            if (head is null || !head.Path.StartsWith("/shared/", StringComparison.OrdinalIgnoreCase)) return NotFound();

            var protector = protection.CreateProtector("CellBridge.WebDemo.History.v1", actor.Identity.Subject,
                request.ResourceId, head.LifecycleGeneration.ToString(CultureInfo.InvariantCulture)).ToTimeLimitedDataProtector();
            var latestRevision = head.LatestRevisionNumber.ToString(CultureInfo.InvariantCulture);
            var offset = 0;
            if (Request.Query.TryGetValue("cursor", out var cursors))
            {
                if (cursors.Count != 1 || string.IsNullOrEmpty(cursor) || cursor.Length > 512)
                    return InvalidCursor();
                string[] fields;
                try { fields = protector.Unprotect(cursor).Split(':', 2); }
                catch (CryptographicException) { return InvalidCursor(); }
                if (fields.Length != 2 || !int.TryParse(fields[1], NumberStyles.None, CultureInfo.InvariantCulture, out offset))
                    return InvalidCursor();
                if (fields[0] != latestRevision) return ChangedHistory();
            }

            var scopedActor = actor with
            {
                AccessLimit = new(resourceId, DocumentAccess.Read) { LifecycleGeneration = head.LifecycleGeneration },
            };
            var page = await documents.ListRevisionSummariesAsync(resourceId, offset, PageSize, scopedActor, cancellationToken);
            var current = await documents.ResolveAsync(request, scopedActor, cancellationToken);
            if (current is null) return NotFound();
            if (current.LatestRevisionNumber != head.LatestRevisionNumber || current.Path != head.Path)
                return ChangedHistory();

            FileName = Path.GetFileName(current.Path);
            IsLaterPage = offset != 0;
            Revisions = page.Revisions.Select(revision => new SavedRevision(
                revision.RevisionNumber.ToString(CultureInfo.InvariantCulture),
                DateTime.SpecifyKind(revision.CreatedUtc, DateTimeKind.Utc),
                FormattableString.Invariant($"~/_cellbridge/history/{resourceId:D}/{head.LifecycleGeneration}/{revision.RevisionNumber}"),
                revision.Package.IsOneNoteOnline)).ToArray();
            if (page.NextOffset is { } nextOffset)
                NextCursor = protector.Protect(FormattableString.Invariant($"{latestRevision}:{nextOffset}"), TimeSpan.FromHours(1));
            return Page();
        }
        catch (UnauthorizedAccessException) { return NotFound(); }
        catch (KeyNotFoundException) { return NotFound(); }
        catch (StorageUnavailableException exception)
        {
            logger.LogWarning(exception, "Unable to load saved revision history.");
            return Error(StatusCodes.Status503ServiceUnavailable, "Saved history is temporarily unavailable. Try again.");
        }
    }

    private IActionResult InvalidCursor() =>
        Error(StatusCodes.Status400BadRequest, "This page link is invalid or expired. Start again from the first page.");

    private IActionResult ChangedHistory() =>
        Error(StatusCodes.Status409Conflict, "The file changed while you were viewing its history. Start again from the first page.");

    private IActionResult Error(int statusCode, string message)
    {
        Response.StatusCode = statusCode;
        ErrorMessage = message;
        return Page();
    }

    public sealed record SavedRevision(string Number, DateTime SavedUtc, string DownloadPath, bool CheckExport);
}
