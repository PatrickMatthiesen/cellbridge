using System.Globalization;
using System.Security.Cryptography;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;

namespace CellBridge.WebDemo.Pages;

public sealed class IndexModel(
    DocumentWorkspace workspace,
    AuthenticationOrigin origin,
    IDataProtectionProvider protection,
    ILogger<IndexModel> logger) : PageModel
{
    private const int PageSize = 24;
    [BindProperty(SupportsGet = true)] public string? Search { get; set; }
    [BindProperty(SupportsGet = true)] public string? Cursor { get; set; }
    public string? NextCursor { get; private set; }
    public IReadOnlyList<DocumentCard> Documents { get; private set; } = [];
    public bool IsUnavailable { get; private set; }
    public string? ErrorMessage { get; private set; }
    public string? CreateError { get; private set; }
    [BindProperty] public string NewName { get; set; } = "";
    [BindProperty] public string NewType { get; set; } = "docx";
    [TempData] public string? CreatedMessage { get; set; }

    public async Task<IActionResult> OnPostCreateAsync(CancellationToken cancellationToken)
    {
        if (!User.HasClaim("cellbridge:create", "true")) return Forbid();
        if (string.IsNullOrWhiteSpace(NewName) || NewName.Length > 120 ||
            NewType is not ("docx" or "xlsx" or "pptx"))
        {
            CreateError = "Enter a name of up to 120 characters and choose a document type.";
        }
        else
        {
            var actor = CellBridgeActor.FromPrincipal(User);
            if (actor is null) return Unauthorized();
            try
            {
                var result = await workspace.CreateAsync(NewName.Trim(), NewType, actor, cancellationToken);
                if (result.Document is { } created)
                {
                    // A new name may sort beyond the first page of a large library.
                    CreatedMessage = "Document created. Open it in Office or edit it in your browser.";
                    return RedirectToPage(new { document = created.ResourceId });
                }
                CreateError = result.Error ?? "The document could not be created.";
            }
            catch (StorageUnavailableException exception)
            {
                logger.LogWarning(exception, "Unable to create a document.");
                CreateError = "The document store is unavailable. Refresh the library before retrying to check whether the file was created.";
            }
        }
        await OnGetAsync(cancellationToken);
        return Page();
    }

    public async Task OnGetAsync(CancellationToken cancellationToken, Guid? document = null)
    {
        Response.Headers.CacheControl = "no-store";
        var actor = CellBridgeActor.FromPrincipal(User);
        if (actor is null)
        {
            IsUnavailable = true;
            ErrorMessage = "Your sign-in does not identify a document user.";
            return;
        }
        Search = Search?.Trim();
        var protector = protection.CreateProtector("CellBridge.WebDemo.Library.v2", actor.Identity.Subject, Search ?? "")
            .ToTimeLimitedDataProtector();
        DocumentCatalogKey? after = null;
        if (Cursor is not null)
        {
            try
            {
                var key = protector.Unprotect(Cursor);
                after = new(key[32..], Guid.ParseExact(key.AsSpan(0, 32), "N"));
            }
            catch (CryptographicException)
            {
                Response.StatusCode = StatusCodes.Status400BadRequest;
                IsUnavailable = true;
                ErrorMessage = "This page link is invalid or expired. Start again from the first page.";
                return;
            }
        }
        try
        {
            var publicBaseUri = new Uri(origin.Value + "/");
            if (Request.Query.ContainsKey(nameof(document)))
            {
                var file = document is { } id ? await workspace.FindAsync(id, actor, cancellationToken) : null;
                if (file is null)
                {
                    Response.StatusCode = StatusCodes.Status404NotFound;
                    IsUnavailable = true;
                    ErrorMessage = "This file is unavailable or you do not have permission to view it.";
                    return;
                }
                Search = file.Name;
                Documents = [ToCard(file, publicBaseUri)];
                return;
            }
            var page = await workspace.ReadWindowAsync(actor, after, PageSize, Search, cancellationToken);
            Documents = page.Documents.Select(document => ToCard(document, publicBaseUri)).ToArray();
            // Fixed-width ID followed by the raw path avoids escaping Unicode into a long query string.
            if (page.NextKey is { } next)
                NextCursor = protector.Protect($"{next.ResourceId:N}{next.PathKey}", TimeSpan.FromHours(1));
        }
        catch (StorageUnavailableException exception)
        {
            logger.LogWarning(exception, "The document library is unavailable.");
            IsUnavailable = true;
            ErrorMessage = "The document library is unavailable. Try again.";
        }
    }

    private static DocumentCard ToCard(DocumentListing document, Uri publicBaseUri)
    {
        var hasSafeUri = DocumentLinks.TryBuildDocumentUri(publicBaseUri, document.Path, out var documentUri);
        var application = DocumentLinks.GetApplication(document.Name, document.Path);
        var officeLaunchUrl = hasSafeUri ? DocumentLinks.BuildOfficeLaunchUrl(application, documentUri) : null;

        return new DocumentCard(
            string.IsNullOrWhiteSpace(document.Name) ? document.Path : document.Name,
            document.Path,
            document.ContentType,
            FormatSize(document.Size),
            FormatModified(document.LastModifiedUtc),
            document.Version,
            Math.Max(0, document.ActiveEditors),
            application,
            hasSafeUri ? DocumentLinks.BuildDownloadUri(documentUri) : null,
            officeLaunchUrl)
        {
            ResourceId = document.ResourceId,
            CanDelete = document.CanDelete,
        };
    }

    private static string FormatSize(long size) => size switch
    {
        < 0 => "Size unavailable",
        < 1024 => $"{size:N0} B",
        < 1024 * 1024 => $"{size / 1024d:N1} KB",
        _ => $"{size / (1024d * 1024d):N1} MB",
    };

    private static string FormatModified(DateTime value) => value == default
        ? "Modified date unavailable"
        : $"Updated {value.ToUniversalTime().ToString("dd MMM yyyy, HH:mm", CultureInfo.InvariantCulture)} UTC";
}
