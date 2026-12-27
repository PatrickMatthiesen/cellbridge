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
    OneNoteNotebookLibrary notebooks,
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
    public bool CanCreateNotebook => notebooks.Enabled && CellBridgeActor.FromPrincipal(User)?.CanCreate == true;
    public string? NotebookError { get; private set; }
    [BindProperty] public string? NotebookName { get; set; }
    [BindProperty] public string? SectionName { get; set; }
    [BindProperty] public string NewName { get; set; } = "";
    [BindProperty] public string NewType { get; set; } = "docx";
    [TempData] public string? CreatedMessage { get; set; }

    public async Task<IActionResult> OnPostCreateAsync([FromForm] bool openNote, CancellationToken cancellationToken)
    {
        if (!User.HasClaim("cellbridge:create", "true")) return Forbid();
        if (string.IsNullOrWhiteSpace(NewName) || NewName.Length > 120)
        {
            CreateError = "Enter a name of up to 120 characters and choose a document type.";
        }
        else if (openNote && NewType is not ("md" or "txt"))
        {
            CreateError = "Choose Markdown or plain text.";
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
                    if (openNote) return LocalRedirect(Url.Content($"~/notes/{created.ResourceId:D}"));

                    // A new name may sort beyond the first page of a large library.
                    CreatedMessage = Path.GetExtension(created.Name).ToLowerInvariant() is ".md" or ".txt"
                        ? "Note created. Open it in your browser."
                        : "Document created. Open it in Office or edit it in your browser.";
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
        if (openNote)
        {
            TempData[nameof(NotesModel.NoteCreateError)] = CreateError;
            return RedirectToPage("/Notes");
        }
        await OnGetAsync(cancellationToken);
        return Page();
    }

    public async Task<IActionResult> OnPostCreateNotebookAsync(CancellationToken cancellationToken)
    {
        if (!notebooks.Enabled) return NotFound();
        var actor = CellBridgeActor.FromPrincipal(User);
        if (actor is null) return Unauthorized();
        if (!actor.CanCreate) return Forbid();

        int status;
        try
        {
            var result = await notebooks.CreateAsync(NotebookName, SectionName, actor, cancellationToken);
            if (result.NotebookId is { } id)
            {
                CreatedMessage = "Notebook created. Open it in desktop OneNote.";
                return RedirectToPage(new { document = id });
            }
            status = result.StatusCode;
            NotebookError = result.Error;
        }
        catch (StorageUnavailableException exception)
        {
            logger.LogWarning(exception, "Unable to confirm OneNote notebook creation.");
            status = StatusCodes.Status503ServiceUnavailable;
            NotebookError = "The store is unavailable. Refresh the library before retrying to check what was created.";
        }

        await OnGetAsync(cancellationToken);
        Response.StatusCode = status;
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
            var publicBaseUri = new Uri(origin.Value + Request.PathBase.ToUriComponent().TrimEnd('/') + "/");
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
                Documents = [await ToCardAsync(file, publicBaseUri, actor, cancellationToken)];
                return;
            }
            var page = await workspace.ReadWindowAsync(actor, after, PageSize, Search, cancellationToken);
            var cards = new List<DocumentCard>(page.Documents.Length);
            foreach (var listing in page.Documents)
                cards.Add(await ToCardAsync(listing, publicBaseUri, actor, cancellationToken));
            Documents = cards;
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

    private async Task<DocumentCard> ToCardAsync(DocumentListing document, Uri publicBaseUri,
        CellBridgeActor actor, CancellationToken cancellationToken)
    {
        var hasSafeUri = DocumentLinks.TryBuildDocumentUri(publicBaseUri, document.Path, out var documentUri);
        var application = DocumentLinks.GetApplication(document.Name, document.Path);
        var officeLaunchUrl = hasSafeUri ? DocumentLinks.BuildOfficeLaunchUrl(application, documentUri) : null;
        var folder = notebooks.Enabled && document.IsOneNoteOnline
            ? OneNoteNotebookLibrary.NotebookFolder(document.Path) : null;
        bool onlineSection = document.IsOneNoteOnline && document.Name.EndsWith(".one", StringComparison.OrdinalIgnoreCase);
        if (folder is not null && DocumentLinks.TryBuildDocumentUri(publicBaseUri, folder, out var notebookUri) &&
            await notebooks.CanOpenAsync(document, folder, actor, cancellationToken))
            officeLaunchUrl = DocumentLinks.BuildOneNoteLaunchUrl(notebookUri);

        return new DocumentCard(
            string.IsNullOrWhiteSpace(document.Name) ? document.Path : document.Name,
            document.Path,
            document.ContentType,
            document.IsOneNoteOnline ? $"Stored {FormatSize(document.Size)}" : FormatSize(document.Size),
            FormatModified(document.LastModifiedUtc),
            document.Version,
            Math.Max(0, document.ActiveEditors),
            application,
            hasSafeUri && folder is null && !onlineSection ? DocumentLinks.BuildDownloadUri(documentUri) : null,
            officeLaunchUrl)
        {
            ResourceId = document.ResourceId,
            CanDelete = document.CanDelete,
            IsOnlineSection = onlineSection,
            NotebookName = folder is null ? null : Path.GetFileName(folder.TrimEnd('/')),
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
