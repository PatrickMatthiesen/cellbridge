using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;

namespace CellBridge.WebDemo;

/// <summary>Sample document management shared by the library page and JSON endpoints.</summary>
public sealed class DocumentWorkspace(CellBridgeDocumentService service)
{
    public async Task<DocumentListingPage> ReadAsync(CellBridgeActor actor, int offset, int limit,
        CancellationToken cancellationToken)
    {
        var page = await AuthorizedDocumentCatalog.ReadAsync(service, actor, offset, limit, cancellationToken);
        return new(page.Documents.Select(document => ToListing(document, actor)).ToArray(), page.NextOffset);
    }

    public async Task<(DocumentListing[] Documents, DocumentCatalogKey? NextKey)> ReadWindowAsync(CellBridgeActor actor,
        DocumentCatalogKey? after, int limit, string? search, CancellationToken cancellationToken)
    {
        var page = await AuthorizedDocumentCatalog.ReadWindowAsync(service, actor, after, limit, search, cancellationToken);
        return (page.Documents.Select(document => ToListing(document, actor)).ToArray(), page.NextKey);
    }

    public async Task<DocumentListing?> FindAsync(Guid resourceId, CellBridgeActor actor, CancellationToken cancellationToken)
    {
        DocumentHead head;
        try { head = await service.GetDocumentMetadataAsync(resourceId, actor, cancellationToken); }
        catch (UnauthorizedAccessException) { return null; }
        catch (KeyNotFoundException) { return null; }
        return head.Path.StartsWith("/shared/", StringComparison.OrdinalIgnoreCase)
            ? ToListing(AuthorizedDocumentCatalog.Summarize(head), actor) : null;
    }

    private static DocumentListing ToListing(DocumentSummary document, CellBridgeActor actor) =>
        new(document.Path, Path.GetFileName(document.Path), DocumentLibrary.ContentType(document.Path),
            document.Length, document.ContentVersion, document.ModifiedUtc, document.ActiveEditors)
        {
            ResourceId = document.ResourceId,
            IsOneNoteOnline = document.IsOneNoteOnline,
            CanDelete = document.Security.Owner == actor.Identity.Subject &&
                document.Security.AccessFor(actor.Identity.Subject).HasFlag(DocumentAccess.Write),
        };

    public async Task<DocumentWorkspaceCreation> CreateAsync(string? name, string? type, CellBridgeActor actor,
        CancellationToken cancellationToken)
    {
        if (!actor.CanCreate)
            return new(StatusCodes.Status403Forbidden, null, "You do not have permission to create documents.");
        cancellationToken.ThrowIfCancellationRequested();
        var template = DocumentCreation.Prepare(name, type, out var error);
        if (template is null) return new(StatusCodes.Status400BadRequest, null, error);
        DocumentHead? created;
        try { created = await service.CreateAsync(template.EscapedPath, template.Content, actor, cancellationToken); }
        catch (StorageQuotaExceededException exception)
        {
            return new(StatusCodes.Status507InsufficientStorage, null, exception.Message, exception.Budget);
        }
        return created is null
            ? new(StatusCodes.Status409Conflict, null, "A document with that name already exists.")
            : new(StatusCodes.Status201Created, ToListing(AuthorizedDocumentCatalog.Summarize(created), actor),
                null, Location: template.EscapedPath);
    }
}

public sealed record DocumentListingPage(IReadOnlyList<DocumentListing> Documents, int? NextOffset);
public sealed record DocumentWorkspaceCreation(int StatusCode, DocumentListing? Document, string? Error,
    string? Budget = null, string? Location = null);
