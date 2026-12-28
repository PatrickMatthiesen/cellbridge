using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.WebDemo;

public sealed class OneNoteNotebookLibrary(CellBridgeDocumentService service, CellBridgeOptions options,
    ILogger<OneNoteNotebookLibrary> logger)
{
    internal const int NameLimit = 80;
    private const string Root = "/shared/";
    private const string IndexName = "Open Notebook.onetoc2";
    private const string FolderConflict = "That notebook folder name is unavailable. Choose a different name.";

    public bool Enabled => options.EnableOneNoteDiscovery;

    public async Task<(int StatusCode, Guid? NotebookId, string? Error)> CreateAsync(string? notebookName,
        string? sectionName, CellBridgeActor actor, CancellationToken cancellationToken)
    {
        if (!Enabled) return (StatusCodes.Status404NotFound, null, null);
        if (!actor.CanCreate) return (StatusCodes.Status403Forbidden, null, null);

        var folder = notebookName?.Trim() ?? "";
        var section = sectionName?.Trim() ?? "";
        if (!IsValidName(folder))
            return (StatusCodes.Status400BadRequest, null, $"Enter a valid notebook name of up to {NameLimit} characters.");
        if (!IsValidName(section) || section.EndsWith(".one", StringComparison.OrdinalIgnoreCase))
            return (StatusCodes.Status400BadRequest, null, $"Enter a valid section name of up to {NameLimit} characters without .one.");

        var folderKey = StorageIds.PathKey(Root + folder);
        var prefix = folderKey + "/";
        var firstChild = await service.Provider.Documents.ListAfterAsync(new(prefix, Guid.Empty), 1,
            cancellationToken);
        if ((firstChild.Count != 0 && firstChild[0].PathKey.StartsWith(prefix, StringComparison.Ordinal)) ||
            await service.Provider.Documents.FindAsync(new DocumentIdentity.Path(folderKey), cancellationToken) is not null)
            return (StatusCodes.Status409Conflict, null, FolderConflict);

        var escapedFolder = Root + Uri.EscapeDataString(folder) + "/";
        var sectionFile = section + ".one";
        var notebookId = Guid.NewGuid();
        var sectionId = Guid.NewGuid();
        var indexGraph = OneNoteOnlineFactory.CreateTableOfContents(IndexName, [new(sectionFile, sectionId)], notebookId);
        var sectionGraph = OneNoteOnlineFactory.CreateSection(sectionFile, sectionId, notebookId);

        // The fixed index path is the creation claim. The document service creates both files
        // under the same explicit owner, with no grants inherited from the virtual folder.
        DocumentHead? index = null;
        try
        {
            index = await service.CreateOneNoteFileAsync(escapedFolder + Uri.EscapeDataString(IndexName), indexGraph,
                actor, cancellationToken);
            if (index is null) return (StatusCodes.Status409Conflict, null, FolderConflict);
            var created = await service.CreateOneNoteFileAsync(escapedFolder + Uri.EscapeDataString(sectionFile),
                sectionGraph, actor, cancellationToken);
            if (created is not null) return (StatusCodes.Status201Created, index.ResourceId, null);

            return (StatusCodes.Status409Conflict, null, await UndoIndexAsync(index, actor) ? FolderConflict :
                "The section could not be created and the notebook index may remain. Refresh the library before retrying.");
        }
        catch (StorageQuotaExceededException)
        {
            var removed = index is null || await UndoIndexAsync(index, actor);
            return (StatusCodes.Status507InsufficientStorage, null, removed
                ? "The document store has reached its storage limit."
                : "The store reached its storage limit and the notebook index may remain. Refresh the library before retrying.");
        }
        catch (UnauthorizedAccessException)
        {
            var removed = index is null || await UndoIndexAsync(index, actor);
            return (StatusCodes.Status403Forbidden, null, removed
                ? "You do not have permission to create this notebook."
                : "The section could not be created and the notebook index may remain. Refresh the library before retrying.");
        }
        // Unavailable storage or cancellation can leave a committed write with an unknown
        // outcome. Preserve the index in those cases so a committed section stays linked.
    }

    internal static string? NotebookFolder(string path)
    {
        var segments = path.Split('/');
        return segments is ["", _, var name, var index] &&
            path.StartsWith(Root, StringComparison.OrdinalIgnoreCase) && IsValidName(name) &&
            index.Equals(IndexName, StringComparison.OrdinalIgnoreCase)
            ? path[..(path.LastIndexOf('/') + 1)] : null;
    }

    internal async Task<bool> CanOpenAsync(DocumentListing index, string folder, CellBridgeActor actor,
        CancellationToken cancellationToken)
    {
        var prefix = StorageIds.PathKey(folder);
        var candidates = await service.Provider.Documents.ListAfterAsync(new(prefix, Guid.Empty), 64, cancellationToken);
        // A new notebook has one section. Avoid offering a launch for an incomplete
        // creation, or treating access to the index as access to a section.
        foreach (var candidate in candidates)
        {
            if (!candidate.PathKey.StartsWith(prefix, StringComparison.Ordinal)) break;
            if (!candidate.Package.IsOneNoteOnline || candidate.Package.HostFileExtension != ".one" ||
                candidate.PathKey.AsSpan(prefix.Length).Contains('/'))
                continue;

            try
            {
                var section = await service.GetDocumentMetadataAsync(candidate.ResourceId, actor, cancellationToken);
                if (section.PathKey != candidate.PathKey || !section.Package.IsOneNoteOnline ||
                    section.Package.HostFileExtension != ".one") continue;
                var current = await service.GetDocumentMetadataAsync(index.ResourceId, actor, cancellationToken);
                return current.Path == index.Path && current.Package.IsOneNoteOnline &&
                    current.Package.HostFileExtension == ".onetoc2";
            }
            catch (UnauthorizedAccessException) { }
            catch (KeyNotFoundException) { }
        }
        return false;
    }

    private async Task<bool> UndoIndexAsync(DocumentHead index, CellBridgeActor actor)
    {
        // Roll back only our own original, unmodified index, even if the request has ended.
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(5));
        try
        {
            var result = await service.DeleteDocumentAsync(index.ResourceId, index.LifecycleGeneration, index.StateVersion,
                actor, timeout.Token);
            if (result is DocumentDeletionStatus.Deleted or DocumentDeletionStatus.NotFound) return true;
            logger.LogWarning("Notebook index {ResourceId} changed during creation and was left in place.", index.ResourceId);
        }
        catch (Exception exception) when (exception is StorageUnavailableException or UnauthorizedAccessException or OperationCanceledException)
        {
            logger.LogWarning(exception, "Unable to remove incomplete notebook index {ResourceId}.", index.ResourceId);
        }
        return false;
    }

    private static bool IsValidName(string value)
    {
        if (value.Length is 0 or > NameLimit || value.StartsWith('.') || value.EndsWith('.') ||
            value.IndexOfAny(['/', '\\', ':', '*', '?', '"', '<', '>', '|']) >= 0 || value.Any(char.IsControl)) return false;

        var name = value.ToUpperInvariant();
        if (name is "_VTI_BIN" or "_VTI_INF.HTML" or "_CELLBRIDGE") return false;
        var stem = name.Split('.', 2)[0].TrimEnd();
        return stem is not ("CON" or "PRN" or "AUX" or "NUL") &&
            !(stem.Length == 4 && (stem.StartsWith("COM", StringComparison.Ordinal) ||
                stem.StartsWith("LPT", StringComparison.Ordinal)) && "123456789¹²³".Contains(stem[3]));
    }
}
