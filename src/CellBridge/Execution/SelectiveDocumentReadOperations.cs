using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

internal sealed class OcsWordDownloadConflictException : Exception;

public sealed record DocumentDownload(DocumentHead Current, DocumentPackage Package, Stream Content, DateTime ModifiedUtc) : IAsyncDisposable
{
    public ValueTask DisposeAsync() => Content.DisposeAsync();
}

public sealed record RevisionSummaryPage(IReadOnlyList<DocumentRevisionRecord> Revisions, int? NextOffset);

public sealed partial class CellBridgeDocumentService
{
    internal bool CanProjectWordCopy(DocumentHead head) =>
        SupportsOfficeCollaboration(head) && OfficeDocumentFormat.ForPath(head.Path)?.Extension == ".docx";

    /// <summary>Authorizes current metadata without reading graphs, receipts or history, for every policy type.</summary>
    public async ValueTask<DocumentHead> GetDocumentMetadataAsync(Guid resourceId, CellBridgeActor actor,
        CancellationToken cancellationToken = default) =>
        await ReadAuthorizedMetadataAsync(await CurrentAsync(resourceId, cancellationToken), actor, cancellationToken);

    // Built-in grants and peer checks can use the same head for one heartbeat or socket tick.
    // Keep the existing rechecks when authorization or desktop presence may require further I/O.
    internal async ValueTask<(DocumentHead Head, Func<CellBridgeActor, DocumentAccess>? SnapshotAccess)> ReadBrowserPresenceAsync(
        Guid resourceId, CellBridgeActor actor, CancellationToken cancellationToken)
    {
        var observed = await CurrentAsync(resourceId, cancellationToken);
        if (!UsesStoredGrants || observed.NextEditorExpiryUtc is not null)
            return (await ReadAuthorizedMetadataAsync(observed, actor, cancellationToken), null);

        cancellationToken.ThrowIfCancellationRequested();
        Demand(actor, observed, DocumentAccess.Read);
        return (observed, participant => Access(participant, observed));
    }

    // The catalog already selected this exact package. Check access before reading and
    // verify the current revision, lifecycle and grants again before returning any bytes.
    internal async ValueTask<byte[]?> ReadBoundedDocumentAsync(DocumentHead observed, CellBridgeActor actor,
        int maximumBytes, CancellationToken cancellationToken)
    {
        var head = await ReadAuthorizedMetadataAsync(observed, actor, cancellationToken);
        var package = head.Package;
        if (head.PathKey != observed.PathKey || package != observed.Package || package.Length > maximumBytes) return null;
        if (package.RevisionNumber != head.LatestRevisionNumber)
            throw new StorageCorruptionException("The current package disagrees with the latest revision number.");

        var bytes = new byte[checked((int)package.Length)];
        await using (var content = await provider.OpenSelectedPackageAsync(head, package, cancellationToken,
            includeZipIndex: false))
        {
            await content.ReadExactlyAsync(bytes, cancellationToken);
        }

        // Reading the stream can block. Recheck access, lifecycle, path, and revision after the bytes have been read.
        var current = await CurrentAsync(head.ResourceId, cancellationToken);
        if (!UsesStoredGrants)
        {
            actor = await AuthorizeActorAsync(actor, current, DocumentAccess.Read, cancellationToken, fresh: true);
            current = await RevalidateReadStateAsync(current, cancellationToken) ?? throw MissingDocument();
        }
        Demand(actor, current, DocumentAccess.Read);
        if (!SameReadIdentity(head, current) || current.PathKey != head.PathKey ||
            current.Package != package)
            return null;

        return bytes;
    }

    internal async ValueTask<DocumentHead> ReadAuthorizedMetadataAsync(DocumentHead observed, CellBridgeActor actor,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        actor = await AuthorizeActorAsync(actor, observed, DocumentAccess.Read, cancellationToken, fresh: actor.Authorization is null);
        var current = await RevalidateAfterAuthorizationAsync(observed, cancellationToken) ?? throw MissingDocument();
        Demand(actor, current, DocumentAccess.Read);
        return await RefreshPresenceAsync(current, actor, cancellationToken);
    }

    internal async ValueTask<DocumentHead?> FindDocumentMetadataByPathKeyAsync(string pathKey,
        CellBridgeActor actor, CancellationToken cancellationToken)
    {
        var observed = await provider.Documents.FindAsync(new DocumentIdentity.Path(pathKey), cancellationToken);
        if (observed is null) return null;
        actor = await AuthorizeActorAsync(actor, observed, DocumentAccess.Read, cancellationToken, fresh: actor.Authorization is null);
        var current = await RevalidateAfterAuthorizationAsync(observed, cancellationToken);
        if (current is null) return null;
        Demand(actor, current, DocumentAccess.Read);
        return await RefreshPresenceAsync(current, actor, cancellationToken);
    }

    private async ValueTask<DocumentHead> RefreshPresenceAsync(DocumentHead head, CellBridgeActor actor,
        CancellationToken cancellationToken)
    {
        if (head.NextEditorExpiryUtc is null) return head;
        for (var attempt = 0; attempt < 4; attempt++)
        {
            // Presence expiry uses the provider clock. Documents without participants
            // keep the metadata-only read path; active participants are bounded controls.
            var control = await provider.Documents.ReadControlAsync(head.ResourceId, cancellationToken) ?? throw MissingDocument();
            Demand(actor, control.Head, DocumentAccess.Read);
            if (control.Head.NextEditorExpiryUtc is not { } expiry || expiry > control.UtcNow) return control.Head;
            var result = await provider.Documents.ExecuteControlAsync(new DocumentControlCommand.ExpireEditors(
                head.ResourceId, Admission(actor, control.Head)), cancellationToken);
            Demand(actor, result.Current.Head, DocumentAccess.Read);
            if (!result.Changed && result.Current.Head.StateVersion != control.Head.StateVersion) continue;
            if (result.ErrorCode is not null) throw new UnauthorizedAccessException("Current presence access validation failed.");
            return result.Current.Head;
        }
        throw new InvalidOperationException("The document changed while expiring editor presence.");
    }

    public async ValueTask<RevisionSummaryPage> ListRevisionSummariesAsync(Guid resourceId, int offset, int limit,
        CellBridgeActor actor, CancellationToken cancellationToken = default)
    {
        var page = await ReadRevisionPageAsync(resourceId, offset, limit, actor, null, cancellationToken);
        return new(page.Revisions, page.NextOffset);
    }

    private async ValueTask<DocumentRevisionPage> ReadRevisionPageAsync(Guid resourceId, int offset, int limit,
        CellBridgeActor actor, ulong? beforeRevision, CancellationToken cancellationToken)
    {
        DocumentRevisionPage.ValidatePage(offset, limit);
        actor = await AuthorizeResourceActorAsync(actor, resourceId, DocumentAccess.Read, cancellationToken, fresh: actor.Authorization is null);
        var page = await provider.Documents.ReadRevisionsAsync(resourceId, offset, limit, beforeRevision, cancellationToken) ?? throw MissingDocument();
        Demand(actor, page.Current, DocumentAccess.Read);
        foreach (var revision in page.Revisions) ValidateRevision(page.Current, revision);
        return page;
    }

    public async ValueTask<DocumentRevisionRecord> GetRevisionSummaryAsync(Guid resourceId, ulong revisionNumber,
        CellBridgeActor actor, CancellationToken cancellationToken = default)
    {
        actor = await AuthorizeResourceActorAsync(actor, resourceId, DocumentAccess.Read, cancellationToken, fresh: actor.Authorization is null);
        var result = await provider.Documents.ReadRevisionAsync(resourceId, revisionNumber, cancellationToken) ?? throw MissingDocument();
        if (result.Current.IsDeleted) throw MissingDocument();
        Demand(actor, result.Current, DocumentAccess.Read);
        var revision = result.Revision ?? throw new KeyNotFoundException("The requested version does not exist.");
        ValidateRevision(result.Current, revision, revisionNumber);
        return revision;
    }

    /// <summary>Returns headers and verified canonical bytes from one immutable selection.</summary>
    /// <remarks>For an online OneNote resource these are the stored graph bytes. Use
    /// <see cref="ReadOneNoteFileAsync"/> and <see cref="CellBridge.FssHttpB.OneNoteStandaloneWriter"/>
    /// to produce a standalone OneNote file.</remarks>
    public async ValueTask<DocumentDownload> OpenDocumentAsync(DocumentIdentity identity, ulong? revisionNumber, CellBridgeActor actor,
        CancellationToken cancellationToken = default) =>
        (await OpenDocumentIfAsync(identity, revisionNumber, actor, static (_, _, _) => true, cancellationToken)).Download!;

    // Conditional HTTP reads must evaluate validators and open bytes from the same
    // selection. Even a skipped open must pass the final access and lifecycle check.
    internal async ValueTask<(DocumentDownload? Download, DocumentAccess Access)> OpenDocumentIfAsync(
        DocumentIdentity identity, ulong? revisionNumber,
        CellBridgeActor actor, Func<DocumentHead, DocumentPackage, DateTime, bool> shouldOpen, CancellationToken cancellationToken,
        Func<Stream, CancellationToken, ValueTask>? prepareTransfer = null, bool includeZipIndex = true,
        long? maxSelectedElementBytes = null,
        Func<DocumentHead, CancellationToken, ValueTask<(Stream? Copy, bool OpenBase)>>? openCurrentCopy = null)
    {
        var head = await provider.Documents.FindAsync(identity, cancellationToken) ?? throw MissingDocument();
        actor = await AuthorizeActorAsync(actor, head, DocumentAccess.Read, cancellationToken, fresh: actor.Authorization is null);
        Demand(actor, head, DocumentAccess.Read);
        DocumentPackage package;
        var modifiedUtc = head.ModifiedUtc;
        if (revisionNumber is { } number)
        {
            var selected = await provider.Documents.ReadRevisionAsync(head.ResourceId, number, cancellationToken) ?? throw MissingDocument();
            Demand(actor, selected.Current, DocumentAccess.Read);
            var revision = selected.Revision ?? throw new KeyNotFoundException("The requested version does not exist.");
            ValidateRevision(selected.Current, revision, number);
            head = selected.Current;
            package = revision.Package;
            modifiedUtc = revision.CreatedUtc;
        }
        else
        {
            package = head.Package;
            if (package.RevisionNumber != head.LatestRevisionNumber)
                throw new StorageCorruptionException("The current package disagrees with the latest revision number.");
        }
        // A download copy can include accepted edits beyond the stored base package.
        // Keep it inside the same permission and lifecycle checks as the original.
        var wordCopy = revisionNumber is null && openCurrentCopy is not null && CanProjectWordCopy(head);
        Stream? stream = null;
        if (shouldOpen(head, package, modifiedUtc))
        {
            var openBase = true;
            if (wordCopy) (stream, openBase) = await openCurrentCopy!(head, cancellationToken);
            if (openBase)
                stream = await provider.OpenSelectedPackageAsync(head, package, cancellationToken, includeZipIndex,
                    maxSelectedElementBytes);
        }
        try
        {
            if (stream is not null && prepareTransfer is not null)
                await prepareTransfer(stream, cancellationToken);
            var current = await CurrentAsync(head.ResourceId, cancellationToken);
            var access = Demand(actor, current, DocumentAccess.Read);
            if (current.LifecycleGeneration != package.LifecycleGeneration) throw new UnauthorizedAccessException("The document lifecycle changed.");
            // A checkpoint can clear pending edits between selecting the base and
            // checking the room. Never pair that empty room with the older base.
            if (wordCopy && (current.Package != package || current.PathKey != head.PathKey))
                throw new OcsWordDownloadConflictException();
            // Return access from the final check, while the bytes and metadata stay
            // paired with the original immutable selection.
            return (stream is null ? null : new DocumentDownload(head, package, stream, modifiedUtc), access);
        }
        catch
        {
            if (stream is not null) await stream.DisposeAsync();
            throw;
        }
    }

    private static void ValidateRevision(DocumentHead current, DocumentRevisionRecord revision, ulong? selection = null)
    {
        if (revision.ResourceId != current.ResourceId || revision.LifecycleGeneration != current.LifecycleGeneration)
            throw new StorageCorruptionException("The selected revision identity disagrees with the current document.");
        if ((selection is { } number && revision.RevisionNumber != number) || revision.Package.RevisionNumber != revision.RevisionNumber)
            throw new StorageCorruptionException("The selected revision number disagrees.");
    }

    private static KeyNotFoundException MissingDocument() => new("Document does not exist.");
}
