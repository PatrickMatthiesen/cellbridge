using System.Diagnostics.CodeAnalysis;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

internal sealed record OfficeCollaborationAdmission(CellBridgeActor Actor, CollaborationControl Control);

// Only scalar, committed file metadata crosses into the transient RTC queue.
internal readonly record struct OfficeFilePublication(Guid ResourceId, long LifecycleGeneration,
    uint ContentVersion, ulong RevisionNumber, Guid Id)
{
    internal bool IsValid => ResourceId != Guid.Empty && LifecycleGeneration > 0 &&
        ContentVersion > 0 && RevisionNumber > 0 && Id != Guid.Empty;
}

internal sealed record OfficeCollaborationScope(Guid Resource, long Generation, uint ContentVersion,
    DocumentAuthorizationBinding? Policy, string Path, DateTimeOffset Expires, CollaborationChange Change,
    Func<ulong, ValueTask<bool>> PrepareResponseAsync)
{
    internal bool Permits(DocumentHead head, DateTimeOffset now) =>
        head.ResourceId == Resource && head.LifecycleGeneration == Generation && head.Path == Path &&
        head.Security.AuthorizationPolicy == Policy && now < Expires;
}

internal interface IExcelCollaborationPublisher
{
    ValueTask<ExcelCollaborationEdit?> PrepareAsync(DocumentControlRead control, Guid writer,
        ValidatedZipIndex previous, ValidatedZipIndex candidate, Func<ChunkMapStream> openWorkbook,
        CancellationToken cancellationToken);
}

// A verified full OCS read can confirm the active editor even when the file
// lacks Excel's merge base. In that case the publication replaces the room.
internal sealed record ExcelCollaborationEdit(Guid ActiveExcelWriter, CollaborationChange? Change = null,
    IDisposable? Parts = null) : IDisposable
{
    public void Dispose() => Parts?.Dispose();
}

public sealed partial class CellBridgeDocumentService
{
    internal event Action<OfficeFilePublication>? FilePublished;
    internal IExcelCollaborationPublisher? ExcelCollaboration { get; set; }

    // The repository compares the room cursor under the same guard as the document head.
    private async ValueTask<PublicationResult> PublishWithCollaborationFenceAsync(DocumentHead head, CellBridgeActor actor,
        DocumentStagingContent staging, PreparedDocumentPublication publication, CancellationToken cancellationToken)
    {
        if (actor.CollaborationScope is { } scope)
        {
            // Staging may outlive the ticket. Check the original room version here,
            // before publication, so receipt recovery can still read the new version.
            if (!scope.Permits(head, _authorizationTime.GetUtcNow()))
                return new(PublicationStatus.ProtocolError, head)
                {
                    ErrorCode = "AccessDenied",
                };
            if (head.ContentVersion != scope.ContentVersion)
                return new(PublicationStatus.ProtocolError, head)
                {
                    ErrorCode = "CoherencyFailure",
                    ErrorMessage = "The selected collaboration version changed.",
                };
            publication = publication with { Collaboration = scope.Change };
        }
        var result = await staging.PublishAsync(publication, cancellationToken).ConfigureAwait(false);
        NotifyFilePublished(publication, result);
        return result;
    }

    internal void NotifyFilePublished(PreparedDocumentPublication publication, PublicationResult result)
    {
        // Wait for the repository to release its transaction and guard before queuing the hint.
        if (result.Status != PublicationStatus.Accepted) return;
        var current = result.Current;
        NotifyFilePublished(publication, current.Package, current.ContentVersion, current.LatestRevisionNumber);
    }

    private void NotifyFilePublished(PreparedDocumentPublication publication, DocumentPackage committed,
        uint contentVersion, ulong revisionNumber)
    {
        // Metadata revisions keep the file version. Unchanged uploads only record a receipt.
        // On a lost acknowledgement, a concurrent copy of the same operation can own the
        // receipt. Only the attempt that prepared the committed file root should notify.
        if (FilePublished is not { } enqueue || publication.Revision is not { } prepared ||
            prepared.ContentVersion <= publication.Fence.PreparedContentVersion ||
            committed.ResourceId != publication.ResourceId || committed.LifecycleGeneration != publication.Fence.LifecycleGeneration ||
            prepared.Package.Root != committed.Root)
            return;

        enqueue(new(committed.ResourceId, committed.LifecycleGeneration, contentVersion, revisionNumber, Guid.NewGuid()));
    }

    internal bool SupportsOfficeCollaboration(DocumentHead head) =>
        OfficeCollaborationOptions?.AllowsOfficeCollaboration(head) == true;

    // Word OCS builds binary streams from XML and does not use compressed ZIP blob IDs.
    private bool CollectOfficeCollaborationIdsFor(string path) =>
        OfficeCollaborationOptions?.EnableOfficeCollaboration == true &&
        OfficeDocumentFormat.ForPath(path)?.Extension is ".xlsx" or ".pptx";

    internal async ValueTask<(OfficeCollaborationAdmission Admission, DocumentAccess Access)?> AuthorizeOfficeCollaborationAsync(Guid resourceId,
        long lifecycleGeneration, CellBridgeActor actor, CancellationToken cancellationToken,
        DocumentAccess requiredAccess = DocumentAccess.None, Func<DocumentHead, bool>? matchesTicket = null,
        CollaborationControl? selectedControl = null)
    {
        // Discovery probes both capabilities unless the host has already capped the actor at read.
        var requested = requiredAccess == DocumentAccess.None && actor.AccessLimit?.Access == DocumentAccess.Read
            ? DocumentAccess.Read : requiredAccess;
        var required = DocumentAccess.Read | requiredAccess;
        for (var attempt = 0; attempt < 4; attempt++)
        {
            var observed = selectedControl ??
                await ReadControlAsync().ConfigureAwait(false);
            selectedControl = null;
            if (!MatchesDocument(observed)) return null;

            var authorized = await AuthorizeActorAsync(actor, observed.Head, requested, cancellationToken,
                fresh: true).ConfigureAwait(false);

            // Stored grants and immutable policies are evaluated entirely from the
            // observed snapshot. Only an external authority can await a separate decision.
            var current = SupportsOfficeRealTimeSnapshots ? observed :
                await ReadControlAsync().ConfigureAwait(false);
            if (!MatchesDocument(current)) return null;
            if (!SameAuthorizationState(observed.Head, current.Head)) continue;
            var access = Access(authorized, current.Head);
            if ((access & required) != required) return null;

            var active = DocumentControlReducer.ActiveCoordination(current.Coordination, current.UtcNow);
            return (new(authorized, current with { Coordination = active }), access);
        }

        throw new OfficeRealTimeAdmissionBusyException();

        async ValueTask<CollaborationControl?> ReadControlAsync()
        {
            var read = await provider.Documents.ReadControlAsync(resourceId, cancellationToken).ConfigureAwait(false);
            return read is null ? null : new(read.Head, read.UtcNow, read.Coordination,
                read.Partitions.FirstOrDefault(p => p.Kind == 0)?.Knowledge);
        }

        bool MatchesDocument([NotNullWhen(true)] CollaborationControl? read) => read is { Head.IsDeleted: false } &&
            read.Head.ResourceId == resourceId && read.Head.LifecycleGeneration == lifecycleGeneration &&
            SupportsOfficeCollaboration(read.Head) && (matchesTicket is null || matchesTicket(read.Head));
    }
}
