using System.Diagnostics.CodeAnalysis;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

internal sealed record OfficeCollaborationAdmission(CellBridgeActor Actor, CollaborationControl Control);

internal sealed record OfficeCollaborationScope(Guid Resource, long Generation, uint ContentVersion,
    DocumentAuthorizationBinding? Policy, string Path, DateTimeOffset Expires, CollaborationChange Change,
    Func<ulong, ValueTask<bool>> PrepareResponseAsync)
{
    internal bool Permits(DocumentHead head, DateTimeOffset now) =>
        head.ResourceId == Resource && head.LifecycleGeneration == Generation && head.Path == Path &&
        head.Security.AuthorizationPolicy == Policy && now < Expires;
}

public sealed partial class CellBridgeDocumentService
{
    // The repository compares the room cursor under the same guard as the document head.
    private ValueTask<PublicationResult> PublishWithCollaborationFenceAsync(DocumentHead head, CellBridgeActor actor,
        DocumentStagingContent staging, PreparedDocumentPublication publication, CancellationToken cancellationToken)
    {
        if (actor.CollaborationScope is { } scope)
        {
            // Staging may outlive the ticket. Check the original room version here,
            // before publication, so receipt recovery can still read the new version.
            if (!scope.Permits(head, _authorizationTime.GetUtcNow()))
                return ValueTask.FromResult(new PublicationResult(PublicationStatus.ProtocolError, head)
                {
                    ErrorCode = "AccessDenied",
                });
            if (head.ContentVersion != scope.ContentVersion)
                return ValueTask.FromResult(new PublicationResult(PublicationStatus.ProtocolError, head)
                {
                    ErrorCode = "CoherencyFailure",
                    ErrorMessage = "The selected collaboration version changed.",
                });
            publication = publication with { Collaboration = scope.Change };
        }
        return staging.PublishAsync(publication, cancellationToken);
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
