using System.Diagnostics.CodeAnalysis;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Holds the document's room gate for publication, or refuses a write over pending edits.</summary>
internal interface IOfficeCollaborationWriteFence
{
    ValueTask<IDisposable?> TryAcquireWriteAsync(DocumentHead head, CancellationToken cancellationToken);
    ValueTask<IDisposable> AcquirePolicyChangeAsync(Guid resourceId, CancellationToken cancellationToken);
}

internal sealed record OfficeCollaborationScope(Guid Resource, long Generation, uint ContentVersion,
    DocumentAuthorizationBinding? Policy, string Path, DateTimeOffset Expires)
{
    internal bool Permits(DocumentHead head, DateTimeOffset now) =>
        head.ResourceId == Resource && head.LifecycleGeneration == Generation && head.Path == Path &&
        head.Security.AuthorizationPolicy == Policy && now < Expires;
}

public sealed partial class CellBridgeDocumentService
{
    internal IOfficeCollaborationWriteFence? CollaborationWrites { get; set; }

    // Preparing the graph or streaming an upload can take much longer than publication. Only
    // serialize the commit with room transitions. An OCS checkpoint already holds the gate.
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
            return staging.PublishAsync(publication, cancellationToken);
        }
        if (CollaborationWrites is not { } fence || publication.Package is null || !SupportsOfficeCollaboration(head))
            return staging.PublishAsync(publication, cancellationToken);
        return PublishAsync(fence);

        async ValueTask<PublicationResult> PublishAsync(IOfficeCollaborationWriteFence writes)
        {
            using var lease = await writes.TryAcquireWriteAsync(head, cancellationToken);
            if (lease is null)
                return new(PublicationStatus.ProtocolError, head)
                {
                    ErrorCode = "CoherencyFailure",
                    ErrorMessage = "The workbook has pending collaboration edits.",
                };
            return await staging.PublishAsync(publication, cancellationToken);
        }
    }

    internal static bool SupportsOfficeCollaboration(DocumentHead head) =>
        head.Package.HostFileExtension is null && head.Package.ZipIndexSha256 is not null &&
        OfficeDocumentFormat.ForPath(head.Path)?.Extension is ".xlsx" or ".pptx";

    internal async ValueTask<OfficeRealTimeAdmission?> AuthorizeOfficeCollaborationAsync(Guid resourceId,
        long lifecycleGeneration, CellBridgeActor actor, CancellationToken cancellationToken,
        Func<DocumentHead, bool>? matchesTicket = null)
    {
        for (var attempt = 0; attempt < 4; attempt++)
        {
            var observed = await provider.Documents.ReadControlAsync(resourceId, cancellationToken).ConfigureAwait(false);
            if (!MatchesDocument(observed)) return null;

            var authorized = await AuthorizeActorAsync(actor, observed.Head, DocumentAccess.Write, cancellationToken,
                fresh: true).ConfigureAwait(false);

            // Stored grants and immutable policies are evaluated entirely from the
            // observed snapshot. Only an external authority can await a separate decision.
            var current = SupportsOfficeRealTimeSnapshots ? observed :
                await provider.Documents.ReadControlAsync(resourceId, cancellationToken).ConfigureAwait(false);
            if (!MatchesDocument(current)) return null;
            if (!SameAuthorizationState(observed.Head, current.Head)) continue;
            if (!Access(authorized, current.Head).HasFlag(DocumentAccess.Write)) return null;

            return new(authorized, DocumentControlReducer.ExpireForPublication(current).Current);
        }

        throw new OfficeRealTimeAdmissionBusyException();

        bool MatchesDocument([NotNullWhen(true)] DocumentControlRead? read) => read is { Head.IsDeleted: false } &&
            read.Head.ResourceId == resourceId && read.Head.LifecycleGeneration == lifecycleGeneration &&
            SupportsOfficeCollaboration(read.Head) && (matchesTicket is null || matchesTicket(read.Head));
    }
}
