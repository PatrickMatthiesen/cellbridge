using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Identifies unpublished Office edits. CanDiscard describes the observed leases only.</summary>
public sealed record PendingCollaboration(Guid ResourceId, long LifecycleGeneration, long StateVersion,
    uint ContentVersion, CollaborationCursor Cursor, DateTime? LastParticipantExpiresUtc, bool CanDiscard);

public sealed partial class CellBridgeDocumentService
{
    /// <summary>Inspect unpublished Office edits as the document owner with current write access.
    /// Returns null if the document has no pending room. Does not read the edited parts.</summary>
    public async ValueTask<PendingCollaboration?> GetPendingCollaborationAsync(Guid resourceId, CellBridgeActor actor,
        CancellationToken cancellationToken = default) =>
        (await ReadPendingForOwnerAsync(resourceId, actor, cancellationToken))?.Pending;

    /// <summary>Irreversibly discard only the selected unpublished edits, keeping the last published file.
    /// Returns false if the document or room changed, or a participant, editor or lock is still active.</summary>
    public async ValueTask<bool> TryDiscardPendingCollaborationAsync(PendingCollaboration expected, CellBridgeActor actor,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(expected);
        var current = await ReadPendingForOwnerAsync(expected.ResourceId, actor, cancellationToken);
        if (current is not { } selected || !selected.Pending.CanDiscard ||
            selected.Pending.LifecycleGeneration != expected.LifecycleGeneration ||
            selected.Pending.StateVersion != expected.StateVersion ||
            selected.Pending.ContentVersion != expected.ContentVersion || selected.Pending.Cursor != expected.Cursor)
            return false;

        // A new participant, renewed ticket or accepted edit changes the cursor. A new lock,
        // editor or permission changes the head version. Never retry against a different pair.
        var close = new CollaborationChange(expected.Cursor, null, [], []) { DiscardBy = selected.Owner };
        return await selected.Repository.TryApplyCollaborationAsync(expected.ResourceId, expected.StateVersion,
            close, cancellationToken);
    }

    private async ValueTask<(PendingCollaboration Pending, DocumentActorAdmission Owner, ICollaborationRepository Repository)?>
        ReadPendingForOwnerAsync(Guid resourceId, CellBridgeActor actor, CancellationToken ct)
    {
        ArgumentNullException.ThrowIfNull(actor);
        if (resourceId == Guid.Empty) throw new ArgumentException("A resource identifier is required.", nameof(resourceId));
        if (provider.Documents is not ICollaborationRepository rooms) return null;

        var control = await provider.Documents.ReadControlAsync(resourceId, ct);
        if (control is null || control.Head.IsDeleted) return null;
        var head = control.Head;
        var admitted = await AuthorizeActorAsync(actor, head, DocumentAccess.Write, ct, fresh: true);
        var owner = EnsureOwnerWriteAccess(admitted, head);
        var read = await rooms.ReadPendingCollaborationAsync(resourceId, ct);
        if (read is not { State.Pending: true } || read.State.LifecycleGeneration != head.LifecycleGeneration ||
            read.State.ContentVersion != head.ContentVersion) return null;
        // Reading the room is a separate storage operation, even with stored grants.
        var checkedHead = await RevalidateReadStateAsync(head, ct);
        if (checkedHead is null || checkedHead.StateVersion != head.StateVersion || !SameReadIdentity(head, checkedHead))
            return null;

        // Storage dates document leases. The OCS host dates participant tickets.
        // A clock ahead on either side cannot shorten the ticket lifetime.
        var canDiscard = !HasActiveEditorsOrLocks(control) &&
            (read.LastParticipantExpiresUtc is not { } expires ||
                expires <= control.UtcNow && expires <= _authorizationTime.GetUtcNow().UtcDateTime);
        return (new(resourceId, head.LifecycleGeneration, head.StateVersion, head.ContentVersion,
            read.State.Cursor, read.LastParticipantExpiresUtc, canDiscard), owner, rooms);
    }
}
