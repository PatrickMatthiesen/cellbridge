using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Trusted server-side position returned by a document change read. Protect it before sending it to a client.</summary>
public sealed record DocumentChangeCheckpoint(Guid ResourceId, string SubjectFingerprint, string? ScopeFingerprint,
    long LifecycleGeneration, ulong RevisionNumber, long AuthorityGeneration, string PathFingerprint, int RetiredPaths);

public enum DocumentChangeKind { Saved, Invalidated }

/// <summary>A committed revision, or a request to refresh document metadata and permissions.</summary>
public sealed record DocumentChange(DocumentChangeKind Kind, ulong? Revision, DateTime? CreatedUtc);

public sealed record DocumentChangePage(IReadOnlyList<DocumentChange> Changes, DocumentChangeCheckpoint? Checkpoint,
    bool HasMore, bool ResetRequired);

public sealed partial class CellBridgeDocumentService
{
    public const int DefaultDocumentChangeLimit = 50;
    public const int MaximumDocumentChangeLimit = 100;

    /// <summary>Reads committed document changes after a trusted checkpoint. A null checkpoint starts at the current head.</summary>
    /// <remarks>A reset requires a new baseline. A missing or unreadable document fails the same access checks on every call.</remarks>
    public async ValueTask<DocumentChangePage> ReadDocumentChangesAsync(Guid resourceId, CellBridgeActor actor,
        DocumentChangeCheckpoint? checkpoint = null, int limit = DefaultDocumentChangeLimit,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(actor);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(limit);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(limit, MaximumDocumentChangeLimit);
        var subjectFingerprint = ChangeFingerprint(Encoding.UTF8.GetBytes(actor.Identity.Subject));
        if (checkpoint is not null && (checkpoint.ResourceId != resourceId || checkpoint.SubjectFingerprint != subjectFingerprint ||
            checkpoint.LifecycleGeneration <= 0 || checkpoint.RevisionNumber == 0 || checkpoint.AuthorityGeneration < 0))
            throw new ArgumentException("Invalid document change checkpoint.", nameof(checkpoint));

        var observed = await CurrentAsync(resourceId, cancellationToken);
        var admitted = await AuthorizeActorAsync(actor, observed, DocumentAccess.Read, cancellationToken, fresh: true);
        Demand(admitted, observed, DocumentAccess.Read);

        DocumentRevisionPage? selected = null;
        var through = 0UL;
        if (checkpoint is not null && checkpoint.ScopeFingerprint == ChangeScopeFingerprint(observed) &&
            !RequiresChangeReset(checkpoint, observed) &&
            checkpoint.RevisionNumber < observed.LatestRevisionNumber)
        {
            // The repository sorts newest first. Seek just past the oldest unread window,
            // then reverse that bounded window. New saves cannot move this page's start.
            var count = (int)Math.Min((ulong)limit, observed.LatestRevisionNumber - checkpoint.RevisionNumber);
            through = checkpoint.RevisionNumber + (ulong)count;
            selected = await provider.Documents.ReadRevisionsAsync(resourceId, 0, count,
                through == ulong.MaxValue ? null : through + 1, cancellationToken) ?? throw MissingDocument();
            admitted = await AuthorizeActorAsync(actor, selected.Current, DocumentAccess.Read, cancellationToken, fresh: true);
        }

        // Stored grants and the checkpoint come from the same head. Only external
        // authorization or an intervening history read can require another lookup.
        var current = selected is null && UsesStoredGrants
            ? observed : await CurrentAsync(resourceId, cancellationToken);
        Demand(admitted, current, DocumentAccess.Read);
        cancellationToken.ThrowIfCancellationRequested();

        var next = new DocumentChangeCheckpoint(resourceId, subjectFingerprint, ChangeScopeFingerprint(current),
            current.LifecycleGeneration, current.LatestRevisionNumber, current.AuthorityGeneration,
            ChangeFingerprint(Encoding.UTF8.GetBytes(current.Path)), current.Counters.RetiredPaths);
        if (checkpoint is null) return new([], next, false, false);
        if (checkpoint.ScopeFingerprint != next.ScopeFingerprint)
            throw new ArgumentException("The document change checkpoint belongs to a different authorization scope.", nameof(checkpoint));
        if (RequiresChangeReset(checkpoint, current)) return new([], null, false, true);

        var invalidated = checkpoint.AuthorityGeneration != next.AuthorityGeneration ||
            checkpoint.PathFingerprint != next.PathFingerprint || checkpoint.RetiredPaths != next.RetiredPaths;
        List<DocumentChange> changes = [];
        if (invalidated) changes.Add(new(DocumentChangeKind.Invalidated, null, null));

        var position = checkpoint.RevisionNumber;
        if (selected is not null)
        {
            if (RequiresChangeReset(checkpoint, selected.Current) || through > current.LatestRevisionNumber ||
                !IsContiguousChangePage(selected, position, through))
                return new([], null, false, true);

            for (var index = selected.Revisions.Length - 1; index >= 0 && changes.Count < limit; index--)
            {
                var revision = selected.Revisions[index];
                position = revision.RevisionNumber;
                changes.Add(new(DocumentChangeKind.Saved, position, DateTime.SpecifyKind(revision.CreatedUtc, DateTimeKind.Utc)));
            }
        }

        return new(changes, next with { RevisionNumber = position }, position < current.LatestRevisionNumber, false);
    }

    private static string? ChangeScopeFingerprint(DocumentHead head) =>
        head.Security.AuthorizationPolicy is { } binding && (binding.TenantId is not null || binding.WorkspaceId is not null)
            ? ChangeFingerprint(JsonSerializer.SerializeToUtf8Bytes(new[] { binding.TenantId, binding.WorkspaceId }))
            : null;

    private static string ChangeFingerprint(byte[] value) => Convert.ToHexString(SHA256.HashData(value));

    private static bool RequiresChangeReset(DocumentChangeCheckpoint checkpoint, DocumentHead head) =>
        checkpoint.LifecycleGeneration != head.LifecycleGeneration || checkpoint.AuthorityGeneration > head.AuthorityGeneration ||
        checkpoint.RevisionNumber < head.PrunedThroughRevision || checkpoint.RevisionNumber > head.LatestRevisionNumber;

    private static bool IsContiguousChangePage(DocumentRevisionPage page, ulong after, ulong through)
    {
        if ((ulong)page.Revisions.Length != through - after) return false;
        foreach (var revision in page.Revisions)
        {
            ValidateRevision(page.Current, revision);
            if (revision.RevisionNumber != through--) return false;
        }
        return true;
    }
}
