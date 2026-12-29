namespace CellBridge.Storage.Abstractions;

/// <summary>Identifies a specific state of a collaboration room. A new room starts with a new epoch.</summary>
public readonly record struct CollaborationCursor(Guid Epoch, long Version);

/// <summary>Unpublished edits have no expiry. An idle room with no outstanding edits can expire.</summary>
public sealed record CollaborationState(CollaborationCursor Cursor, long LifecycleGeneration, uint ContentVersion,
    DateTime? ExpiresUtc)
{
    public bool Pending => !ExpiresUtc.HasValue;
}

/// <summary>One replaceable item. The header describes its optional binary pages.</summary>
/// <remarks>The writer owns these buffers until the asynchronous storage operation completes.</remarks>
public sealed record CollaborationRecord(string Key, ReadOnlyMemory<byte> Header, IReadOnlyList<ReadOnlyMemory<byte>> Pages);

/// <summary>A complete room or all changed records and removals since the requested cursor.</summary>
public sealed record CollaborationRead(CollaborationState? State, bool IsSnapshot,
    IReadOnlyList<CollaborationRecord> Records, IReadOnlyList<string> Removed)
{
    public static CollaborationRead Empty { get; } = new(null, true, [], []);
}

/// <summary>Apply a room change only at the given cursor. A null next state closes an empty room.</summary>
public sealed record CollaborationChange(CollaborationCursor? Expected, CollaborationState? Next,
    IReadOnlyList<CollaborationRecord> Records, IReadOnlyList<string> Removed)
{
    public const int RetainedVersions = 128;
    public const int MaxPageBytes = 64 * 1024;

    // The projector can verify that the latest edit undoes every unpublished
    // change. In that case the existing package is already the checkpoint.
    internal bool RestoresPublishedContent { get; init; }

    /// <summary>Validate the room against the head under the document guard before writing anything.</summary>
    public bool Matches(CollaborationState? current, DocumentHead head, uint nextContentVersion)
    {
        if (head.IsDeleted || current?.Cursor != Expected ||
            current is not null && (current.LifecycleGeneration != head.LifecycleGeneration ||
                                    current.ContentVersion != head.ContentVersion))
            return false;
        // A final writer may close the room in the same commit that publishes
        // its edits. A membership change alone must never discard pending edits.
        if (current is { Pending: true } && Next is not { Pending: true } &&
            nextContentVersion <= head.ContentVersion && !RestoresPublishedContent)
            return false;
        if (Next is null)
            return current is not null && Records.Count == 0 && Removed.Count == 0;
        if (Next.Cursor.Epoch == Guid.Empty || Next.LifecycleGeneration != head.LifecycleGeneration ||
            Next.ContentVersion != nextContentVersion || Next.ExpiresUtc is { Kind: not DateTimeKind.Utc } ||
            (current is null ? Next.Cursor.Version != 1 :
                Next.Cursor.Epoch != current.Cursor.Epoch || Next.Cursor.Version != checked(current.Cursor.Version + 1)))
            return false;

        var keys = new HashSet<string>(StringComparer.Ordinal);
        foreach (var record in Records)
        {
            ValidateKey(record.Key);
            if (record.Header.Length is < 1 or > MaxPageBytes ||
                record.Pages.Any(p => p.Length is < 1 or > MaxPageBytes))
                throw new InvalidDataException("Invalid collaboration record size.");
        }
        foreach (var key in Removed) ValidateKey(key);
        return true;

        void ValidateKey(string key)
        {
            if (key.Length is < 1 or > 80 || !key.All(c => char.IsAsciiLetterOrDigit(c) || c is ':' or '-') ||
                !keys.Add(key))
                throw new InvalidDataException("Invalid or duplicate collaboration record key.");
        }
    }
}

/// <summary>Room records share the repository's per-document publication guard.</summary>
/// <remarks>A package publication carrying a collaboration change must apply both in the same transaction.
/// Other package changes, renames and deletion must refuse to replace a head with pending edits.
/// A repository that does not implement this contract cannot host Office collaboration rooms.</remarks>
public interface ICollaborationRepository
{
    ValueTask<CollaborationRead> ReadCollaborationAsync(Guid resourceId, CollaborationCursor? after,
        CancellationToken cancellationToken = default);

    /// <summary>Reject the change if the selected document state or room cursor has changed.</summary>
    ValueTask<bool> TryApplyCollaborationAsync(Guid resourceId, long expectedStateVersion, CollaborationChange change,
        CancellationToken cancellationToken = default);

    /// <summary>Remove at most the requested number of expired rooms. Never remove pending changes.</summary>
    ValueTask<int> ExpireCollaborationAsync(DateTime utcNow, int limit, CancellationToken cancellationToken = default);
}
