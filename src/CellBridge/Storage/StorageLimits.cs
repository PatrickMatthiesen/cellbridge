using CellBridge.FssHttpB;

namespace CellBridge.Storage.Abstractions;

/// <summary>Admission limits, not a claim about supported Office file sizes.</summary>
public sealed record StorageLimits
{
    public long MaxDocumentBytes { get; init; } = 128L * 1024 * 1024;
    public long MaxGraphBytes { get; init; } = 512L * 1024 * 1024;
    public int MaxGraphElements { get; init; } = 100_000;
    /// <summary>Logical reference slots across current and historical graphs, independent of membership sharing.</summary>
    public long MaxDecodedGraphMembershipBytes { get; init; } = 128L * 1024 * 1024;
    public long MaxDocumentStoredBytes { get; init; } = 1024L * 1024 * 1024;
    public long MaxObjectBytes { get; init; } = 512L * 1024 * 1024;
    public int MaxSaveReceipts { get; init; } = 10_000;
    public int MaxPendingExternalRevisions { get; init; } = 128;
    public long MaxPendingExternalBytes { get; init; } = 1024L * 1024 * 1024;
    public int MaxRetainedStateSnapshots { get; init; } = 64;
    public int MaxHistoryRevisions { get; init; } = 1_000;
    /// <summary>Newest application revisions to retain on publication. Save results and pending deliveries can retain older revisions.</summary>
    public int? RetainLatestRevisions { get; init; }
    public int MaxRestoreReceipts { get; init; } = 1_000;
    public int MaxWholeFileSaveReceipts { get; init; } = 10_000;
    public int MaxRetiredPathKeys { get; init; } = 128;

    // Every distinct ancestor needs a retained graph element. Server operations
    // use that admission bound, not the stand-alone parser's default depth cap.
    internal GenericGraphLimits GraphTraversalLimits() => new(MaxElements: MaxGraphElements,
        MaxPayloadBytes: MaxGraphBytes, MaxRevisionDepth: MaxGraphElements);

    /// <summary>Allows a mutation that preserves history to use the existing revision count when retention is enabled.</summary>
    public StorageLimits AllowExistingHistory(int currentRevisionCount) =>
        RetainLatestRevisions is not null && currentRevisionCount > MaxHistoryRevisions
            ? this with { MaxHistoryRevisions = currentRevisionCount }
            : this;

    public void Validate()
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDocumentBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxGraphBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxGraphElements);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDecodedGraphMembershipBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDocumentStoredBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxObjectBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxSaveReceipts);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRetainedStateSnapshots);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxPendingExternalRevisions);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxPendingExternalBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxHistoryRevisions);
        if (RetainLatestRevisions is { } retain)
        {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(retain, nameof(RetainLatestRevisions));
            ArgumentOutOfRangeException.ThrowIfGreaterThan(retain, MaxHistoryRevisions, nameof(RetainLatestRevisions));
        }
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRestoreReceipts);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxWholeFileSaveReceipts);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRetiredPathKeys);
    }

    public void CheckDocument(DocumentState state)
    {
        Check("decoded graph membership bytes", GetDecodedGraphMembershipBytes(state), MaxDecodedGraphMembershipBytes);
        Check("document bytes", state.Content.Length, MaxDocumentBytes);
        long graphBytes = 0;
        long elements = 0;
        foreach (var partition in state.Partitions)
            foreach (var element in partition.Elements)
            {
                graphBytes = checked(graphBytes + element.Payload.Length);
                elements++;
            }
        Check("graph bytes", graphBytes, MaxGraphBytes);
        Check("graph elements", elements, MaxGraphElements);
        Check("save receipts", state.Receipts.Length, MaxSaveReceipts);
        if (state.Publication is { } publication)
        {
            Check("pending external revisions", publication.Pending.Length, MaxPendingExternalRevisions);
            Check("pending external bytes", publication.Pending.Sum(r => r.Content.Length), MaxPendingExternalBytes);
        }
        Check("history revisions", state.Revisions.Length, MaxHistoryRevisions);
        foreach (var revision in state.Revisions)
            foreach (var partition in revision.Partitions)
                Check("graph elements", partition.Elements.Length, MaxGraphElements);
        Check("restore receipts", state.RestoreReceipts.Length, MaxRestoreReceipts);
        Check("whole-file save receipts", state.WholeFileSaveReceipts.Length, MaxWholeFileSaveReceipts);
        Check("retired path keys", state.RetiredPathKeys.Length, MaxRetiredPathKeys);
        long stored = DocumentStateJson.GetSerializedSize(state);
        foreach (var handle in StorageReferences.Handles(state).DistinctBy(h => h.Key))
            stored = checked(stored + handle.Length);
        Check("document stored bytes", stored, MaxDocumentStoredBytes);
    }

    public static long GetDecodedGraphMembershipBytes(DocumentState state)
    {
        long members = 0;
        foreach (var partition in state.Partitions) members = checked(members + partition.Elements.Length);
        foreach (var revision in state.Revisions)
            foreach (var partition in revision.Partitions) members = checked(members + partition.Elements.Length);
        return checked(members * IntPtr.Size);
    }

    public static void Check(string budget, long used, long limit)
    {
        if (used < 0 || used > limit) throw new StorageQuotaExceededException(budget, used, limit);
    }
}

public sealed class StorageQuotaExceededException(string budget, long used, long limit)
    : IOException($"The {budget} budget is exceeded: {used} bytes/items, limit {limit}.")
{
    public string Budget { get; } = budget;
    public long Used { get; } = used;
    public long Limit { get; } = limit;
}

public static class StorageReferences
{
    public static IEnumerable<ContentHandle> Handles(DocumentState state)
    {
        yield return state.Content;
        if (state.Publication is { } publication)
            foreach (var revision in publication.Pending) yield return revision.Content;
        foreach (var partition in state.Partitions) yield return partition.Content;
        foreach (var receipt in state.Receipts)
            if (receipt.Response is not null) yield return receipt.Response;
        foreach (var revision in state.Revisions)
        {
            yield return revision.Content;
            foreach (var partition in revision.Partitions) yield return partition.Content;
        }
        // Union backing intervals, rather than expanding every historical prefix.
        // All referenced descriptor variants still reach handle validation.
        foreach (var element in GraphElementCollection.UniqueElements(state.Partitions
            .Concat(state.Revisions.SelectMany(r => r.Partitions)).Select(p => p.Elements)))
            yield return element.Payload;
    }
}
