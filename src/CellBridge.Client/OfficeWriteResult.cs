namespace CellBridge.Client;

public enum OfficeWriteStatus
{
    Success,
    Conflict,
    BaseRevisionUnavailable,
    RetryExhausted,
    /// <summary>The original upload may have succeeded. Check for a pending proposal before retrying.</summary>
    OutcomeUnknown,
    /// <summary>The server acknowledged the upload, but persistence could not be verified.</summary>
    AcknowledgedButUnverified,
    /// <summary>After acknowledgement, a full readback returned different content from the proposal.</summary>
    ContentMismatch,
}

/// <summary>Reports the write status and any conflicts. For an uncertain save, <c>Detail</c> explains the next step.</summary>
public sealed record OfficeWriteResult(OfficeWriteStatus Status, string Revision, IReadOnlyList<string> Conflicts,
    uint? AddedSlideId = null, string? Detail = null);
