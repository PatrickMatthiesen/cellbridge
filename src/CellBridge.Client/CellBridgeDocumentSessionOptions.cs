using CellBridge.Storage.Abstractions;

namespace CellBridge.Client;

public enum CellBridgeDocumentSessionMode
{
    Reader,
    EagerWriter,
    LazyWriter,
}

public sealed class CellBridgeDocumentSessionOptions
{
    public CellBridgeDocumentSessionMode Mode { get; init; } = CellBridgeDocumentSessionMode.Reader;
    public bool EnableRealTime { get; init; } = true;
    /// <summary>Renews participation in the background. Disable when transport authorization is request-scoped.</summary>
    public bool AutomaticallyRenewParticipation { get; init; } = true;
    public int LeaseTimeoutSeconds { get; init; } = 3600;
    public TimeSpan LeaseRenewalInterval { get; init; } = TimeSpan.FromMinutes(5);
    public ulong QueryPageBytes { get; init; } = 4 * 1024 * 1024;
    public int MaxQueryPages { get; init; } = 256;
    public int MaxPackageBytes { get; init; } = 128 * 1024 * 1024;
    /// <summary>Maximum serialized size of the graphs retained by one session.</summary>
    public long MaxGraphBytes { get; init; } = 512L * 1024 * 1024;

    // The host serializes reuse and owns release. A one-shot session never resends an ambiguous proposal.
    internal (Guid ParticipantId, DocumentPackage ExpectedPackage)? HostManagedCommit { get; init; }
    internal bool JoinExcelCoauthoring { get; init; }
}

public sealed record CellBridgeDocumentSnapshot(string Revision, byte[] Package);

public enum CellBridgeCommitStatus
{
    Committed,
    Conflict,
    /// <summary>The original upload may have succeeded. Check <see cref="CellBridgeCommitResult.HasPendingCommit"/>.</summary>
    OutcomeUnknown,
    /// <summary>The server acknowledged the upload, but persistence could not be verified.</summary>
    AcknowledgedButUnverified,
    /// <summary>After acknowledgement, a full readback returned different content from the proposal.</summary>
    ContentMismatch,
}

public sealed record CellBridgeCommitResult(CellBridgeCommitStatus Status, string Revision)
{
    public bool Succeeded => Status == CellBridgeCommitStatus.Committed;
    /// <summary>The session retained the original proposal for an identical retry.</summary>
    public bool HasPendingCommit { get; init; }
    /// <summary>Further information about an indeterminate save, when available.</summary>
    public string? Detail { get; init; }

    internal string? OfficeDetail => HasPendingCommit
        ? Detail + " Use RetryPendingCommitAsync() to retry it. A new edit could duplicate the change."
        : Detail;
}

/// <summary>A binary reader failed while processing a QueryChanges response.</summary>
public sealed class CellBridgeQueryException : IOException
{
    internal CellBridgeQueryException(string context, Exception cause) : base($"{context} {cause.Message}", cause) =>
        Context = context;

    /// <summary>The query stage, partition, page and reader bounds, without payload or server text.</summary>
    public string Context { get; }
}

public sealed class CellBridgeProtocolException(string errorCode, string? detail = null)
    : InvalidOperationException(detail is null ? errorCode : $"{errorCode}: {detail}")
{
    public string ErrorCode { get; } = errorCode;
    internal bool IsSoapFault { get; init; }
}
