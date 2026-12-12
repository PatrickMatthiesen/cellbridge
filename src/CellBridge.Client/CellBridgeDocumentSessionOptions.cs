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
}

public sealed record CellBridgeDocumentSnapshot(string Revision, byte[] Package);

public enum CellBridgeCommitStatus
{
    Committed,
    Conflict,
    /// <summary>A replay conflicted after a lost response, or an acknowledged save could not be verified.</summary>
    OutcomeUnknown,
}

public sealed record CellBridgeCommitResult(CellBridgeCommitStatus Status, string Revision)
{
    public bool Succeeded => Status == CellBridgeCommitStatus.Committed;
    /// <summary>Further information about an indeterminate save, when available.</summary>
    public string? Detail { get; init; }
}

public sealed class CellBridgeProtocolException(string errorCode, string? detail = null)
    : InvalidOperationException(detail is null ? errorCode : $"{errorCode}: {detail}")
{
    public string ErrorCode { get; } = errorCode;
    internal bool IsSoapFault { get; init; }
}
