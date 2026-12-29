using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

public sealed class CellBridgeOptions
{
    /// <summary>Enables Office RTC transport. Defaults to false with ordinary external authorization and true otherwise.</summary>
    /// <remarks>Requires stored grants or an immutable versioned policy, without an ordinary async provider or legacy access evaluator.</remarks>
    public bool EnableOfficeRealTime { get; set; } = true;

    /// <summary>Enables OCS over HTTPS for eligible Excel and PowerPoint files by default when the
    /// repository implements ICollaborationRepository. Word also requires EnableWordCollaboration.</summary>
    public bool EnableOfficeCollaboration { get; set; } = true;

    /// <summary>Enables Word OCS when Office collaboration is enabled. Defaults to false.</summary>
    public bool EnableWordCollaboration { get; set; }

    internal bool AllowsOfficeCollaboration(DocumentHead head) => EnableOfficeCollaboration &&
        head.Package.HostFileExtension is null && head.Package.ZipIndexSha256 is not null &&
        (OfficeDocumentFormat.ForPath(head.Path)?.Extension switch
        {
            ".xlsx" or ".pptx" => true,
            ".docx" => EnableWordCollaboration,
            _ => false,
        });

    /// <summary>Discover notebooks by their readable Open Notebook.onetoc2 and accept an initial
    /// section publication from the index owner when they also have document creation rights.</summary>
    public bool EnableOneNoteDiscovery { get; set; }

    /// <summary>Redis primary connection configuration required for RTC when registering multiple instances.</summary>
    public string? OfficeRealTimeRedisConnectionString { get; set; }

    /// <summary>Shared, application-specific RTC namespace. Use the same value on every host for this library.</summary>
    public string? OfficeRealTimeRedisNamespace { get; set; }

    /// <summary>Stable identity of the host's single document catalog. Configure the same GUID on every host and restart to enable Office GetVersions.</summary>
    public Guid? DocumentLibraryId { get; set; }

    internal OfficeDocumentLibrary? DocumentLibrary(string publicBase) => DocumentLibraryId is { } id
        ? new(id, publicBase.TrimEnd('/') + "/_cellbridge/history/settings") : null;
    /// <summary>Wire-hash configuration, independent of stored-content integrity.</summary>
    public CellBridge.FssHttpB.ProtocolHashingOptions Hashing { get; set; } = CellBridge.FssHttpB.ProtocolHashingOptions.Default;
    public long MaxRequestBytes { get; set; } = 128L * 1024 * 1024;
    /// <summary>Maximum active protocol POSTs and document GET, HEAD and PROPFIND requests per process, through response delivery.</summary>
    public int MaxConcurrentRequests { get; set; } = 8;
    /// <summary>Maximum admitted requests for one authenticated subject within this process.</summary>
    public int MaxConcurrentRequestsPerSubject { get; set; } = 2;
    /// <summary>Maximum requests waiting for global execution capacity.</summary>
    public int MaxQueuedRequests { get; set; } = 128;
    /// <summary>Maximum requests waiting for one subject's execution capacity.</summary>
    public int MaxQueuedRequestsPerSubject { get; set; } = 32;
    /// <summary>Absolute deadline covering request reading, download reconstruction and response delivery.</summary>
    public TimeSpan RequestTimeout { get; set; } = TimeSpan.FromMinutes(2);
    /// <summary>Fixed external HTTPS origin. Required for remote hosts unless AllowedHosts validates their authority.</summary>
    public string? PublicOrigin { get; set; }
    /// <summary>Conceals authenticated document-download permission denials with HTTP 404.
    /// Set false to return HTTP 403 and disclose that access was denied. Applies to current-document GET/HEAD only;
    /// missing documents remain 404, and authentication challenges and protocol errors are unchanged.</summary>
    public bool ConcealUnauthorizedDownloads { get; set; } = true;
    /// <summary>Total bytes retained by this process in its capture directory, including existing evidence.</summary>
    public long MaxCaptureBytes { get; set; } = 1024L * 1024 * 1024;
    public int MaxMtomParts { get; set; } = 128;
    public int MaxMtomHeaderBytes { get; set; } = 16 * 1024;
    /// <summary>Opt-in raw wire evidence. Null, empty or whitespace disables capture. Restrict directory access and manage retention.</summary>
    public string? CaptureDirectory
    {
        get;
        set => field = string.IsNullOrWhiteSpace(value) ? null : value;
    }

    /// <summary>Checks host limits and configuration before registering CellBridge services.</summary>
    public void Validate(bool multipleInstances = false)
    {
        ArgumentNullException.ThrowIfNull(Hashing);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRequestBytes);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(MaxRequestBytes, (long)Array.MaxLength);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxConcurrentRequests);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxConcurrentRequestsPerSubject);
        ArgumentOutOfRangeException.ThrowIfNegative(MaxQueuedRequests);
        ArgumentOutOfRangeException.ThrowIfNegative(MaxQueuedRequestsPerSubject);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxCaptureBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxMtomParts);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxMtomHeaderBytes);
        ArgumentOutOfRangeException.ThrowIfLessThanOrEqual(RequestTimeout, TimeSpan.Zero);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(RequestTimeout, TimeSpan.FromHours(1));
        ValidatePublicOrigin(PublicOrigin);
        if (DocumentLibraryId == Guid.Empty)
            throw new ArgumentException("Supply a stable, nonempty catalog GUID.", nameof(DocumentLibraryId));
        if (EnableOfficeRealTime && multipleInstances)
        {
            if (string.IsNullOrWhiteSpace(OfficeRealTimeRedisConnectionString))
                throw new ArgumentException("Multi-host Office RTC requires a Redis primary connection.", nameof(OfficeRealTimeRedisConnectionString));
            if (string.IsNullOrWhiteSpace(OfficeRealTimeRedisNamespace) || OfficeRealTimeRedisNamespace.Length > 256)
                throw new ArgumentException("Multi-host Office RTC requires an application/library namespace of at most 256 characters.", nameof(OfficeRealTimeRedisNamespace));
        }
    }

    internal static void ValidatePublicOrigin(string? value)
    {
        if (value is null) return;
        if (!Uri.TryCreate(value, UriKind.Absolute, out var uri) || uri.Scheme != "https" ||
            !uri.IsWellFormedOriginalString() || uri.UserInfo.Length != 0 || uri.Query.Length != 0 ||
            uri.Fragment.Length != 0 || uri.AbsolutePath != "/" ||
            value.AsSpan("https://".Length).TrimEnd('/').Contains('/'))
            throw new ArgumentException("Supply an HTTPS origin without a path or credentials.", nameof(PublicOrigin));
    }
}
