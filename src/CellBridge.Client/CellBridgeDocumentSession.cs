using System.Globalization;
using System.Net;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Threading.Channels;
using System.Xml;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Client;

/// <summary>Maintains the protocol state for one open Office document.</summary>
public sealed partial class CellBridgeDocumentSession : IAsyncDisposable
{
    public const string ExcelSchemaLockId = "{29358EC1-E813-4793-8E70-ED0344E7B73C}";

    private const string EndpointProperty = "RealtimeTypingEndpointUrl";
    private const string TokenProperty = "DocumentAccessToken";
    private const string TokenTtlProperty = "DocumentAccessTokenTtl";
    private const string UserAgentClient = "CellBridge";
    private static readonly string UserAgentPlatform = OperatingSystem.IsWindows() ? "win" :
        OperatingSystem.IsMacOS() ? "mac" : OperatingSystem.IsLinux() ? "linux" : Environment.OSVersion.Platform.ToString();
    private static readonly Version UserAgentBuild = typeof(CellBridgeDocumentSession).Assembly.GetName().Version!;

    private readonly ICellBridgeClientTransport _transport;
    private readonly CellBridgeDocumentSessionOptions _options;
    private readonly SessionGate _gate = new();
    private readonly CancellationTokenSource _lifetime = new();
    private readonly Channel<string> _notifications = Channel.CreateBounded<string>(new BoundedChannelOptions(1)
    {
        FullMode = BoundedChannelFullMode.DropOldest,
    });
    private readonly object _closeGate = new();
    private Task? _close;
    private Task? _leaseRenewal;
    private Task? _realTimeWork;
    private ICellBridgeRealTimeChannel? _realTime;
    private CancellationTokenSource? _manualRealTimeCancellation;
    private Uri? _manualRealTimeEndpoint;
    private DateTimeOffset _nextManualRealTimeRenewal;
    private bool _readerMayExist;
    private bool _writerMayExist;
    private bool _joinedAsWriter;
    private bool _fileNeedsRefresh;
    private int _closing;
    private SessionState? _state;
    private PendingSave? _pending;

    private CellBridgeDocumentSession(ICellBridgeClientTransport transport, Uri documentUri,
        CellBridgeDocumentSessionOptions options)
    {
        _transport = transport;
        _options = options;
        DocumentUri = documentUri;
        ClientId = options.HostManagedCommit?.ParticipantId ?? Guid.NewGuid();
    }

    public Uri DocumentUri { get; private set; }
    public string? ResourceId { get; private set; }
    public Guid ClientId { get; }
    public string? UserLogin { get; private set; }
    public bool SupportsConditionalReview => _transport.SupportsConditionalReview;
    internal bool IsReader => _options.Mode == CellBridgeDocumentSessionMode.Reader;
    internal bool IsEagerWriter => _options.Mode == CellBridgeDocumentSessionMode.EagerWriter;

    public static Task<CellBridgeDocumentSession> OpenAsync(ICellBridgeClientTransport transport, Uri documentUri,
        CellBridgeDocumentSessionOptions? options = null, CancellationToken cancellationToken = default) =>
        OpenCoreAsync(transport, documentUri, options ?? new(), synchronize: true, cancellationToken);

    internal static async Task<CellBridgeDocumentSession> OpenCoreAsync(ICellBridgeClientTransport transport, Uri documentUri,
        CellBridgeDocumentSessionOptions options, bool synchronize, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(transport);
        ArgumentNullException.ThrowIfNull(documentUri);
        if (!documentUri.IsAbsoluteUri || documentUri.Scheme is not ("http" or "https"))
            throw new ArgumentException("An absolute HTTP(S) document URI is required.", nameof(documentUri));

        if (!synchronize && (options.HostManagedCommit is null || options.AutomaticallyRenewParticipation ||
            options.Mode != CellBridgeDocumentSessionMode.EagerWriter))
            throw new InvalidOperationException("Only a one-shot host commit can use an already selected package.");
        ValidateOptions(options);
        var session = new CellBridgeDocumentSession(transport, documentUri, options);
        try
        {
            await session.DiscoverAsync(cancellationToken);
            if (options.Mode == CellBridgeDocumentSessionMode.EagerWriter)
            {
                await session.JoinWriterAsync(cancellationToken);
            }
            else
            {
                session._readerMayExist = true;
                await session.SendEditorsAsync("JoinEditingSession", cancellationToken);
            }

            RealTimeConnectionTarget? realTimeTarget = null;
            if (options.EnableRealTime)
            {
                try { realTimeTarget = await session.GetRealTimeTargetAsync(cancellationToken); }
                catch (Exception error) when (IsAmbiguous(error) && !cancellationToken.IsCancellationRequested)
                {
                    // RTC discovery is optional. Continue with protocol sync.
                }
            }
            cancellationToken.ThrowIfCancellationRequested();
            if (synchronize) await session.SyncCoreAsync(cancellationToken);
            if (realTimeTarget is { } target)
            {
                try
                {
                    session._realTime = await transport.TryConnectRealTimeAsync(target, cancellationToken);
                }
                catch (Exception error) when (IsAmbiguous(error) && !cancellationToken.IsCancellationRequested)
                {
                    // RTC is optional. Protocol sync remains available after a connection failure.
                }
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (options.AutomaticallyRenewParticipation)
                session._leaseRenewal = session.RenewLeaseAsync();
            if (session._realTime is { } channel && realTimeTarget is { } connectedTarget)
            {
                if (options.AutomaticallyRenewParticipation)
                    session._realTimeWork = session.RunRealTimeAsync(channel, connectedTarget);
                else
                    session.StartManualRealTime(channel, connectedTarget);
            }
            else if (options.AutomaticallyRenewParticipation || !options.EnableRealTime)
            {
                session._notifications.Writer.TryComplete();
            }
            return session;
        }
        catch (Exception openError)
        {
            try { await session.DisposeAsync(); }
            catch (Exception closeError) { throw new AggregateException(openError, closeError); }
            throw;
        }
    }

    /// <summary>Returns the current revision without copying the Office package.</summary>
    public string Revision
    {
        get
        {
            ThrowIfClosing();
            return State.Revision;
        }
    }

    // Only typed sessions may borrow published bytes. They never mutate or expose the backing array.
    internal CellBridgeDocumentSnapshot BorrowSnapshot()
    {
        ThrowIfClosing();
        return Snapshot(State, detached: false);
    }

    /// <summary>Returns the current revision and a detached copy of its Office package.</summary>
    public CellBridgeDocumentSnapshot GetSnapshot()
    {
        ThrowIfClosing();
        return Snapshot(State, detached: true);
    }

    /// <summary>Returns the editor entries from the last synchronized editors-table partition.</summary>
    public IReadOnlyList<EditorsTableEditor> GetEditors()
    {
        ThrowIfClosing();
        if (State.Editors is not { } editors) return [];
        var stream = editors.ReadFile().Materialize(_options.MaxPackageBytes);
        return EditorsTableStreamParser.Parse(stream);
    }

    /// <summary>Queries the editors table without changing the workbook snapshot.</summary>
    public async Task<IReadOnlyList<EditorsTableEditor>> RefreshEditorsAsync(CancellationToken cancellationToken = default)
    {
        await _gate.WaitAsync(cancellationToken);
        try
        {
            ThrowIfClosing();
            var current = State;
            var editors = await QueryPartitionAsync(StoredDocument.EditorsTablePartitionId, null,
                _options.MaxGraphBytes - (current.File?.Size ?? 0) - (current.Metadata?.Size ?? 0), cancellationToken);
            Volatile.Write(ref _state, current with { Editors = editors });
            return GetEditors();
        }
        finally { _gate.Release(); }
    }

    /// <summary>Reads coalesced RTC notifications. Call SyncAsync to obtain the current graph.</summary>
    public IAsyncEnumerable<string> ReadNotificationsAsync(CancellationToken cancellationToken = default) =>
        _notifications.Reader.ReadAllAsync(cancellationToken);

    /// <summary>Refreshes participation with the caller's current transport authorization.</summary>
    public async Task RenewParticipationAsync(CancellationToken cancellationToken = default)
    {
        if (_options.AutomaticallyRenewParticipation)
            throw new InvalidOperationException("This session renews participation automatically.");

        await _gate.WaitAsync(cancellationToken);
        try
        {
            ThrowIfClosing();
            await RefreshLeaseAsync(cancellationToken);
            if (_options.EnableRealTime && _nextManualRealTimeRenewal <= DateTimeOffset.UtcNow)
                await RefreshManualRealTimeAsync(cancellationToken);
        }
        finally { _gate.Release(); }
    }

    /// <summary>Queries current partition graphs and publishes their state together.</summary>
    public Task<CellBridgeDocumentSnapshot> SyncAsync(CancellationToken cancellationToken = default) =>
        SyncAsync(explicitSync: true, detached: true, cancellationToken);

    /// <summary>Synchronizes all partitions and returns the published revision without copying the Office package.</summary>
    public async Task<string> SyncRevisionAsync(CancellationToken cancellationToken = default) =>
        (await SyncStateAsync(explicitSync: true, cancellationToken).ConfigureAwait(false)).Revision;

    private async Task<CellBridgeDocumentSnapshot> SyncAsync(bool explicitSync, bool detached, CancellationToken cancellationToken) =>
        Snapshot(await SyncStateAsync(explicitSync, cancellationToken).ConfigureAwait(false), detached);

    private async Task<SessionState> SyncStateAsync(bool explicitSync, CancellationToken cancellationToken)
    {
        await _gate.WaitAsync(cancellationToken);
        try
        {
            ThrowIfClosing();
            if (_pending is not null)
                throw new InvalidOperationException("Retry the unresolved save with its original revision and package before syncing.");
            if (!explicitSync && _fileNeedsRefresh)
                throw new InvalidOperationException("Call SyncAsync and inspect the document before editing after an unverified save.");
            return await SyncCoreAsync(cancellationToken);
        }
        finally { _gate.Release(); }
    }

    /// <summary>Attempts to commit one package against the supplied revision.</summary>
    /// <remarks>If <see cref="CellBridgeCommitResult.HasPendingCommit"/> is true, retry on this session with
    /// the original revision and package. For other failures except <see cref="CellBridgeCommitStatus.Conflict"/>, read
    /// <see cref="CellBridgeCommitResult.Detail"/> and sync and inspect the document before resubmitting.
    /// A verified Word save can have a normalized ZIP writer version. Use <see cref="GetSnapshot"/> for
    /// the accepted bytes.</remarks>
    public async Task<CellBridgeCommitResult> TryCommitAsync(string expectedRevision, ReadOnlyMemory<byte> package,
        CancellationToken cancellationToken = default)
    {
        var (result, _) = await TryCommitAsync(expectedRevision, package, _options.HostManagedCommit.HasValue, cancellationToken);
        return result.HasPendingCommit
            ? result with { Detail = result.Detail + " Retry on this session with the original revision and package. " +
                "Submitting a new edit could duplicate the change." }
            : result;
    }

    private async Task<(CellBridgeCommitResult Result, OfficePackageRevision? Committed)> TryCommitAsync(
        string expectedRevision, ReadOnlyMemory<byte> package,
        bool takeOwnership, CancellationToken cancellationToken)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(expectedRevision);
        if (package.Length > _options.MaxPackageBytes)
            throw new ArgumentException("The package exceeds the configured size limit.", nameof(package));

        await _gate.WaitAsync(cancellationToken);
        try
        {
            ThrowIfClosing();
            if (_options.Mode == CellBridgeDocumentSessionMode.Reader)
                throw new InvalidOperationException("A reader session cannot commit changes.");
            if (_transport is IHostOfficePackageTransport)
                throw new InvalidOperationException("An in-process Office package session requires a host delta.");
            if (_fileNeedsRefresh)
                throw new InvalidOperationException("Sync and inspect the document before attempting another save.");

            var current = State;
            if (_pending is { } existing && (existing.Revision != expectedRevision ||
                existing.Package is null || !package.Span.SequenceEqual(existing.Package)))
                throw new InvalidOperationException("A save is unresolved. Retry it with its original revision and package.");
            // Check the host's immutable package under the gate, without making a public snapshot.
            if (expectedRevision != current.Revision ||
                (_options.HostManagedCommit is { ExpectedPackage: var expected } &&
                    !current.MatchesPackage(expected)))
                return (new(CellBridgeCommitStatus.Conflict, current.Revision), null);

            var pending = _pending;
            if (pending is null)
            {
                // Public callers and slices need a detached copy for retries and the new session state.
                var bytes = takeOwnership &&
                    MemoryMarshal.TryGetArray(package, out var segment) && segment.Array is { } owned &&
                    owned.Length == package.Length ? owned : package.ToArray();
                var (binary, packageDigest) = current.File!.CreateSave(current.FileCell!, bytes,
                    _options.MaxGraphBytes - current.AuxiliaryGraphBytes);
                _lastSubmittedPackageDigest = packageDigest;
                var upload = CreateCellRequest(Guid.Empty, binary);
                if (!_joinedAsWriter)
                    await JoinWriterAsync(cancellationToken);

                // A host-managed save holds a shared schema lease without joining coauthoring.
                bool coauthoring = false;
                if (!_options.HostManagedCommit.HasValue)
                {
                    // Keep the observed status in this proposal for retries.
                    var status = await SendCoauthAsync("GetCoauthoringStatus", cancellationToken);
                    coauthoring = status.SubResponseDataAttributes.GetValueOrDefault("CoauthStatus") == "Coauthoring";
                }
                upload.SubRequestDataAttributes["CoauthVersioning"] = coauthoring ? "true" : "false";
                var request = CreateRequest(upload);
                request.ExpectedPackage = _options.HostManagedCommit?.ExpectedPackage;
                _pending = pending = new(expectedRevision, bytes, binary, request);
            }
            var result = await ExecuteSaveAsync(current, pending, cancellationToken);
            if (result.Succeeded && !_options.HostManagedCommit.HasValue)
                await NotifySavedAsync(CancellationToken.None);
            // Capture the verified bytes under the gate, before another sync can replace them.
            return (result, result.Succeeded ? OfficeRevision(State) : null);
        }
        finally { _gate.Release(); }
    }

    // A one-shot editor already opened the immutable package through the host's authorized
    // reader. The normal PutChanges path fences that exact version. BrowserCoauthor verifies
    // the accepted receipt and digest, so no client graph download or retry is needed.
    internal async Task<CellBridgeCommitResult> CommitHostDeltaAsync(CompositePackageStream edit,
        IDocumentRepository repository, CancellationToken cancellationToken)
    {
        ThrowIfClosing();
        if (_options.HostManagedCommit is not { ExpectedPackage: var expected } || !_joinedAsWriter ||
            _state is not null || _lastSubmittedPackageDigest is not null || edit.ParentPackage != expected ||
            edit.Length > _options.MaxPackageBytes || edit.ParentChunkMap.PackageDigest != expected.PackageDigest)
            throw new InvalidOperationException("The selected document does not match the host edit.");

        var index = IndexedDocumentGraph.Restore(expected.Root.StorageIndex);
        var prepared = await PrepareDeltaAsync(edit, expected, repository, _options.MaxGraphBytes, cancellationToken);
        if (prepared is not { } delta)
            return new(CellBridgeCommitStatus.Conflict, index.ToString());
        var (binary, digest) = delta;
        _lastSubmittedPackageDigest = digest;
        var upload = CreateCellRequest(Guid.Empty, binary);
        upload.SubRequestDataAttributes["CoauthVersioning"] = "false";
        var request = CreateRequest(upload);
        request.ExpectedPackage = expected;
        var outer = await SendSingleAsync(request, cancellationToken);
        if (outer.FailedCoalesceHResult is { } hresult)
            return UnverifiedSave(CellBridgeCommitStatus.AcknowledgedButUnverified, index.ToString(),
                $"The server acknowledged the upload, but the receipt {DescribeCoalesceFailure(hresult)}");
        var (_, operation) = ReadCell(outer, RequestTypes.PutChanges);
        if (operation is { Status: true, Error: { Type: ErrorType.Cell, ErrorCode: (ulong)CellErrorCode.CoherencyFailure } })
            return new(CellBridgeCommitStatus.Conflict, index.ToString());
        CheckCellError(operation.Status, operation.Error);
        var saved = (operation.Data as PutChangesSubResponseData)?.PutChangesResponse?.AppliedStorageIndexID;
        if (saved is null || saved.IsNull)
            throw new InvalidDataException("Save omitted its applied storage index identifier.");
        return new(CellBridgeCommitStatus.Committed, saved.ToString());
    }

    internal bool HasPendingCommit(string revision, byte[] package) =>
        Volatile.Read(ref _pending) is { Package: not null } pending && pending.Revision == revision &&
        package.AsSpan().SequenceEqual(pending.Package);

    internal bool CanRetryConditionalReview => !IsReader && Volatile.Read(ref _pending) is { HadAmbiguousResponse: true } &&
        (SupportsConditionalReview || _transport is HttpCellBridgeTransport { CanRetryConditionalReview: true });

    internal bool CanRetryConditionalCommit => CanRetryConditionalReview &&
        Guid.TryParse(ResourceId, out var resource) && resource != Guid.Empty;

    public ValueTask DisposeAsync()
    {
        lock (_closeGate)
        {
            Volatile.Write(ref _closing, 1);
            return new(_close ??= CloseAsync());
        }
    }

    private async Task<CellBridgeCommitResult> ExecuteSaveAsync(SessionState current, PendingSave pending,
        CancellationToken cancellationToken)
    {
        FssHttpSubResponse outer;
        FsshttpbResponse response;
        PutChangesSubResponseData save;
        for (int attempt = 0; ; attempt++)
        {
            pending.WasDispatched = false;
            try
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!_joinedAsWriter)
                    await JoinWriterAsync(cancellationToken);
                outer = await SendSingleAsync(pending.Request, cancellationToken, pending);
                if (outer.FailedCoalesceHResult is { } hresult)
                {
                    _pending = null;
                    _fileNeedsRefresh = true;
                    return UnverifiedSave(CellBridgeCommitStatus.AcknowledgedButUnverified, current.Revision,
                        $"The server acknowledged the upload, but the receipt {DescribeCoalesceFailure(hresult)}");
                }

                (response, var operation) = ReadCell(outer, RequestTypes.PutChanges);
                if (operation is { Status: true, Error: { Type: ErrorType.Cell, ErrorCode: (ulong)CellErrorCode.CoherencyFailure } })
                {
                    // A newer save can supersede an accepted receipt before we receive its response.
                    _pending = null;
                    _fileNeedsRefresh = pending.HadAmbiguousResponse;
                    return pending.HadAmbiguousResponse
                        ? UnverifiedSave(CellBridgeCommitStatus.OutcomeUnknown, current.Revision,
                            "The retry conflicted with the current revision. The original upload may have been applied.")
                        : new(CellBridgeCommitStatus.Conflict, current.Revision);
                }

                CheckCellError(operation.Status, operation.Error);
                save = operation.Data as PutChangesSubResponseData ??
                    throw new InvalidDataException("Save response did not include PutChanges data.");
                break;
            }
            catch (Exception error) when (!pending.WasDispatched)
            {
                // A failed preflight says nothing about an earlier upload. Never retry
                // the token callback automatically or discard that earlier proposal.
                if (!pending.HadAmbiguousResponse)
                    _pending = null;
                else if (error is not (OperationCanceledException or OutOfMemoryException))
                    return UnknownSaveOutcome(current.Revision, error);
                throw;
            }
            catch (HttpRequestException error) when (error.StatusCode is HttpStatusCode.RequestEntityTooLarge
                or HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden)
            {
                // CellStorage checks authorization and body size before executing subrequests.
                // A rejection on retry cannot tell us whether the original upload committed.
                if (pending.HadAmbiguousResponse)
                    return UnknownSaveOutcome(current.Revision, error);
                _pending = null;
                throw;
            }
            catch (CellBridgeProtocolException error) when (!IsAmbiguous(error) && !error.IsSoapFault)
            {
                if (error.ErrorCode == "InvalidCoauthSession")
                    _joinedAsWriter = false;
                if (pending.HadAmbiguousResponse)
                    return UnknownSaveOutcome(current.Revision, error);
                _pending = null;
                throw;
            }
            catch (Exception error)
            {
                // A failure without a definitive rejection can follow a committed save.
                pending.HadAmbiguousResponse = true;
                if (error is OutOfMemoryException ||
                    error is OperationCanceledException && cancellationToken.IsCancellationRequested)
                    throw;
                if (attempt != 0 || _options.HostManagedCommit.HasValue || cancellationToken.IsCancellationRequested)
                    return UnknownSaveOutcome(current.Revision, error);
                // Resubmit the original request object, including its proposal ID and binary payload.
            }
        }

        // PutChanges acknowledged the proposal. Verification can query the file, but must never replay it.
        _pending = null;
        _fileNeedsRefresh = true;

        return pending.HostEdit is { } edit
            ? await VerifyHostSaveAsync(current, pending, edit, save, cancellationToken)
            : await VerifyAcknowledgedSaveAsync(current, pending, response, save, outer.MayContainHotboxData, cancellationToken);
    }

    private async Task<CellBridgeCommitResult> VerifyAcknowledgedSaveAsync(SessionState current, PendingSave pending,
        FsshttpbResponse response, PutChangesSubResponseData save, bool receiptMayContainHotboxData,
        CancellationToken cancellationToken)
    {
        long maxGraphBytes = _options.MaxGraphBytes - current.AuxiliaryGraphBytes;
        SessionState? next = null;
        if (!receiptMayContainHotboxData)
        {
            try
            {
                var file = current.File!.ApplySave(pending.Binary, response, save, maxGraphBytes);
                next = VerifySavedFile(current, file, pending.Package!, fullQuery: false);
            }
            catch (Exception error) when (error is InvalidDataException or IOException or ArgumentException or OverflowException)
            {
                // The receipt could not reconstruct the proposed file. Verify against a full query.
            }
        }
        if (next is null)
        {
            try
            {
                // Query without retained elements or knowledge so the server supplies its own serials and mappings.
                var file = await QueryPartitionAsync(Guid.Empty, null, maxGraphBytes, cancellationToken,
                    receiptMayContainHotboxData ? QueryPurpose.VerifyCachedSave : QueryPurpose.VerifySave);
                next = VerifySavedFile(current, file, pending.Package!, fullQuery: true);
            }
            catch (Exception refreshError) when (IsAmbiguous(refreshError) ||
                refreshError is CellBridgeProtocolException or ArgumentException or OverflowException)
            {
                var receipt = receiptMayContainHotboxData
                    ? "The server acknowledged the upload without confirming persistence."
                    : "The server acknowledged the upload with an incomplete or inconsistent receipt.";
                var status = refreshError is ContentMismatchException
                    ? CellBridgeCommitStatus.ContentMismatch
                    : CellBridgeCommitStatus.AcknowledgedButUnverified;
                return UnverifiedSave(status, current.Revision,
                    $"{receipt} Full readback could not verify the save. {DescribeSaveFailure(refreshError)}");
            }
        }

        Volatile.Write(ref _state, next);
        _fileNeedsRefresh = false;
        return new(CellBridgeCommitStatus.Committed, next.Revision);
    }

    private SessionState VerifySavedFile(SessionState current, DocumentSessionGraph file, byte[] expectedPackage,
        bool fullQuery)
    {
        var (cell, package) = ReadFileSnapshot(file, current, expectedPackage, fullQuery);
        return current with { File = file, FileCell = cell, Package = package, PackageDigest = null };
    }

    internal async Task NotifySavedAsync(CancellationToken cancellationToken)
    {
        if (_realTime is not { } channel) return;
        try
        {
            using var deadline = CancellationTokenSource.CreateLinkedTokenSource(_lifetime.Token, cancellationToken);
            deadline.CancelAfter(TimeSpan.FromSeconds(2));
            await channel.SendUpdateNotificationAsync(14, """{"etts":["PersistedContentUpdate"],"osn":"Win32","cr":"CC"}""",
                deadline.Token);
        }
        catch (Exception error) when (error is not OutOfMemoryException)
        {
            // The save is committed even if the peer hint could not be delivered.
        }
    }

    private async Task DiscoverAsync(CancellationToken cancellationToken)
    {
        var request = CreateRequest(new FssHttpSubRequest { Type = SubRequestType.WhoAmI });
        request.Requests[0].UseResourceId = true;
        var response = await SendAsync(request, cancellationToken);
        var identity = FindResponse(response, request.Requests[0].SubRequests[0]);
        if (!HttpCellBridgeTransport.TryParseProtocolUri(DocumentUri, response.Url, response.UrlIsEncoded, out var canonicalUri) ||
            canonicalUri.Scheme is not ("http" or "https"))
            throw new InvalidDataException("Document discovery did not return a valid canonical URL.");

        ResourceId = string.IsNullOrWhiteSpace(response.ResourceId) ? null : response.ResourceId;
        DocumentUri = canonicalUri;
        UserLogin = identity.SubResponseDataAttributes.GetValueOrDefault("UserLogin");
    }

    private async Task JoinWriterAsync(CancellationToken cancellationToken)
    {
        bool mayHaveWriter = _writerMayExist;
        _writerMayExist = true;
        try
        {
            if (_options.HostManagedCommit.HasValue)
            {
                var request = new FssHttpSubRequest
                {
                    Type = SubRequestType.SchemaLock,
                    SubRequestDataAttributes =
                    {
                        ["SchemaLockRequestType"] = "GetLock",
                        ["ClientID"] = ClientId.ToString("B"),
                        ["SchemaLockID"] = ExcelSchemaLockId,
                        ["Timeout"] = _options.LeaseTimeoutSeconds.ToString(CultureInfo.InvariantCulture),
                    },
                };
                await SendSingleAsync(CreateRequest(request), cancellationToken);
            }
            else
            {
                await SendCoauthAsync("JoinCoauthoring", cancellationToken);
            }
            _joinedAsWriter = true;
        }
        catch (CellBridgeProtocolException error) when (!error.IsSoapFault && !IsAmbiguous(error))
        {
            _writerMayExist = mayHaveWriter;
            throw;
        }
    }

    private Task<FssHttpSubResponse> SendCoauthAsync(string operation, CancellationToken cancellationToken)
    {
        var request = new FssHttpSubRequest
        {
            Type = SubRequestType.Coauth,
            SubRequestDataAttributes =
            {
                ["CoauthRequestType"] = operation,
                ["ClientID"] = ClientId.ToString("B"),
                ["SchemaLockID"] = ExcelSchemaLockId,
            },
        };
        if (operation is "JoinCoauthoring" or "RefreshCoauthoring")
            request.SubRequestDataAttributes["Timeout"] = _options.LeaseTimeoutSeconds.ToString(CultureInfo.InvariantCulture);
        return SendSingleAsync(CreateRequest(request), cancellationToken);
    }

    private Task<FssHttpSubResponse> SendEditorsAsync(string operation, CancellationToken cancellationToken)
    {
        var request = new FssHttpSubRequest
        {
            Type = SubRequestType.EditorsTable,
            SubRequestDataAttributes =
            {
                ["EditorsTableRequestType"] = operation,
                ["ClientID"] = ClientId.ToString("B"),
            },
        };
        if (operation != "LeaveEditingSession")
        {
            request.SubRequestDataAttributes["Timeout"] = _options.LeaseTimeoutSeconds.ToString(CultureInfo.InvariantCulture);
            request.SubRequestDataAttributes["AsEditor"] = "false";
        }
        return SendSingleAsync(CreateRequest(request), cancellationToken);
    }

    private async Task<RealTimeConnectionTarget?> GetRealTimeTargetAsync(CancellationToken cancellationToken)
    {
        string[] keys = [EndpointProperty, TokenProperty, TokenTtlProperty];
        XNamespace protocol = CellStorageRequest.Namespace;
        var request = new FssHttpSubRequest
        {
            Type = SubRequestType.Properties,
            SubRequestDataAttributes = { ["Properties"] = "PropertyGet" },
            SubRequestDataXml = new XElement(protocol + "SubRequestData", new XElement(protocol + "PropertyIds",
                keys.Select(key => new XElement(protocol + "PropertyId", new XAttribute("id", key))))).ToString(SaveOptions.DisableFormatting),
        };
        FssHttpSubResponse response;
        try { response = await SendSingleAsync(CreateRequest(request), cancellationToken); }
        catch (CellBridgeProtocolException error) when (error.ErrorCode == "RequestNotSupported") { return null; }

        if (response.SubResponseDataXml is not { } xml)
            return null;
        var properties = new Dictionary<string, string?>(StringComparer.Ordinal);
        foreach (var element in XElement.Parse(xml).Elements())
        {
            if (element.Name.LocalName == "PropertyValue" && (string?)element.Attribute("id") is { } id &&
                keys.Contains(id, StringComparer.Ordinal) && !properties.TryAdd(id, (string?)element.Attribute("value")))
                throw new InvalidDataException($"The RTC properties response duplicated '{id}'.");
        }
        if (!properties.TryGetValue(EndpointProperty, out var address) ||
            !Uri.TryCreate(address, UriKind.Absolute, out var endpoint) ||
            endpoint.Scheme is not ("http" or "https" or "ws" or "wss") ||
            !properties.TryGetValue(TokenProperty, out var token) || string.IsNullOrWhiteSpace(token))
            return null;

        DateTimeOffset? expires = null;
        if (long.TryParse(properties.GetValueOrDefault(TokenTtlProperty), NumberStyles.None,
            CultureInfo.InvariantCulture, out var milliseconds) && milliseconds is > 0 and <= 253402300799999)
            expires = DateTimeOffset.FromUnixTimeMilliseconds(milliseconds);
        return new(endpoint, token, expires, ClientId.ToString("B"));
    }

    private async Task<SessionState> SyncCoreAsync(CancellationToken cancellationToken)
    {
        var current = Volatile.Read(ref _state);
        if (_transport is IHostOfficePackageTransport host)
            return await SyncHostPackageAsync(host, current, cancellationToken);

        long maxFileGraphBytes = _options.MaxGraphBytes - (current?.AuxiliaryGraphBytes ?? 0);
        var knownFile = _fileNeedsRefresh ? null : current?.File;
        var (file, fileGraph) = _options.HostManagedCommit.HasValue
            ? await QueryHostFileForSyncAsync(knownFile, maxFileGraphBytes, cancellationToken)
            : (await QueryPartitionAsync(Guid.Empty, knownFile, maxFileGraphBytes, cancellationToken), null);
        SessionState next;
        if (current is null && _options.HostManagedCommit is { ExpectedPackage.Root: var root })
        {
            // Undo can open just the historical target. Verify that the current
            // protocol manifests select the recorded root before hashing its bytes.
            var graph = fileGraph ?? file.ReadFile();
            var cell = graph.FileCell;
            if (IndexedDocumentGraph.Capture(graph.StorageIndex) != root.StorageIndex ||
                IndexedDocumentGraph.Capture(cell) != root.Cell ||
                graph.Revision is not { } revision || IndexedDocumentGraph.Capture(revision) != root.Revision ||
                graph.RootObject is not { } item || IndexedDocumentGraph.Capture(item) != root.RootObject)
                throw new InvalidDataException("The selected graph does not match the current package root.");
            next = new(file, null, null, cell, null)
            {
                PackageDigest = graph.GetPackageDigest(_options.MaxPackageBytes),
            };
        }
        else
        {
            var metadata = await QueryPartitionAsync(StoredDocument.MetadataPartitionId, current?.Metadata,
                _options.MaxGraphBytes - file.Size - (current?.Editors?.Size ?? 0), cancellationToken);
            // Editor graphs are generated per membership snapshot. Start with empty
            // knowledge so new snapshots can replace old ones without retaining history.
            var editors = await QueryPartitionAsync(StoredDocument.EditorsTablePartitionId, null,
                _options.MaxGraphBytes - file.Size - metadata.Size, cancellationToken);
            if (current?.File is { } previous && ReferenceEquals(previous.Index, file.Index))
            {
                next = current with { File = file, Metadata = metadata, Editors = editors };
            }
            else
            {
                var (cell, package) = ReadFileSnapshot(file, current, graph: fileGraph);
                next = new(file, metadata, editors, cell, package);
            }
        }
        Volatile.Write(ref _state, next);
        _fileNeedsRefresh = false;
        return next;
    }

    private async Task<(DocumentSessionGraph File, PartitionGraphSnapshot? Graph)> QueryHostFileForSyncAsync(
        DocumentSessionGraph? current, long maxGraphBytes, CancellationToken cancellationToken)
    {
        var scoped = await QueryPartitionAsync(Guid.Empty, current, maxGraphBytes, cancellationToken);
        var graph = scoped.ReadFile();
        if (graph.IsSelfContainedFileGraph())
            return (scoped, graph);

        // Generic resolution validates every mapping in the full index.
        return (await QueryPartitionAsync(Guid.Empty, null, maxGraphBytes, cancellationToken, scopeHostFile: false), null);
    }

    private (CellId Cell, byte[] Package) ReadFileSnapshot(DocumentSessionGraph file, SessionState? current,
        byte[]? expectedPackage = null, bool fullQuery = false, PartitionGraphSnapshot? graph = null)
    {
        // Graphs resolve manifests here and parse object groups lazily during materialization.
        // The last page identifies query completion, not the origin of each retained element.
        try
        {
            graph ??= file.ReadFile();
            bool sameIndex = current?.File?.Index.DataElementExtendedGuid.Equals(file.Index.DataElementExtendedGuid) == true;
            if (expectedPackage is not null && !graph.ContentEquals(expectedPackage, _options.MaxPackageBytes, out var actual))
            {
                if (actual.FirstDifference is not { } offset)
                    throw new ContentMismatchException($"The server returned {actual.Length} bytes for a {expectedPackage.Length}-byte proposal.");
                // Receipts reuse proposal elements. Only a fresh server graph can establish
                // a rewrite, and host-managed commits require the exact package digest.
                if (!fullQuery || sameIndex || _options.HostManagedCommit.HasValue ||
                    RawOfficeZip.TryNormalizeWordWriterVersion(expectedPackage, offset) is not { } candidate ||
                    !graph.ContentEquals(candidate, _options.MaxPackageBytes))
                    throw new ContentMismatchException($"The returned and proposed packages first differ at byte offset {offset}.");
                expectedPackage = candidate;
            }
            var package = expectedPackage ?? graph.Materialize(_options.MaxPackageBytes);
            if (sameIndex && !(current!.Package is { } previous
                    ? package.AsSpan().SequenceEqual(previous)
                    : current.File!.ReadFile().ContentEquals(package, _options.MaxPackageBytes)))
            {
                const string reusedIndex = "The file graph returned different package bytes under the same storage index.";
                if (fullQuery)
                    throw new SaveVerificationException(reusedIndex);
                throw new InvalidDataException(reusedIndex);
            }
            return (graph.FileCell, package);
        }
        catch (Exception error) when (file.CompletedPage is { } page &&
            StreamObjectHeaderStart.GetReadFailure(error) is { } failure)
        {
            throw page.WrapReadFailure("partition graph resolution after the final response", failure, error);
        }
    }

    private enum QueryPurpose { Sync, VerifySave, VerifyCachedSave }

    private async Task<DocumentSessionGraph> QueryPartitionAsync(Guid partition, DocumentSessionGraph? current,
        long maxGraphBytes, CancellationToken cancellationToken, QueryPurpose purpose = QueryPurpose.Sync,
        bool scopeHostFile = true)
    {
        var pages = new DocumentSessionGraph.QueryPages(current, maxGraphBytes);
        var knowledge = current?.Knowledge;
        // A one-shot browser save already knows its file cell. Query its complete
        // dependency graph without loading payloads from unrelated revisions.
        var hostPackage = partition == Guid.Empty ? _options.HostManagedCommit?.ExpectedPackage : null;
        var cell = scopeHostFile && hostPackage is not null ? IndexedDocumentGraph.Restore(hostPackage.Root.Cell) : null;
        string partitionKind = partition == Guid.Empty ? "file" :
            partition == StoredDocument.MetadataPartitionId ? "metadata" :
            partition == StoredDocument.EditorsTablePartitionId ? "editors table" : "other";
        for (int page = 0; page < _options.MaxQueryPages; page++)
        {
            var binary = new FsshttpbCellRequest
            {
                SubRequests =
                {
                    new(RequestTypes.QueryChanges)
                    {
                        RequestId = 1,
                        Data = new QueryChangesSubRequestData
                        {
                            IncludeStorageManifest = true,
                            IncludeCellChanges = true,
                            CellId = cell,
                            Knowledge = knowledge,
                            MaxDataElements = _options.QueryPageBytes,
                        },
                    },
                },
            };
            var request = CreateRequest(CreateCellRequest(partition, binary));
            // Partial pages can omit their storage index. Bind every page of the
            // initial read to the same revision as the subsequent host upload.
            if (purpose == QueryPurpose.Sync)
                request.ExpectedPackage = hostPackage;
            var context = new DocumentSessionGraph.QueryPageContext(partitionKind, page);
            string stage = "FSSHTTPB response parsing";
            try
            {
                // HTTP parses the Cell response in the transport. In-process transports may defer it to ReadCell.
                var outer = await SendSingleAsync(request, cancellationToken);
                if (purpose != QueryPurpose.Sync)
                {
                    if (outer.FailedCoalesceHResult is { } hresult)
                        throw new SaveVerificationException($"The file query {DescribeCoalesceFailure(hresult)}");
                    if (outer.MayContainHotboxData)
                        throw new SaveVerificationException($"Page {page + 1} may contain cached changes (ContainsHotboxData).");
                    if (purpose == QueryPurpose.VerifyCachedSave && !outer.SubResponseDataAttributes.ContainsKey("ContainsHotboxData"))
                        throw new SaveVerificationException($"Page {page + 1} omitted ContainsHotboxData, so persistence is unconfirmed.");
                }
                var (response, operation) = ReadCell(outer, RequestTypes.QueryChanges);
                CheckCellError(operation.Status, operation.Error);
                var query = operation.Data as QueryChangesSubResponseData ??
                    throw new InvalidDataException("Query response did not include QueryChanges data.");

                var elements = response.DataElementPackage?.DataElements ?? [];
                // A server can omit storage-index mappings already covered by client knowledge.
                // Recover a complete file index before preparing a save that depends on it.
                if (partition == Guid.Empty && current is not null && elements.Any(element =>
                    element.DataElementType == DataElementType.StorageIndexDataElementData &&
                    element.Data is not { Length: > 0 }))
                    return await QueryPartitionAsync(partition, null, maxGraphBytes, cancellationToken, purpose, scopeHostFile);

                stage = "data element staging";
                bool progress = pages.Stage(elements);
                stage = "client knowledge parsing";
                var nextKnowledge = DocumentSessionGraph.ReadKnowledge(query.KnowledgeBytes);
                if (!query.PartialResult)
                    return pages.Complete(query.StorageIndexExtendedGuid, nextKnowledge, context);
                // Opaque knowledge can advance the server's query even when the decoded ranges match.
                if (!progress && knowledge is not null && nextKnowledge.HasSameWireEncoding(knowledge))
                    throw new InvalidDataException("A partial query cannot advance its data element knowledge.");
                knowledge = nextKnowledge;
            }
            catch (Exception error) when (StreamObjectHeaderStart.GetReadFailure(error) is { } failure)
            {
                throw context.WrapReadFailure(stage, failure, error);
            }
        }

        const string pageLimit = "Query exceeded the configured page limit.";
        if (purpose != QueryPurpose.Sync)
            throw new SaveVerificationException(pageLimit);
        throw new InvalidDataException(pageLimit);
    }

    private async Task RenewLeaseAsync()
    {
        var cancellationToken = _lifetime.Token;
        using var timer = new PeriodicTimer(_options.LeaseRenewalInterval);
        try
        {
            while (await timer.WaitForNextTickAsync(cancellationToken))
            {
                await _gate.WaitAsync(cancellationToken);
                try
                {
                    await RefreshLeaseAsync(cancellationToken);
                }
                catch (Exception error) when (error is CellBridgeProtocolException || IsAmbiguous(error))
                {
                    // The next tick retries the lease; a commit still requires server admission.
                }
                finally { _gate.Release(); }
            }
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { }
    }

    private async Task RefreshLeaseAsync(CancellationToken cancellationToken)
    {
        if (_writerMayExist)
        {
            try
            {
                await SendCoauthAsync("RefreshCoauthoring", cancellationToken);
                _joinedAsWriter = true;
                return;
            }
            catch (CellBridgeProtocolException error) when (!_options.AutomaticallyRenewParticipation &&
                error.ErrorCode is "FileUnauthorizedAccess" or "InvalidCoauthSession" or "FileNotLockedOnServer" or
                    "FileAlreadyLockedOnServer")
            {
                // An expired or downgraded writer can continue reading. The next write must join again.
                _joinedAsWriter = false;
            }
        }

        try { await SendEditorsAsync("RefreshEditingSession", cancellationToken); }
        catch (CellBridgeProtocolException error) when (error.ErrorCode == "EditorClientIdNotFound")
        {
            await SendEditorsAsync("JoinEditingSession", cancellationToken);
        }
    }

    private async Task RunRealTimeAsync(ICellBridgeRealTimeChannel channel, RealTimeConnectionTarget initial)
    {
        using var connectionLifetime = CancellationTokenSource.CreateLinkedTokenSource(_lifetime.Token);
        var pump = PumpNotificationsAsync(channel, connectionLifetime);
        try
        {
            await RenewRealTimeAsync(channel, initial, connectionLifetime.Token);
            if (!connectionLifetime.IsCancellationRequested)
            {
                // The advertised endpoint changed. Stop RTC while leaving the protocol session open.
                await connectionLifetime.CancelAsync();
                await channel.DisposeAsync();
                _realTime = null;
            }
        }
        finally
        {
            await connectionLifetime.CancelAsync();
            await pump;
        }
    }

    private void StartManualRealTime(ICellBridgeRealTimeChannel channel, RealTimeConnectionTarget target)
    {
        _realTime = channel;
        _manualRealTimeEndpoint = target.Endpoint;
        _nextManualRealTimeRenewal = DateTimeOffset.UtcNow + RealTimeRenewalDelay(target.ExpiresAt);
        _manualRealTimeCancellation = CancellationTokenSource.CreateLinkedTokenSource(_lifetime.Token);
        // The pump only receives notifications. Do not retain request-scoped transport authorization.
        using (ExecutionContext.SuppressFlow())
            _realTimeWork = PumpManualRealTimeAsync(channel, _manualRealTimeCancellation.Token);
    }

    private async Task RefreshManualRealTimeAsync(CancellationToken cancellationToken)
    {
        _nextManualRealTimeRenewal = DateTimeOffset.UtcNow.AddSeconds(30);
        try
        {
            if (await GetRealTimeTargetAsync(cancellationToken) is not { } target)
                return;

            if (_realTime is { } active && _realTimeWork is { IsCompleted: false } &&
                target.Endpoint == _manualRealTimeEndpoint)
            {
                try
                {
                    await active.UpdateClientInfoAsync(target, cancellationToken);
                    _nextManualRealTimeRenewal = DateTimeOffset.UtcNow + RealTimeRenewalDelay(target.ExpiresAt);
                    return;
                }
                catch (Exception error) when (IsAmbiguous(error) && !cancellationToken.IsCancellationRequested)
                {
                    // A different current access ceiling requires a new connection.
                }
            }

            if (_realTime is { } old && _manualRealTimeCancellation is { } stopping)
            {
                await stopping.CancelAsync();
                await _realTimeWork!;
                await old.DisposeAsync();
                stopping.Dispose();
                _manualRealTimeCancellation = null;
                _realTime = null;
                _realTimeWork = null;
            }

            if (await _transport.TryConnectRealTimeAsync(target, cancellationToken) is { } channel)
                StartManualRealTime(channel, target);
        }
        catch (Exception error) when ((error is CellBridgeProtocolException || IsAmbiguous(error)) &&
            !cancellationToken.IsCancellationRequested)
        {
            // RTC is optional. A later caller can retry with current authorization.
        }
    }

    private async Task PumpManualRealTimeAsync(ICellBridgeRealTimeChannel channel, CancellationToken cancellationToken)
    {
        try
        {
            await foreach (var notification in channel.ReadNotificationsAsync(cancellationToken).WithCancellation(cancellationToken))
                _notifications.Writer.TryWrite(notification);
        }
        catch (Exception error) when (error is CellBridgeProtocolException || IsAmbiguous(error)) { }
    }

    private async Task RenewRealTimeAsync(ICellBridgeRealTimeChannel channel, RealTimeConnectionTarget initial,
        CancellationToken cancellationToken)
    {
        var expiry = initial.ExpiresAt;
        var delay = RealTimeRenewalDelay(expiry);
        try
        {
            while (true)
            {
                await Task.Delay(delay, cancellationToken);
                try
                {
                    // Properties uses the session's fixed document and client IDs and does not change its lease or graphs.
                    cancellationToken.ThrowIfCancellationRequested();
                    if (await GetRealTimeTargetAsync(cancellationToken) is { } target &&
                        (target.ExpiresAt is null || target.ExpiresAt > DateTimeOffset.UtcNow))
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (target.Endpoint != initial.Endpoint)
                            return;
                        await channel.UpdateClientInfoAsync(target, cancellationToken);
                        if (target.ExpiresAt is null || target.ExpiresAt != expiry)
                        {
                            expiry = target.ExpiresAt;
                            delay = RealTimeRenewalDelay(expiry);
                            continue;
                        }
                    }
                }
                catch (Exception error) when (error is CellBridgeProtocolException || IsAmbiguous(error))
                {
                    // A failed ticket update can be retried without refreshing the editor lease.
                }
                var retryDelay = RealTimeRenewalDelay(expiry);
                delay = retryDelay > TimeSpan.Zero
                    ? TimeSpan.FromMilliseconds(Math.Clamp(retryDelay.TotalMilliseconds, 100, 5000))
                    : _options.LeaseRenewalInterval;
            }
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { }
    }

    private TimeSpan RealTimeRenewalDelay(DateTimeOffset? expiry)
    {
        if (expiry is null)
            return _options.LeaseRenewalInterval;

        // Renew halfway through the remaining lifetime to leave time for delays and retries.
        var remaining = expiry.Value - DateTimeOffset.UtcNow;
        return TimeSpan.FromMilliseconds(Math.Clamp(remaining.TotalMilliseconds / 2, 0, uint.MaxValue - 1));
    }

    private async Task PumpNotificationsAsync(ICellBridgeRealTimeChannel channel, CancellationTokenSource connectionLifetime)
    {
        var cancellationToken = connectionLifetime.Token;
        Exception? failure = null;
        try
        {
            await foreach (var notification in channel.ReadNotificationsAsync(cancellationToken).WithCancellation(cancellationToken))
                _notifications.Writer.TryWrite(notification);
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { }
        catch (Exception error) { failure = error; }
        finally
        {
            try { await connectionLifetime.CancelAsync(); }
            finally { _notifications.Writer.TryComplete(failure); }
        }
    }

    private async Task CloseAsync()
    {
        var failures = new List<Exception>();
        try { await _lifetime.CancelAsync(); }
        catch (Exception error) { failures.Add(error); }
        if (_leaseRenewal is { } renewal)
        {
            try { await renewal; }
            catch (Exception error) { failures.Add(error); }
        }
        if (_realTimeWork is { } realTimeWork)
        {
            try { await realTimeWork; }
            catch (Exception error) { failures.Add(error); }
        }

        await _gate.WaitAsync();
        try
        {
            if (_realTime is { } channel)
            {
                try { await channel.DisposeAsync(); }
                catch (Exception error) { failures.Add(error); }
            }
            _notifications.Writer.TryComplete();

            if (!_options.HostManagedCommit.HasValue && _writerMayExist)
            {
                using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
                try { await SendCoauthAsync("ExitCoauthoring", timeout.Token); }
                catch (CellBridgeProtocolException error) when (error.ErrorCode == "FileNotLockedOnServer" ||
                    CleanupDenied(error)) { }
                catch (Exception error) { failures.Add(error); }
            }
            if (!_options.HostManagedCommit.HasValue && (_readerMayExist || _writerMayExist))
            {
                using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
                try { await SendEditorsAsync("LeaveEditingSession", timeout.Token); }
                catch (CellBridgeProtocolException error) when (CleanupDenied(error)) { }
                catch (Exception error) { failures.Add(error); }
            }

            _pending = null;
            Volatile.Write(ref _state, null);
        }
        finally
        {
            _gate.Release();
            _manualRealTimeCancellation?.Dispose();
            _lifetime.Dispose();
        }

        if (failures.Count > 0)
            throw new AggregateException("Document session cleanup failed.", failures);
    }

    private FssHttpSubRequest CreateCellRequest(Guid partition, FsshttpbCellRequest binary)
    {
        bool writing = binary.SubRequests.Any(operation => operation.RequestType == RequestTypes.PutChanges);
        binary.UserAgentClientAndPlatform = new(UserAgentClient, UserAgentPlatform);
        binary.UserAgentVersionValue = ((uint)UserAgentBuild.Major << 16) | (uint)UserAgentBuild.Minor;
        var payload = binary.ToByteArray();
        var request = new FssHttpSubRequest
        {
            Type = SubRequestType.Cell,
            SubRequestDataBinary = payload,
            IsCellUpload = writing,
            SubRequestDataAttributes =
            {
                ["PartitionID"] = partition.ToString("B"),
                ["BinaryDataSize"] = payload.Length.ToString(CultureInfo.InvariantCulture),
            },
        };
        if (writing)
        {
            request.SubRequestDataAttributes["SchemaLockID"] = ExcelSchemaLockId;
            request.SubRequestDataAttributes["BypassLockID"] = ExcelSchemaLockId;
            request.SubRequestDataAttributes["ClientID"] = ClientId.ToString("B");
            request.SubRequestDataAttributes["Coalesce"] = "true";
        }
        return request;
    }

    private CellStorageRequest CreateRequest(params FssHttpSubRequest[] subrequests)
    {
        for (int index = 0; index < subrequests.Length; index++)
            subrequests[index].SubRequestToken = (ulong)index + 1;
        return new()
        {
            MinorVersion = 2,
            CorrelationId = Guid.NewGuid(),
            Requests =
            {
                new()
                {
                    RequestToken = 1,
                    Url = DocumentUri.AbsoluteUri,
                    ResourceId = ResourceId,
                    UseResourceId = !string.IsNullOrEmpty(ResourceId),
                    RequestAttributes =
                    {
                        ["UserAgentClient"] = UserAgentClient,
                        ["UserAgentPlatform"] = UserAgentPlatform,
                        ["Build"] = UserAgentBuild.ToString(),
                    },
                    SubRequests = [.. subrequests],
                },
            },
        };
    }

    private async Task<FssHttpResponse> SendAsync(CellStorageRequest request, CancellationToken cancellationToken,
        PendingSave? save = null)
    {
        CellStorageExecution execution;
        if (save is not null && _transport is HttpCellBridgeTransport http)
            execution = await http.ExecuteAsync(request, cancellationToken, save.MarkDispatched);
        else
        {
            save?.MarkDispatched();
            execution = await _transport.ExecuteAsync(request, cancellationToken);
        }
        if (save?.HostEdit is not null)
            save.Accepted = execution.AcceptedSaves is [var accepted] ? accepted : null;
        if (execution.IsCancelled)
            throw new OperationCanceledException("The response is incomplete.", cancellationToken);
        if (execution.Response.Fault is { } fault)
            throw new CellBridgeProtocolException(fault.Code ?? "SoapFault", fault.Reason) { IsSoapFault = true };
        CheckError(execution.Response.VersionErrorCode, execution.Response.VersionErrorMessage);
        var response = MatchResponse(execution.Response.Responses.Where(response =>
            response.RequestToken == request.Requests[0].RequestToken), "response token");
        CheckError(response.ErrorCode, response.ErrorMessage);
        return response;
    }

    private async Task<FssHttpSubResponse> SendSingleAsync(CellStorageRequest request, CancellationToken cancellationToken,
        PendingSave? save = null) =>
        FindResponse(await SendAsync(request, cancellationToken, save), request.Requests[0].SubRequests[0]);

    private static FssHttpSubResponse FindResponse(FssHttpResponse response, FssHttpSubRequest request)
    {
        var operation = MatchResponse(response.SubResponses.Where(operation =>
            operation.Type == request.Type && operation.SubRequestToken == request.SubRequestToken), "subresponse token and type");
        // Let the save handle a reported store failure before considering a retry.
        if (request.IsCellUpload != true || operation.FailedCoalesceHResult is null)
            CheckError(operation.ErrorCode, operation.ErrorMessage);
        return operation;
    }

    private static (FsshttpbResponse, FsshttpbSubResponse) ReadCell(FssHttpSubResponse outer, RequestTypes type)
    {
        if (outer.SubResponseStreamInvalid)
            throw new InvalidDataException("The server marked the Cell subresponse stream invalid.");
        var response = outer.BinaryResponse ?? FsshttpbResponse.FromBytes(
            outer.SubResponseDataBase64 ?? throw new InvalidDataException("The Cell subresponse has no binary data."));
        CheckCellError(response.Status, response.Error);
        var operation = MatchResponse(response.SubResponses.Where(sub => sub.RequestId == 1 && sub.RequestType == type),
            "Cell operation");
        return (response, operation);
    }

    private static T MatchResponse<T>(IEnumerable<T> matches, string field)
    {
        using var enumerator = matches.GetEnumerator();
        if (!enumerator.MoveNext())
            throw new InvalidDataException($"The server omitted the requested {field}.");
        var match = enumerator.Current;
        if (enumerator.MoveNext())
            throw new InvalidDataException($"The server duplicated the requested {field}.");
        return match;
    }

    private static void CheckCellError(bool failed, ResponseError? error)
    {
        if (failed)
        {
            if (error is null)
                throw new InvalidDataException("The binary error response omitted its error code.");
            var code = error.Type == ErrorType.Cell && error.ErrorCode <= int.MaxValue
                ? ((CellErrorCode)error.ErrorCode).ToString() : $"{error.Type} {error.ErrorCode}";
            throw new CellBridgeProtocolException(code, error.ErrorMessage);
        }
    }

    private static void CheckError(string? code, string? detail)
    {
        if (code is not (null or "Success"))
            throw new CellBridgeProtocolException(code, detail);
    }

    private static bool IsAmbiguous(Exception error) =>
        error is HttpRequestException or IOException or TimeoutException or OperationCanceledException
            or InvalidDataException or XmlException or FormatException ||
        error is CellBridgeProtocolException { ErrorCode: "CellRequestFail" or "SubRequestFail" };

    private static CellBridgeCommitResult UnverifiedSave(CellBridgeCommitStatus status, string revision, string detail) =>
        new(status, revision)
        {
            Detail = detail + " No proposal is pending. Sync and inspect the document before resubmitting to avoid duplicate edits.",
        };

    private static string DescribeCoalesceFailure(string hresult) =>
        int.TryParse(hresult, NumberStyles.Integer, CultureInfo.InvariantCulture, out int code)
            ? $"reported CoalesceHResult {code.ToString(CultureInfo.InvariantCulture)}."
            : "reported a malformed CoalesceHResult.";

    private static string DescribeSaveFailure(Exception error) => error switch
    {
        SaveVerificationException verification => verification.Message,
        CellBridgeQueryException query => query.Context,
        HttpRequestException { StatusCode: { } status } => $"The Office service returned HTTP {(int)status}.",
        TimeoutException or HttpRequestException { InnerException: OperationCanceledException or TimeoutException } =>
            "The Office request timed out.",
        OperationCanceledException => "The request was canceled or the response was incomplete.",
        HttpRequestException => "The HTTP request failed.",
        CellBridgeProtocolException { IsSoapFault: true } => "The Office service returned a SOAP fault.",
        CellBridgeProtocolException => "The Office service reported a protocol error.",
        InvalidDataException or XmlException or FormatException or EndOfStreamException or ArgumentException or OverflowException =>
            "The response was malformed or incomplete.",
        IOException => "The response could not be read.",
        _ => "The request failed before a usable response was available.",
    };

    private static CellBridgeCommitResult UnknownSaveOutcome(string revision, Exception error) =>
        new(CellBridgeCommitStatus.OutcomeUnknown, revision)
        {
            HasPendingCommit = true,
            Detail = $"The original upload may have been applied. {DescribeSaveFailure(error)} The proposal is still pending.",
        };

    private class SaveVerificationException(string message) : IOException(message);
    private sealed class ContentMismatchException(string message) : SaveVerificationException(message);

    // A deleted document or revoked read grant can prevent release. Local ACL
    // changes remove the affected membership, and other leases expire server-side.
    private static bool CleanupDenied(CellBridgeProtocolException error) =>
        error.ErrorCode is "FileUnauthorizedAccess" or "FileNotExistsOrCannotBeCreated";

    private static void ValidateOptions(CellBridgeDocumentSessionOptions options)
    {
        if (!Enum.IsDefined(options.Mode) || options.LeaseTimeoutSeconds is < 60 or > 120000 ||
            options.LeaseRenewalInterval <= TimeSpan.Zero ||
            options.LeaseRenewalInterval >= TimeSpan.FromSeconds(Math.Max(3600, options.LeaseTimeoutSeconds)) ||
            options.QueryPageBytes == 0 || options.MaxQueryPages <= 0 ||
            options.MaxPackageBytes <= 0 || options.MaxGraphBytes <= 0)
            throw new ArgumentOutOfRangeException(nameof(options), "Invalid session limits or lease settings.");
    }

    private void ThrowIfClosing() => ObjectDisposedException.ThrowIf(Volatile.Read(ref _closing) != 0, this);

    private string? _lastSubmittedPackageDigest;
    internal string? LastSubmittedPackageDigest => Volatile.Read(ref _lastSubmittedPackageDigest);

    private SessionState State => Volatile.Read(ref _state) ?? throw new ObjectDisposedException(nameof(CellBridgeDocumentSession));

    private CellBridgeDocumentSnapshot Snapshot(SessionState state, bool detached) =>
        new(state.Revision, state.Package is { } bytes
            ? detached ? bytes.ToArray() : bytes
            : state.HostFile is { Stream: { } source }
                ? ReadPackageBytes(source)
                : state.File!.ReadFile().Materialize(_options.MaxPackageBytes));

    private sealed record SessionState(DocumentSessionGraph? File, DocumentSessionGraph? Metadata,
        DocumentSessionGraph? Editors, CellId? FileCell, byte[]? Package)
    {
        internal string Revision => HostFile?.Stream?.Package is { } package
            ? IndexedDocumentGraph.Restore(package.Root.StorageIndex).ToString()
            : File!.Index.DataElementExtendedGuid.ToString();
        internal long AuxiliaryGraphBytes => (Metadata?.Size ?? 0) + (Editors?.Size ?? 0);
        internal (long Length, string Digest)? PackageDigest { get; init; }
        internal RawOfficeZip.Snapshot? HostFile { get; init; }

        internal bool MatchesPackage(DocumentPackage expected) => PackageDigest is { } digest
            ? digest == (expected.Length, expected.PackageDigest)
            : Package is { } package && package.LongLength == expected.Length &&
              File!.ReadFile().GetPackageDigest(Math.Max(expected.Length, 1)) == (expected.Length, expected.PackageDigest);
    }

    private sealed record PendingSave(string Revision, byte[]? Package, FsshttpbCellRequest Binary, CellStorageRequest Request)
    {
        internal bool WasDispatched { get; set; }
        internal void MarkDispatched() => WasDispatched = true;
        internal bool HadAmbiguousResponse { get; set; }
        internal HostSave? HostEdit { get; init; }
        internal AcceptedSave? Accepted { get; set; }
    }
}
