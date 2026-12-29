using System.Collections.Immutable;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Logging;

namespace CellBridge.AspNetCore;

public sealed record AcceptedSave(Guid ResourceId, uint ContentVersion, DocumentPackage Package,
    string OperationKey, bool IsReplay)
{
    public long LifecycleGeneration { get; init; } = 1;
    internal ulong? FileKnowledge { get; init; }
}

public sealed record CellExecution(FsshttpbResponse Response, DocumentHead State, string? LockError = null)
{
    public ImmutableArray<AcceptedSave> AcceptedSaves { get; init; } = [];
    public bool IsCancelled { get; init; }
    internal bool HasAcceptedSave => !AcceptedSaves.IsEmpty ||
        Response.SubResponses.Any(operation => operation.RequestType == RequestTypes.PutChanges && !operation.Status);
    internal CellBridgeActor? ResponseActor { get; init; }
}

/// <summary>Executes protocol operations through bounded reads and typed document publications.</summary>
public sealed partial class CellBridgeDocumentService(StorageProvider provider, ICellBridgeAccessEvaluator? accessEvaluator = null,
    ICellBridgeAuthorizationPolicy? authorizationPolicy = null, ProtocolHashingOptions? hashing = null,
    IDocumentAuthorizationProvider? documentAuthorizationProvider = null, TimeProvider? authorizationTimeProvider = null,
    ILogger<CellBridgeDocumentService>? logger = null)
{
    private readonly ICellBridgeAccessEvaluator? _access = accessEvaluator;
    private readonly ICellBridgeAuthorizationPolicy _policy = authorizationPolicy ?? new StoredGrantAuthorizationPolicy();
    private readonly IDocumentAuthorizationProvider? _externalAuthorization = ValidateExternalProvider(documentAuthorizationProvider, authorizationPolicy, accessEvaluator);
    private readonly TimeProvider _authorizationTime = authorizationTimeProvider ?? TimeProvider.System;
    public StorageProvider Provider => provider;

    internal bool UsesStoredGrants => _externalAuthorization is null && _access is null && _policy is StoredGrantAuthorizationPolicy;

    internal CellBridgeOptions? OfficeCollaborationOptions { get; set; }

    private void LogAuthorizationFailure(Guid resourceId, string operation, Exception error) =>
        logger?.LogWarning("Document authorization failed during {Operation} for resource {ResourceId} ({ErrorType}). Access denied.",
            operation, resourceId, error.GetType().Name);

    public DocumentAccess Access(CellBridgeActor actor, DocumentHead state)
    {
        if (state.IsDeleted || actor.CollaborationScope is { } scope && !scope.Permits(state, _authorizationTime.GetUtcNow()) ||
            actor.AccessLimit is { } limit && !limit.Matches(state.ResourceId, state.LifecycleGeneration)) return DocumentAccess.None;
        var access = _externalAuthorization is null ? SubjectAccess(actor, state) : AdmittedAccess(actor, state);
        return actor.AccessLimit is { } ceiling ? access & ceiling.Access : access;
    }

    internal DocumentActorAdmission Admission(CellBridgeActor actor, DocumentHead head) =>
        new(actor.Identity, head.ResourceId, head.LifecycleGeneration, head.Security.AuthorizationPolicy, Access(actor, head))
        { AuthorityGeneration = head.AuthorityGeneration, StateVersion = head.StateVersion };

    public async ValueTask<DocumentHead?> ResolveAsync(FssHttpRequest request, CellBridgeActor actor,
        CancellationToken cancellationToken = default)
    {
        var state = await LookupAsync(request, cancellationToken);
        if (state is null) return null;
        actor = await AuthorizeActorAsync(actor, state, DocumentAccess.Read, cancellationToken);
        state = await RevalidateAfterAuthorizationAsync(state, cancellationToken);
        if (state is not null) Demand(actor, state, DocumentAccess.Read);
        return state;
    }

    internal ValueTask<DocumentHead?> LookupAsync(FssHttpRequest request, CancellationToken cancellationToken = default,
        string applicationPathBase = "")
    {
        if (request.UseResourceId && request.ResourceId is not null)
            return Guid.TryParse(request.ResourceId, out var id)
                ? provider.Documents.FindAsync(new DocumentIdentity.Resource(id), cancellationToken)
                : ValueTask.FromResult<DocumentHead?>(null);
        return DocumentUrlPaths.TryDecode(request.Url, out var path) && DocumentUrlPaths.StripMount(ref path, applicationPathBase)
            ? provider.Documents.FindAsync(new DocumentIdentity.Path(StorageIds.PathKey(path)), cancellationToken)
            : ValueTask.FromResult<DocumentHead?>(null);
    }

    public ValueTask<DocumentHead?> CreateAsync(string escapedPath, byte[] bytes, CellBridgeActor actor, CancellationToken cancellationToken = default) =>
        CreateAsync(Guid.NewGuid(), escapedPath, bytes, actor, cancellationToken);

    public ValueTask<DocumentHead?> CreateAsync(Guid resourceId, string escapedPath, byte[] bytes,
        CellBridgeActor actor, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(actor);
        if (!actor.CanCreate) throw new UnauthorizedAccessException("Document creation denied.");
        return CreateOwnedAsync(escapedPath, bytes, DocumentSecurity.Create(actor.Identity), cancellationToken, resourceId);
    }

    public ValueTask<DocumentHead?> ImportAsync(string escapedPath, byte[] bytes, SubjectIdentity owner,
        CellBridgeActor importer, CancellationToken cancellationToken = default) =>
        ImportAsync(Guid.NewGuid(), escapedPath, bytes, owner, importer, cancellationToken);

    public ValueTask<DocumentHead?> ImportAsync(Guid resourceId, string escapedPath, byte[] bytes, SubjectIdentity owner,
        CellBridgeActor importer, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(importer);
        if (!importer.CanCreate) throw new UnauthorizedAccessException("Document import denied.");
        return CreateOwnedAsync(escapedPath, bytes, DocumentSecurity.Create(owner, importer.Identity), cancellationToken, resourceId);
    }

    /// <summary>Imports the remaining stream from its current position, leaving it open.</summary>
    public ValueTask<DocumentHead?> ImportStreamAsync(string escapedPath, Stream content, SubjectIdentity owner,
        CellBridgeActor importer, CancellationToken cancellationToken = default) =>
        ImportStreamAsync(Guid.NewGuid(), escapedPath, content, owner, importer, cancellationToken);

    /// <summary>Imports a private snapshot of the stream without replacing an existing document.</summary>
    public ValueTask<DocumentHead?> ImportStreamAsync(Guid resourceId, string escapedPath, Stream content,
        SubjectIdentity owner, CellBridgeActor importer, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(content);
        ArgumentNullException.ThrowIfNull(importer);
        if (!importer.CanCreate) throw new UnauthorizedAccessException("Document import denied.");
        return CreateOwnedAsync(escapedPath, DocumentSecurity.Create(owner, importer.Identity), cancellationToken,
            resourceId, null, (id, path, security, collectIds) => IndexedDocumentPublicationBuilder.CreateFromStreamAsync(
                id, path, content, security, provider.Content, provider.Limits, cancellationToken, collectIds));
    }

    private ValueTask<DocumentHead?> CreateOwnedAsync(string escapedPath, byte[] bytes, DocumentSecurity security,
        CancellationToken cancellationToken, Guid? resourceId = null, DocumentAuthorizationBinding? externalBinding = null) =>
        CreateOwnedAsync(escapedPath, security, cancellationToken, resourceId, externalBinding, (id, path, bound, collectIds) =>
            IndexedDocumentPublicationBuilder.CreateAsync(id, path, bytes, bound, provider.Content, provider.Limits, cancellationToken, collectIds));

    private async ValueTask<DocumentHead?> CreateOwnedAsync(string escapedPath, DocumentSecurity security,
        CancellationToken cancellationToken, Guid? resourceId, DocumentAuthorizationBinding? externalBinding,
        Func<Guid, string, DocumentSecurity, bool, ValueTask<PreparedDocumentCreate>> prepare)
    {
        var id = resourceId ?? Guid.NewGuid();
        if (id == Guid.Empty) throw new ArgumentException("A resource identifier is required.", nameof(resourceId));
        var path = DocumentStore.NormalizeUrl(escapedPath);
        if (await provider.Documents.FindAsync(new DocumentIdentity.Resource(id, IncludeDeleted: true), cancellationToken) is not null ||
            await provider.Documents.FindAsync(new DocumentIdentity.Path(StorageIds.PathKey(path)), cancellationToken) is not null) return null;
        var binding = externalBinding ?? (_externalAuthorization is null ? _policy.BindNewDocument(id) :
            throw new InvalidOperationException("External documents require an explicit trusted scope."));
        security = security with { AuthorizationPolicy = binding };
        var prepared = await prepare(id, path, security, CollectOfficeCollaborationIdsFor(path));
        if (externalBinding is null && ResolvePolicy(prepared.Head) is null)
            throw new UnauthorizedAccessException("Document authorization could not be initialized.");
        var result = await provider.Documents.CreateAsync(prepared, cancellationToken);
        return result.Created ? result.Current : null;
    }

    public ValueTask<CellExecution> ExecuteAsync(Guid id, DocumentPartitionKind kind,
        FsshttpbCellRequest request, IReadOnlyDictionary<string, string> attributes,
        CellBridgeActor actor, CancellationToken cancellationToken = default) =>
        ExecuteAsync(id, kind, request, attributes, actor, null, cancellationToken, resolved: null, ownsPackage: false);

    internal async ValueTask<CellExecution> ExecuteAsync(Guid id, DocumentPartitionKind kind,
        FsshttpbCellRequest request, IReadOnlyDictionary<string, string> attributes,
        CellBridgeActor actor, DocumentPackage? expectedPackage, CancellationToken cancellationToken,
        DocumentHead? resolved, bool ownsPackage, QueryResponseSpool? querySpool = null, DocumentPackage? expectedHostPackage = null)
    {
        ArgumentNullException.ThrowIfNull(actor);
        var response = new FsshttpbResponse();
        var accepted = ImmutableArray.CreateBuilder<AcceptedSave>();
        bool hasAcceptedSave = false;
        var state = resolved ?? await CurrentAsync(id, cancellationToken);
        var operationActor = actor;
        if (request.TryGetValidationError(out var validationCode, out var validationMessage))
        {
            response.Status = true;
            response.Error = new ResponseError(ErrorType.Cell, (ulong)validationCode, validationMessage);
            return new(response, state);
        }
        if (!CellSubRequestDataValidation.TryValidate(attributes, requireBinaryDataSize: false, out _))
            return new(response, state, "InvalidArgument");
        if (!request.SubRequests.Any(x => x.RequestType == RequestTypes.PutChanges) && !MatchesEtag(attributes, state))
            return new(response, state, "CellRequestFail");
        var spoolStart = querySpool?.Mark();
        bool retainPayloads = false;
        try
        {
            // Each operation has its own publication boundary. Queries keep
            // their own knowledge/constraints and share a union of immutable payloads.
            var queries = new QueryChangesResponseAssembler(response, provider.Limits.MaxGraphBytes, request.HashOptions,
                hashing, querySpool);
            for (int i = 0; i < request.SubRequests.Count; i++)
            {
                var operation = request.SubRequests[i];
                cancellationToken.ThrowIfCancellationRequested();
                // Every operation after the first has a new authorization boundary.
                // Capture save authority after request validation, including a lease
                // that may have been reacquired since the outer request lookup.
                if (i != 0 || operation.RequestType == RequestTypes.PutChanges)
                    state = await CurrentAsync(id, cancellationToken);
                operationActor = await AuthorizeActorAsync(actor, state,
                    operation.RequestType == RequestTypes.QueryAccess ? DocumentAccess.None :
                    operation.RequestType is RequestTypes.PutChanges or RequestTypes.AllocateExtendedGuidRange
                        ? DocumentAccess.Write : DocumentAccess.Read, cancellationToken, fresh: true);
                if (!CellPartitionSelector.TryResolveTarget(operation, kind, out var selectedKind))
                {
                    if (!UsesStoredGrants) state = await CurrentAsync(id, cancellationToken);
                    var accessForTarget = Access(operationActor, state);
                    var requiredForTarget = operation.RequestType is RequestTypes.PutChanges or RequestTypes.AllocateExtendedGuidRange
                        ? DocumentAccess.Write : DocumentAccess.Read;
                    response.SubResponses.Add(operation.RequestType != RequestTypes.QueryAccess && !accessForTarget.HasFlag(requiredForTarget)
                        ? CellBridgeAuthorization.Denied(operation)
                        : UnsupportedSubResponse(operation.RequestId, operation.RequestType));
                    continue;
                }
                if (operation.RequestType == RequestTypes.PutChanges)
                {
                    CellExecution saved;
                    try
                    {
                        saved = await SaveAsync(state, selectedKind, operation, request.DataElementPackage, ownsPackage, attributes,
                            operationActor, queries.CanAppend,
                            selectedKind == DocumentPartitionKind.FileContents ? expectedPackage : null,
                            selectedKind == DocumentPartitionKind.FileContents ? expectedHostPackage : null, cancellationToken);
                    }
                    catch (StorageQuotaExceededException ex)
                    {
                        var rejected = new FsshttpbResponse();
                        rejected.SubResponses.Add(new FsshttpbSubResponse
                        {
                            RequestId = operation.RequestId,
                            RequestType = RequestTypes.PutChanges,
                            Status = true,
                            Error = new ResponseError(ErrorType.Win32, 112, ex.Message)
                        }); // ERROR_DISK_FULL.
                        saved = new(rejected, await CurrentAsync(id, cancellationToken));
                    }
                    accepted.AddRange(saved.AcceptedSaves);
                    hasAcceptedSave |= saved.HasAcceptedSave;
                    state = saved.State;
                    queries.AppendSave(saved.Response);
                    if (saved.IsCancelled) return Cancelled();
                    cancellationToken.ThrowIfCancellationRequested();
                    if (saved.LockError is not null) return new(response, state, saved.LockError)
                        { AcceptedSaves = accepted.ToImmutable(), ResponseActor = operationActor };
                    continue;
                }
                if (!UsesStoredGrants) state = await CurrentAsync(id, cancellationToken);
                var access = Access(operationActor, state);
                var requiredAccess = operation.RequestType == RequestTypes.AllocateExtendedGuidRange
                    ? DocumentAccess.Write : DocumentAccess.Read;
                if (operation.RequestType != RequestTypes.QueryAccess && !access.HasFlag(requiredAccess))
                {
                    response.SubResponses.Add(CellBridgeAuthorization.Denied(operation));
                    continue;
                }
                if (operation.RequestType == RequestTypes.GetCollabVectorClock ||
                    operation.Data is QueryChangesSubRequestData { CollaborationSessionId: not null })
                {
                    // When a cached room has ended, Office downloads the current file
                    // and asks for optional host properties and a collaboration clock.
                    // Neither is stored with CellBridge's published file partition.
                    if (request.ProtocolVersion != 14 ||
                        selectedKind != DocumentPartitionKind.FileContents || !SupportsOfficeCollaboration(state) ||
                        request.SubRequests.Count != 1 || request.DataElementPackage?.DataElements.Count > 0)
                    {
                        response.SubResponses.Add(UnsupportedSubResponse(operation.RequestId, operation.RequestType));
                        continue;
                    }
                    if (operation.RequestType == RequestTypes.GetCollabVectorClock)
                    {
                        response.SubResponses.Add(new()
                        {
                            RequestId = operation.RequestId,
                            RequestType = operation.RequestType,
                            Data = new GetCollabVectorClockResponseData(),
                        });
                        continue;
                    }
                }
                if (operation.RequestType == RequestTypes.QueryChanges)
                {
                    querySpool?.Observe(state);
                    var queryStart = querySpool?.Mark();
                    bool retainQueryPayloads = false;
                    try
                    {
                        var query = await QueryPartitionAsync(id, selectedKind, operation, operationActor, state,
                            selectedKind == DocumentPartitionKind.FileContents ? expectedPackage : null,
                            includeKnownIndex: request.ProtocolVersion == 14, cancellationToken, querySpool);
                        state = query.State;
                        retainQueryPayloads = queries.Append(query.Response, operation.Data as QueryChangesSubRequestData, cancellationToken);
                    }
                    catch (StorageQuotaExceededException ex) when (querySpool is not null)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        response.SubResponses.Add(Failure(operation.RequestId, CellErrorCode.RequestNotSupported,
                            ex.Message, RequestTypes.QueryChanges));
                    }
                    finally
                    {
                        if (!retainQueryPayloads && queryStart is { } mark) querySpool!.Rewind(mark);
                    }
                    continue;
                }
                switch (operation.RequestType)
                {
                    case RequestTypes.QueryAccess:
                        response.SubResponses.Add(QueryAccessSubResponse(operation.RequestId, access));
                        break;
                    case RequestTypes.AllocateExtendedGuidRange:
                        response.SubResponses.Add(AllocateRange(operation));
                        break;
                    default:
                        response.SubResponses.Add(UnsupportedSubResponse(operation.RequestId, operation.RequestType));
                        break;
                }
            }
            cancellationToken.ThrowIfCancellationRequested();
            if (response.DataElementPackage is { } package)
                querySpool?.RetainInline(package);
            // MS-FSSHTTP GetFileProps describes the updated version after the Cell
            // operations. Capture its metadata here; the SOAP adapter never rereads it.
            retainPayloads = true;
            return new(response, state) { AcceptedSaves = accepted.ToImmutable(), ResponseActor = operationActor };
        }
        catch (OperationCanceledException) when (hasAcceptedSave && cancellationToken.IsCancellationRequested)
        {
            return Cancelled();
        }
        catch (Exception ex) when (accepted.Count != 0 && (AcceptedSaveException.CanWrap(ex) ||
            querySpool?.ObservedQueries.ContainsKey(id) == true && ex is (UnauthorizedAccessException or InvalidDataException)))
        {
            throw AcceptedSaveException.Wrap(accepted.ToImmutable(), ex);
        }
        finally
        {
            if (!retainPayloads && spoolStart is { } mark) querySpool!.Rewind(mark);
        }

        CellExecution Cancelled()
        {
            response.Status = true;
            response.Error = new ResponseError(ErrorType.Win32, 995, "The request was cancelled before completion.");
            return new(response, state)
            {
                AcceptedSaves = accepted.ToImmutable(), ResponseActor = operationActor, IsCancelled = true
            };
        }
    }


    private ValueTask<DocumentHead> CurrentAsync(Guid id, CancellationToken cancellationToken) => GetCurrentAsync(id, cancellationToken);
    private async ValueTask<DocumentHead> GetCurrentAsync(Guid id, CancellationToken cancellationToken) =>
        await provider.Documents.FindAsync(new DocumentIdentity.Resource(id), cancellationToken) ?? throw MissingDocument();
    private static bool MatchesPackageRevision(DocumentPackage expected, DocumentHead head) =>
        expected.ResourceId == head.ResourceId && expected.LifecycleGeneration == head.LifecycleGeneration &&
        expected.RevisionNumber == head.LatestRevisionNumber && expected.Root.StorageIndex == head.Package.Root.StorageIndex;

    private static CellExecution Wrap(FsshttpbSubResponse response, DocumentHead state)
    {
        var result = new FsshttpbResponse(); result.SubResponses.Add(response); return new(result, state);
    }
    private static FsshttpbSubResponse Failure(ulong requestId, CellErrorCode error, string message, RequestTypes requestType = RequestTypes.PutChanges) => new()
    {
        RequestId = requestId, RequestType = requestType, Status = true,
        Error = new ResponseError(ErrorType.Cell, (ulong)error, message),
    };
    private DocumentAccess Demand(CellBridgeActor actor, DocumentHead head, DocumentAccess required)
    {
        var access = Access(actor, head);
        if (!access.HasFlag(required)) throw new UnauthorizedAccessException("Document access denied.");
        return access;
    }

    internal static async ValueTask CopyVerifiedPackageAsync(Stream source, DocumentPackage package,
        Stream destination, CancellationToken cancellationToken)
    {
        // Reading to EOF verifies every backing object and Merkle leaf of the selected package.
        if (package.ContentSha256 is not { } expected)
        {
            await source.CopyToAsync(destination, cancellationToken);
            if (source.Position != package.Length)
                throw new StorageCorruptionException("The selected package disagrees with its recorded length.");
            return;
        }
        var (length, sha256) = await DocumentStagingContent.CopyAndHashAsync(source, destination,
            "document bytes", package.Length, cancellationToken);
        if (length != package.Length || sha256 != expected)
            throw new StorageCorruptionException("The selected package bytes disagree with the recorded length or SHA-256.");
    }

    internal static FileStream OpenSaveStagingStream()
    {
        var options = new FileStreamOptions
        {
            Mode = FileMode.CreateNew,
            Access = FileAccess.ReadWrite,
            Share = FileShare.None,
            Options = FileOptions.Asynchronous | FileOptions.DeleteOnClose,
        };
        if (!OperatingSystem.IsWindows()) options.UnixCreateMode = UnixFileMode.UserRead | UnixFileMode.UserWrite;
        return new FileStream(Path.Combine(Path.GetTempPath(), "cellbridge-save-" + Guid.NewGuid().ToString("N") + ".tmp"), options);
    }

    private static bool TryResolveLastModifiedTime(IReadOnlyDictionary<string, string> attributes, DateTime fallback,
        out DateTime modifiedUtc)
    {
        modifiedUtc = fallback;
        if (!attributes.ContainsKey("LastModifiedTime")) return true;
        return CellSubRequestDataValidation.TryGetLastModifiedTime(attributes, out modifiedUtc);
    }

    private static bool MatchesEtag(IReadOnlyDictionary<string, string> attributes, DocumentHead state) =>
        !attributes.TryGetValue("Etag", out string? supplied) || string.Equals(supplied, state.Etag, StringComparison.Ordinal);
}
