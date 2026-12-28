using System.Collections.Immutable;
using System.Text;
using System.Xml;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Protocol response and accepted save receipts produced while executing a parsed SOAP request.</summary>
public sealed record CellStorageExecution(CellStorageResponse Response, ImmutableArray<AcceptedSave> AcceptedSaves)
{
    /// <summary>Cancellation stopped the request after an established save. The response is incomplete.</summary>
    public bool IsCancelled { get; init; }
}

/// <summary>Executes parsed MS-FSSHTTP requests without an HTTP endpoint or transport dependency.</summary>
public sealed partial class CellBridgeRequestProcessor(CellBridgeDocumentService service,
    ILogger<CellBridgeRequestProcessor>? logger = null, CellBridgeOptions? options = null,
    IOfficeRealTimePropertiesProvider? realTimeProperties = null,
    IOfficeCollaborationPropertiesProvider? collaborationProperties = null)
{
    /// <summary>Executes requests against existing documents, checking permissions and dependencies before saving changes.</summary>
    public Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request, string publicOrigin,
        CellBridgeActor actor, CancellationToken cancellationToken = default) =>
        ExecuteAsync(request, publicOrigin, actor, cancellationToken, "");

    /// <summary>Executes using application-relative state paths beneath a decoded HTTP mount path.</summary>
    public Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request, string publicOrigin,
        CellBridgeActor actor, CancellationToken cancellationToken, string applicationPathBase) =>
        ExecuteAsync(request, publicOrigin, actor, cancellationToken, applicationPathBase, null, allowOfficeCollaboration: true);

    internal async Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request, string publicOrigin,
        CellBridgeActor actor, CancellationToken cancellationToken, string applicationPathBase, QueryResponseSpool? querySpool,
        bool allowOfficeCollaboration = false)
    {
        ArgumentNullException.ThrowIfNull(request);
        ArgumentNullException.ThrowIfNull(actor);
        var expectedPackage = request.ExpectedPackage;
        var expectedHostPackage = request.ExpectedHostPackage;
        if (!Uri.TryCreate(publicOrigin, UriKind.Absolute, out var origin) ||
            origin.Scheme is not ("http" or "https") || origin.UserInfo.Length != 0 ||
            origin.Query.Length != 0 || origin.Fragment.Length != 0 || origin.AbsolutePath != "/" ||
            publicOrigin != publicOrigin.Trim() || publicOrigin.Contains('\\') ||
            (publicOrigin.IndexOf('/', publicOrigin.IndexOf("://", StringComparison.Ordinal) + 3) is var slash &&
                slash >= 0 && slash != publicOrigin.Length - 1))
            throw new ArgumentException("An HTTP(S) origin without credentials, path, query or fragment is required.", nameof(publicOrigin));
        var publicBase = publicOrigin.TrimEnd('/') + DocumentUrlPaths.ValidateMount(applicationPathBase);
        var ocsProperties = options?.EnableExperimentalOfficeCollaboration == true && allowOfficeCollaboration &&
            origin.Scheme == "https" ? collaborationProperties : null;
        var log = logger ?? NullLogger<CellBridgeRequestProcessor>.Instance;
        var accepted = ImmutableArray.CreateBuilder<AcceptedSave>();
        bool hasAcceptedSave = false;
        FssHttpResponse? currentResponse = null;
        var files = querySpool is null ? null : new List<(Guid Id, string RequestUrl, FssHttpResponse Response)>();
        // WebUrl must be same-origin with the request ([MS-FSSHTTP] 2.2.3.6).
        var response = new CellStorageResponse
        {
            // SharePoint answers Word's 2.2 request with the highest response
            // revision it supports. The captured editable session uses 2.3.
            Version = request.Version,
            MinorVersion = request.Version == 2 ? 3u : request.MinorVersion,
            SoapNamespace = request.SoapNamespace,
            WebUrl = publicBase,
        };

        if (request.Version != 2 || request.MinorVersion > ushort.MaxValue)
        {
            response.Version = 2;
            response.MinorVersion = 0;
            response.VersionErrorCode = "IncompatibleVersion";
            response.VersionErrorMessage = "The requested MS-FSSHTTP version is not supported.";
            return new(response, []);
        }

        if (Preflight(request) is { } structuralError)
        {
            response.Responses.Add(structuralError);
            return new(response, []);
        }

        try
        {
            foreach (var fileRequest in request.Requests)
            {
                var fileResponse = new FssHttpResponse
                {
                    Url = fileRequest.Url, RequestToken = fileRequest.RequestToken,
                };
                currentResponse = fileResponse;
                response.Responses.Add(fileResponse);
                cancellationToken.ThrowIfCancellationRequested();
                // The OneNote client explicitly publishes a new, empty section with a
                // coalesced, create-only Put. Ordinary SOAP resolution never creates a file.
                if (options?.EnableOneNoteDiscovery == true && expectedPackage is null && request.Requests.Count == 1 &&
                    await TryPublishNewSectionAsync(fileRequest, fileResponse, actor, origin, publicBase,
                        applicationPathBase, log, accepted, cancellationToken))
                    continue;

                var initial = await service.LookupAsync(fileRequest, cancellationToken, applicationPathBase);
                var doc = initial;
                if (doc is null)
                {
                    fileResponse.ErrorCode = "FileNotExistsOrCannotBeCreated";
                    fileResponse.ErrorMessage = "The requested file does not exist and cannot be created by this operation.";
                    continue;
                }

                // Every subrequest, including lock release, targets the resolved file.
                var fileActor = await service.AuthorizeActorAsync(actor, initial!, DocumentAccess.Read, cancellationToken, fresh: true);
                var currentIdentity = await service.RevalidateAfterAuthorizationAsync(initial!, cancellationToken);
                var canRead = currentIdentity is not null && service.Access(fileActor, currentIdentity).HasFlag(DocumentAccess.Read);
                if (currentIdentity is not null) doc = currentIdentity;
                files?.Add((doc.ResourceId, fileRequest.Url, fileResponse));
                fileResponse.Url = canRead ? DocumentRequestResolver.CanonicalUrl(doc, publicBase) : fileRequest.Url;
                fileResponse.IntervalOverride = 0;
                fileResponse.ResourceId = canRead ? doc.ResourceId.ToString("N") : null;
                // Ordinary ACL failures belong to the operation responses below.
                // MS-FSSHTTP 2.2.3.5 reserves Response.ErrorCode for its listed
                // request-level conditions and unhandled subrequest exceptions.

                // Only an isolated Cell or control operation can supply both the
                // initial selection and the final identity. A batch can rename the
                // file or cross a separate publication or authorization boundary.
                var singleOperation = service.UsesStoredGrants && request.Requests.Count == 1 && fileRequest.SubRequests.Count == 1;
                DocumentHead? executedHead = null;
                foreach (var subRequest in fileRequest.SubRequests)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var subResponse = new FssHttpSubResponse
                    {
                        Type = subRequest.Type,
                        SubRequestToken = subRequest.SubRequestToken,
                        ErrorCode = "Success",
                        HResult = "0",
                    };

                    try
                    {
                        // Cell payloads admit each binary suboperation independently. Other outer
                        // subrequests admit once and pass the internal actor to nested helpers.
                        var operationActor = subRequest.Type == SubRequestType.Cell ? fileActor :
                            await service.AuthorizeResourceActorAsync(actor, doc.ResourceId,
                                CellBridgeAuthorization.RequiredAccess(subRequest), cancellationToken, fresh: true);
                        if (FssHttpDependencies.Error(subRequest, fileResponse.SubResponses, fileRequest.SubRequests) is { } dependencyError)
                        {
                            subResponse.ErrorCode = dependencyError;
                            subResponse.HResult = "2147500037";
                            subResponse.EmitEmptySubResponseData = true;
                        }
                        else if (initial!.LifecycleGeneration > 1 &&
                            !(fileRequest.UseResourceId && Guid.TryParse(fileRequest.ResourceId, out var requestedId) && requestedId == initial.ResourceId) &&
                            (subRequest.Type == SubRequestType.Cell || CellBridgeAuthorization.RequiredAccess(subRequest).HasFlag(DocumentAccess.Write)))
                        {
                            subResponse.ErrorCode = "InvalidCoauthSession";
                            subResponse.HResult = "2147500037";
                        }
                        else if (subRequest.Type == SubRequestType.Cell)
                        {
                            var cell = await HandleCellSubRequest(service, doc.ResourceId, subRequest, subResponse, log,
                                operationActor, accepted, expectedPackage, expectedHostPackage, cancellationToken, singleOperation ? doc : null,
                                querySpool);
                            executedHead = cell?.State;
                            hasAcceptedSave |= cell?.HasAcceptedSave ?? false;
                            if (cell?.IsCancelled == true)
                            {
                                fileResponse.SubResponses.Add(subResponse);
                                return Cancelled();
                            }
                        }
                        else if (OuterDocumentOperations.Handles(subRequest.Type))
                            await OuterDocumentOperations.ExecuteAsync(service, doc.ResourceId, subRequest, subResponse,
                                publicBase, operationActor, cancellationToken, options?.DocumentLibrary(publicBase),
                                realTimeProperties, ocsProperties);
                        else
                        {
                            // A status request in this batch must not acknowledge a newer browser save.
                            var result = await service.ExecuteControlAsync(doc.ResourceId, subRequest, operationActor,
                                cancellationToken, (doc.LifecycleGeneration, doc.LatestRevisionNumber));
                            executedHead = result.Current.Head;
                            if (result.Response is { } controlResponse) subResponse = controlResponse;
                            else if (result.ErrorCode is { } error)
                            {
                                subResponse.ErrorCode = error;
                                if (error == "FileUnauthorizedAccess") subResponse.HResult = CellBridgeAuthorization.AccessDeniedHResult.ToString();
                            }
                        }
                    }
                    catch (Exception ex) when (ex is IOException or InvalidOperationException or KeyNotFoundException ||
                        ex is (UnauthorizedAccessException or InvalidDataException) && subRequest.Type == SubRequestType.Cell &&
                        querySpool?.ObservedQueries.ContainsKey(doc.ResourceId) == true)
                    {
                        if (ex is AcceptedSaveException partial) accepted.AddRange(partial.AcceptedSaves);
                        log.LogError(ex, "Storage operation failed for resource {ResourceId}", doc.ResourceId);
                        subResponse = new FssHttpSubResponse
                        {
                            Type = subRequest.Type,
                            SubRequestToken = subRequest.SubRequestToken,
                            ErrorCode = "CellRequestFail",
                            ErrorMessage = "The server could not complete the Cell request.",
                            HResult = "2147500037",
                        };
                    }

                    if (subRequest.Type == SubRequestType.FileOperation)
                    {
                        log.LogInformation("File operation {Operation} completed with {ErrorCode}; exclusive lock ID supplied {ExclusiveLockIdSupplied}",
                            subRequest.SubRequestDataAttributes.GetValueOrDefault("FileOperation") ?? "missing",
                            subResponse.ErrorCode,
                            subRequest.SubRequestDataAttributes.ContainsKey("ExclusiveLockID"));
                    }

                    fileResponse.SubResponses.Add(subResponse);
                    cancellationToken.ThrowIfCancellationRequested();
                }

                var latest = singleOperation && executedHead is not null ? executedHead
                    : await service.Provider.Documents.FindAsync(new DocumentIdentity.Resource(doc.ResourceId), cancellationToken);
                if (latest is not null && (!canRead || latest.Path != doc.Path) && service.Access(fileActor, latest).HasFlag(DocumentAccess.Read))
                    fileResponse.Url = DocumentRequestResolver.CanonicalUrl(latest, publicBase);
            }

            if (querySpool is not null)
            {
                await querySpool.FlushAsync(cancellationToken);
                // Later subrequests can perform more storage reads, including
                // ones that failed. Recheck all staged query resources after them.
                var denied = new HashSet<Guid>();
                foreach (var (id, observed) in querySpool.ObservedQueries)
                {
                    if (!await service.RevalidateDocumentReadAsync(actor, observed, cancellationToken))
                        denied.Add(id);
                }
                foreach (var (id, requestUrl, file) in files!)
                {
                    if (!denied.Contains(id)) continue;
                    file.Url = requestUrl;
                    file.ResourceId = null;
                    for (int i = 0; i < file.SubResponses.Count; i++)
                    {
                        var sub = file.SubResponses[i];
                        file.SubResponses[i] = new()
                        {
                            Type = sub.Type, SubRequestToken = sub.SubRequestToken,
                            ErrorCode = "FileUnauthorizedAccess",
                            HResult = CellBridgeAuthorization.AccessDeniedHResult.ToString(),
                        };
                    }
                }
            }
            cancellationToken.ThrowIfCancellationRequested();
            return new(response, accepted.ToImmutable());
        }
        catch (OperationCanceledException) when ((hasAcceptedSave || accepted.Count != 0) && cancellationToken.IsCancellationRequested)
        {
            return Cancelled();
        }
        catch (Exception ex) when (accepted.Count != 0 && AcceptedSaveException.CanWrap(ex))
        {
            throw AcceptedSaveException.Wrap(accepted.ToImmutable(), ex);
        }

        CellStorageExecution Cancelled()
        {
            if (currentResponse is not null)
            {
                currentResponse.ErrorCode = "SubRequestFail";
                currentResponse.ErrorMessage = "The request was cancelled before completion.";
            }
            return new(response, accepted.ToImmutable()) { IsCancelled = true };
        }
    }

    private static FssHttpResponse RequestError(FssHttpRequest request, string code, string message)
    {
        var response = new FssHttpResponse
        {
            Url = request.Url,
            RequestToken = request.RequestToken,
            ErrorCode = code,
            ErrorMessage = message,
        };
        foreach (var subRequest in request.SubRequests)
            response.SubResponses.Add(new()
            {
                Type = subRequest.Type,
                SubRequestToken = subRequest.SubRequestToken,
                ErrorCode = code,
                HResult = "2147942487",
            });
        return response;
    }

    private static FssHttpResponse? Preflight(CellStorageRequest request)
    {
        var requestTokens = new HashSet<ulong>();
        foreach (var fileRequest in request.Requests)
        {
            if (string.IsNullOrEmpty(fileRequest.Url) || fileRequest.RequestToken > uint.MaxValue ||
                !requestTokens.Add(fileRequest.RequestToken) || fileRequest.SubRequests.Count == 0)
                return RequestError(fileRequest, "InvalidArgument",
                    "The request URL, token, or subrequest collection is invalid.");
            var subRequestTokens = new HashSet<ulong>();
            foreach (var subRequest in fileRequest.SubRequests)
            {
                if (ValidateSubRequest(subRequest, subRequestTokens) is { } error)
                    return RequestError(fileRequest, error, "The subrequest structure or scalar attributes are invalid.");
            }
        }
        return null;
    }

    private static string? ValidateSubRequest(FssHttpSubRequest request, HashSet<ulong> seenTokens)
    {
        if (request.SubRequestToken is not { } token || token > uint.MaxValue)
            return "InvalidArgument";
        if (!seenTokens.Add(token)) return "InvalidRequestDependencyType";
        if ((request.DependsOn is null) != (request.DependencyType is null) || request.DependsOn > uint.MaxValue ||
            request.DependsOn == token || request.DependencyType is not null and not
                ("OnExecute" or "OnSuccess" or "OnFail" or "OnNotSupported" or "OnSuccessOrNotSupported"))
            return "InvalidRequestDependencyType";
        if (!Enum.IsDefined(request.Type)) return "InvalidSubRequest";

        bool hasData = request.HasSubRequestDataElement || request.SubRequestDataBinaryMemory is not null ||
            request.SubRequestDataAttributes.Count != 0;
        if (!CellStorageRequestParser.AllowsSubRequestData(request.Type))
            return hasData ? "InvalidArgument" : null;
        if (request.Type != SubRequestType.Cell && !hasData) return "InvalidArgument";
        if (request.Type == SubRequestType.Cell && hasData &&
            !CellSubRequestDataValidation.TryValidate(request.SubRequestDataAttributes,
                requireBinaryDataSize: true, out _)) return "InvalidArgument";
        return null;
    }

    /// <summary>
    /// Handles a Cell subrequest: decodes the FSSHTTPB binary payload from the
    /// SubRequestData and produces the matching binary response.
    ///
    /// Word's Cell subrequest flow is: QueryAccess → QueryChanges (download) →
    /// PutChanges (upload). We answer QueryAccess with access granted and
    /// QueryChanges with a full data element graph carrying the file content.
    /// </summary>
    static async Task<CellExecution?> HandleCellSubRequest(
        CellBridgeDocumentService service,
        Guid resourceId,
        FssHttpSubRequest subRequest,
        FssHttpSubResponse subResponse,
        ILogger log, CellBridgeActor actor, ImmutableArray<AcceptedSave>.Builder accepted,
        DocumentPackage? expectedPackage, DocumentPackage? expectedHostPackage, CancellationToken cancellationToken, DocumentHead? resolved,
        QueryResponseSpool? querySpool)
    {

        if (!TryResolvePartition(subRequest, out var partitionKind))
        {
            subResponse.ErrorCode = "InvalidArgument";
            subResponse.HResult = "2147942487";
            log.LogWarning("Unsupported Cell partition: token={Token} partitionId={PartitionId}",
                subRequest.SubRequestToken,
                subRequest.SubRequestDataAttributes.GetValueOrDefault("PartitionID", "<default>"));
            return null;
        }

        bool hasPayload = subRequest.SubRequestDataBinaryMemory is not null || subRequest.HasSubRequestDataElement ||
            subRequest.SubRequestDataAttributes.ContainsKey("IncludeHref");
        if (!hasPayload)
        {
            subResponse.EmitEmptySubResponseData = true;
            return null;
        }

        if (!subRequest.SubRequestDataAttributes.TryGetValue("BinaryDataSize", out var binarySizeText) ||
            !CellSubRequestDataValidation.TryParseXmlInt64(binarySizeText, out long declaredSize) || declaredSize < 1)
        {
            subResponse.ErrorCode = "InvalidArgument";
            subResponse.HResult = "2147942487";
            return null;
        }
        FsshttpbCellRequest? fsshttpbRequest = null;
        if (subRequest.SubRequestDataBinaryMemory is { } binary)
        {
            if (binary.Length != declaredSize)
            {
                subResponse.ErrorCode = "InvalidArgument";
                subResponse.HResult = "2147942487";
                return null;
            }
            fsshttpbRequest = TryDecodeFsshttpbBinary(binary, log);
        }

        fsshttpbRequest ??= TryDecodeInlineFsshttpbPayload(subRequest, declaredSize, log);

        if (fsshttpbRequest is null)
        {
            subResponse.ErrorCode = "CellRequestFail";
            subResponse.HResult = "2147500037";
            var invalid = new FsshttpbResponse
            {
                Status = true,
                Error = new ResponseError(ErrorType.Cell, (ulong)CellErrorCode.RequestStreamSchemaError,
                    "The binary Cell request is malformed."),
            };
            subResponse.SetBinaryResponse(invalid);
            return null;
        }
        // DataElement.Deserialize detached each payload from the caller's SOAP/MTOM
        // bytes. The decoded graph stays private to this operation, including retries.
        var execution = await service.ExecuteAsync(resourceId, partitionKind, fsshttpbRequest,
            subRequest.SubRequestDataAttributes, actor, expectedPackage, cancellationToken, resolved, ownsPackage: true,
            querySpool: querySpool, expectedHostPackage: expectedHostPackage);
        accepted.AddRange(execution.AcceptedSaves);
        if (execution.IsCancelled)
        {
            subResponse.ErrorCode = "CellRequestFail";
            subResponse.HResult = "2147943395"; // HRESULT_FROM_WIN32(ERROR_OPERATION_ABORTED).
            subResponse.ErrorMessage = "The request was cancelled before completion.";
        }
        if (execution.LockError is not null)
        {
            subResponse.ErrorCode = execution.LockError;
            return execution;
        }
        var fsshttpbResponse = execution.Response;
        if (service.ExecutionAccess(actor, execution).HasFlag(DocumentAccess.Read) &&
            CellSubRequestDataValidation.TryGetBoolean(subRequest.SubRequestDataAttributes, "GetFileProps", out bool getFileProps) && getFileProps)
        {
            subResponse.SubResponseDataAttributes["Etag"] = execution.State.Etag;
            subResponse.SubResponseDataAttributes["CreateTime"] = execution.State.CreatedUtc.ToFileTimeUtc().ToString();
            subResponse.SubResponseDataAttributes["LastModifiedTime"] = execution.State.ModifiedUtc.ToFileTimeUtc().ToString();
            subResponse.SubResponseDataAttributes["ModifiedBy"] = execution.State.Security.ModifiedBy?.Login ?? "unknown";
        }
        if (querySpool?.PrepareAttachment(fsshttpbResponse, cancellationToken) is { } attachment)
            subResponse.SetStreamedBinaryResponse(fsshttpbResponse, attachment);
        else
            subResponse.SetBinaryResponse(fsshttpbResponse);
        var length = subResponse.BinaryLength;
        if (!(querySpool?.ObservedQueries.ContainsKey(resourceId) ?? false) &&
            log.IsEnabled(LogLevel.Debug) && length <= 64 * 1024)
        {
            var inspection = FsshttpbResponseInspector.Inspect(
                fsshttpbResponse.ToByteArray(FsshttpbSerializationProfile.SharePoint13_11));
            log.LogDebug(
                "Cell response dump token={Token} partition={Partition}:{NewLine}{Dump}",
                subRequest.SubRequestToken,
                partitionKind,
                Environment.NewLine,
                inspection.ToCanonicalText());
        }
        log.LogInformation("Cell response token={Token} partition={Partition} bytes={Bytes} elements={Elements}",
            subRequest.SubRequestToken, partitionKind, length, fsshttpbResponse.DataElementPackage?.DataElements.Count ?? 0);
        return execution;
    }

    /// <summary>Maps a SOAP Cell selector to the corresponding FSSHTTPB partition.</summary>
    static bool TryResolvePartition(FssHttpSubRequest subRequest, out DocumentPartitionKind partitionKind)
    {
        return CellPartitionSelector.TryResolve(subRequest.SubRequestDataAttributes, out partitionKind);
    }

    /// <summary>
    /// Handles the SOAP EditorsTable operations that maintain the state returned
    /// by the binary editors-table partition. [MS-FSSHTTP] section 3.1.4.8.
    /// Successful responses contain an empty SubResponseData element; all input
    /// validation failures are returned as protocol errors without that element.
    /// </summary>
    static void HandleEditorsTableSubRequest(
        CellBridgeActor actor,
        StoredDocument doc,
        FssHttpSubRequest subRequest,
        FssHttpSubResponse subResponse,
        ILogger log)
    {
        var attrs = subRequest.SubRequestDataAttributes;
        string requestType = attrs.GetValueOrDefault("EditorsTableRequestType", string.Empty);
        if (requestType.Length == 0 ||
            !attrs.TryGetValue("ClientID", out var clientIdText) ||
            !Guid.TryParse(clientIdText, out var clientId))
        {
            subResponse.ErrorCode = "InvalidArgument";
            subResponse.EmitEmptySubResponseData = false;
            return;
        }

        switch (requestType)
        {
            case "JoinEditingSession":
                if (!TryParseEditorsTimeout(attrs, out var joinTimeout) ||
                    !TryParseXmlBoolean(attrs, "AsEditor", out var joinAsEditor))
                {
                    subResponse.ErrorCode = "InvalidArgument";
                    return;
                }

                doc.JoinEditingSession(clientId, joinTimeout, joinAsEditor, actor.Identity.Login, actor.Identity);
                log.LogInformation("EditorsTable join: client={Client} asEditor={AsEditor} timeout={Timeout} editors={Count}",
                    clientId, joinAsEditor, joinTimeout, doc.Sessions.Count);
                break;

            case "LeaveEditingSession":
                // Leave is intentionally idempotent. SharePoint treats a stale
                // leave as successful, which also makes retries safe for Word.
                doc.LeaveSession(clientId);
                log.LogInformation("EditorsTable leave: client={Client} editors={Count}",
                    clientId, doc.Sessions.Count);
                break;

            case "RefreshEditingSession":
                if (!TryParseEditorsTimeout(attrs, out var refreshTimeout) ||
                    !TryParseXmlBoolean(attrs, "AsEditor", out var refreshAsEditor))
                {
                    subResponse.ErrorCode = "InvalidArgument";
                    return;
                }

                if (!doc.RefreshEditingSession(clientId, refreshTimeout, refreshAsEditor))
                {
                    subResponse.ErrorCode = "EditorClientIdNotFound";
                    return;
                }

                log.LogInformation("EditorsTable refresh: client={Client} timeout={Timeout} editors={Count}",
                    clientId, refreshTimeout, doc.Sessions.Count);
                break;

            case "UpdateEditorMetadata":
                if (!TryGetEditorMetadataKey(attrs, out var updateKey) ||
                    !TryGetEditorMetadataValue(subRequest, out var updateValue))
                {
                    subResponse.ErrorCode = "InvalidArgument";
                    return;
                }

                lock (doc)
                {
                    var updateSession = doc.GetSession(clientId);
                    if (updateSession is null)
                    {
                        subResponse.ErrorCode = "EditorClientIdNotFound";
                        return;
                    }

                    // Check and update atomically when clients send parallel requests.
                    if (!updateSession.Metadata.ContainsKey(updateKey) && updateSession.Metadata.Count >= 4)
                    {
                        subResponse.ErrorCode = "EditorMetadataQuotaReached";
                        return;
                    }

                    doc.UpdateEditorMetadata(clientId, updateKey, updateValue);
                }
                log.LogInformation("EditorsTable metadata update: client={Client} key={Key} bytes={Bytes}",
                    clientId, updateKey, updateValue.Length);
                break;

            case "RemoveEditorMetadata":
                if (!TryGetEditorMetadataKey(attrs, out var removeKey))
                {
                    subResponse.ErrorCode = "InvalidArgument";
                    return;
                }

                if (!doc.RemoveEditorMetadata(clientId, removeKey))
                {
                    subResponse.ErrorCode = "EditorClientIdNotFound";
                    return;
                }

                log.LogInformation("EditorsTable metadata remove: client={Client} key={Key}",
                    clientId, removeKey);
                break;

            default:
                subResponse.ErrorCode = "InvalidSubRequest";
                return;
        }

        subResponse.ErrorCode = "Success";
        subResponse.EmitEmptySubResponseData = true;
    }

    static bool TryParseEditorsTimeout(
        IReadOnlyDictionary<string, string> attrs,
        out int timeoutSeconds)
    {
        timeoutSeconds = 0;
        if (!attrs.TryGetValue("Timeout", out var timeoutText) ||
            !CellSubRequestDataValidation.TryParseXmlInt64(timeoutText, out long requested) ||
            requested < 60 || requested > 120000)
        {
            return false;
        }

        // The specification permits 60..3600 as an input range but requires the
        // server to replace it with its implementation default. Use 3600.
        timeoutSeconds = requested < 3600 ? 3600 : (int)requested;
        return true;
    }

    static bool TryParseXmlBoolean(
        IReadOnlyDictionary<string, string> attrs,
        string name,
        out bool value)
    {
        value = false;
        if (!attrs.TryGetValue(name, out var text))
        {
            return false;
        }

        return CellSubRequestDataValidation.TryParseXmlBoolean(text, out value);
    }

    static bool TryGetEditorMetadataKey(
        IReadOnlyDictionary<string, string> attrs,
        out string key)
    {
        key = string.Empty;
        if (!attrs.TryGetValue("Key", out var supplied) || string.IsNullOrEmpty(supplied))
        {
            return false;
        }

        if (Encoding.UTF8.GetByteCount(supplied) > 64)
        {
            return false;
        }

        try
        {
            if (System.Xml.XmlConvert.VerifyName(supplied) != supplied)
            {
                return false;
            }
        }
        catch (System.Xml.XmlException)
        {
            return false;
        }

        key = supplied;
        return true;
    }

    static bool TryGetEditorMetadataValue(FssHttpSubRequest subRequest, out byte[] value)
    {
        value = Array.Empty<byte>();
        string? text;
        try
        {
            text = subRequest.ReadSubRequestDataText();
        }
        catch (XmlException)
        {
            return false;
        }

        // Value is represented as base64 text by the SOAP schema. Accepting the
        // Value attribute as well keeps the handler compatible with clients that
        // materialize the optional attribute instead of element text.
        if (subRequest.SubRequestDataAttributes.TryGetValue("Value", out var valueAttribute))
        {
            text = valueAttribute;
        }

        Span<byte> decoded = stackalloc byte[1024];
        if (text is null || !Convert.TryFromBase64Chars(text.AsSpan().Trim(), decoded, out int length))
            return false;
        value = decoded[..length].ToArray();
        return true;
    }

    /// <summary>
    /// Attempts to decode the base64 FSSHTTPB payload from SubRequestData text.
    /// Returns null when no payload is present or it cannot be decoded.
    /// </summary>
    static FsshttpbCellRequest? TryDecodeInlineFsshttpbPayload(FssHttpSubRequest subRequest, long declaredSize, ILogger log)
    {
        string? text;
        try
        {
            text = subRequest.ReadSubRequestDataText();
        }
        catch (XmlException ex)
        {
            log.LogWarning(ex, "Inline FSSHTTPB payload decode failed");
            return null;
        }

        ReadOnlySpan<char> encoded = text.AsSpan().Trim();
        // A declared size can be arbitrarily large. Bound the allocation by the actual text.
        if (declaredSize > encoded.Length / 4 * 3)
            return null;
        byte[] bytes = new byte[(int)declaredSize];
        if (!Convert.TryFromBase64Chars(encoded, bytes, out int length))
        {
            log.LogWarning("Inline FSSHTTPB payload is invalid or exceeds BinaryDataSize");
            return null;
        }
        return length == bytes.Length ? TryDecodeFsshttpbBinary(bytes, log) : null;
    }

    static FsshttpbCellRequest? TryDecodeFsshttpbBinary(ReadOnlyMemory<byte> payload, ILogger log)
    {
        try
        {
            var reader = new BinaryReaderEx(payload);
            var request = FsshttpbCellRequest.Deserialize(reader);
            if (reader.Remaining != 0)
                throw new InvalidDataException($"FSSHTTPB request has {reader.Remaining} trailing bytes.");
            return request;
        }
        catch (Exception ex) when (ex is InvalidDataException or EndOfStreamException or ArgumentException)
        {
            log.LogWarning(ex, "Binary FSSHTTPB payload decode failed ({Length} bytes)", payload.Length);
            return null;
        }
    }

    /// <summary>
    /// Handles a Coauth subrequest (join/exit/refresh coauthoring session, etc.).
    /// [MS-FSSHTTP] sections 2.3.1.5, 2.3.1.6, 2.3.3.3.
    /// </summary>
    static void HandleCoauthSubRequest(
        StoredDocument doc,
        FssHttpSubRequest subRequest,
        FssHttpSubResponse subResponse,
        ILogger log)
    {
        var result = FssHttpLockCoordinator.For(doc)
            .ApplyCoauthSession(doc, subRequest, subResponse);
        log.LogInformation("Coauth operation {Operation} for {Url}: result={Result} editors={Count}",
            subRequest.SubRequestDataAttributes.GetValueOrDefault("CoauthRequestType", "<missing>"),
            doc.Url, result, doc.Sessions.Count);
    }

    /// <summary>
    /// Handles a SchemaLock subrequest: grants a shared schema lock.
    /// [MS-FSSHTTP] section 2.3.1.13.
    /// </summary>
    static void HandleSchemaLockSubRequest(
        StoredDocument doc,
        FssHttpSubRequest subRequest,
        FssHttpSubResponse subResponse,
        ILogger log)
    {
        var result = FssHttpLockCoordinator.For(doc)
            .ApplySchemaLock(subRequest, subResponse);
        log.LogInformation("SchemaLock operation {Operation} for {Url}: result={Result}",
            subRequest.SubRequestDataAttributes.GetValueOrDefault("SchemaLockRequestType", "<missing>"),
            doc.Url, result);
    }

    internal static void ApplyMetadata(StoredDocument doc,
        FssHttpSubRequest subRequest, FssHttpSubResponse subResponse, ILogger log, string publicOrigin, CellBridgeActor actor)
    {
        switch (subRequest.Type)
        {
            case SubRequestType.Cell:
                throw new InvalidOperationException("Cell execution is handled asynchronously.");

            case SubRequestType.Coauth:
                HandleCoauthSubRequest(doc, subRequest, subResponse, log);
                break;

            case SubRequestType.SchemaLock:
                HandleSchemaLockSubRequest(doc, subRequest, subResponse, log);
                break;

            case SubRequestType.WhoAmI:
                subResponse.SubResponseDataAttributes["UserName"] = actor.Identity.DisplayName;
                subResponse.SubResponseDataAttributes["UserLogin"] = actor.Identity.Login;
                if (!string.IsNullOrWhiteSpace(actor.Identity.EmailAddress))
                    subResponse.SubResponseDataAttributes["UserEmailAddress"] = actor.Identity.EmailAddress;
                if (!string.IsNullOrWhiteSpace(actor.Identity.SipAddress))
                    subResponse.SubResponseDataAttributes["UserSIPAddress"] = actor.Identity.SipAddress;
                break;

            case SubRequestType.ServerTime:
                subResponse.SubResponseDataAttributes["ServerTime"] =
                    DateTime.UtcNow.Ticks.ToString(System.Globalization.CultureInfo.InvariantCulture);
                break;

            case SubRequestType.GetDocMetaInfo:
                subResponse.SubResponseDataXml = MetadataVersioningResponseBuilder
                    .BuildGetDocMetaInfo(doc).SubResponseDataXml;
                break;

            case SubRequestType.GetVersions:
                // Detached control execution has no host catalog identity or settings page.
                subResponse.ErrorCode = "RequestNotSupported";
                break;

            case SubRequestType.ExclusiveLock:
                FssHttpLockCoordinator.For(doc).ApplyExclusiveLock(subRequest, subResponse);
                break;

            case SubRequestType.LockStatus:
                FssHttpLockCoordinator.For(doc).ApplyLockStatus(subRequest, subResponse);
                break;

            case SubRequestType.AmIAlone:
                FssHttpLockCoordinator.For(doc).ApplyAmIAlone(doc, subRequest, subResponse);
                break;

            case SubRequestType.EditorsTable:
                HandleEditorsTableSubRequest(actor, doc, subRequest, subResponse, log);
                break;

            default:
                // Other subrequest types are not yet implemented; report
                // a protocol error rather than a malformed success.
                subResponse.ErrorCode = "RequestNotSupported";
                break;
        }


    }

}
