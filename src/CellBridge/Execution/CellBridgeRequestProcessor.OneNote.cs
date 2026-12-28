using System.Collections.Immutable;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Logging;

namespace CellBridge.AspNetCore;

public sealed partial class CellBridgeRequestProcessor
{
    // OneNote creates an empty section with one coalesced PutChanges. The separate
    // expected index explicitly requires the manifest and both cells to be absent.
    // A folder listing, a query or a failed resource-ID lookup never creates a file.
    private async ValueTask<bool> TryPublishNewSectionAsync(FssHttpRequest file, FssHttpResponse response,
        CellBridgeActor actor, Uri origin, string publicBase, string mount, ILogger log,
        ImmutableArray<AcceptedSave>.Builder accepted, CancellationToken ct)
    {
        if (!actor.CanCreate || actor.AccessLimit is not null || !service.UsesStoredGrants ||
            file.UseResourceId || file.ResourceId is not null ||
            file.SubRequests is not [{ Type: SubRequestType.Cell, DependsOn: null } sub] ||
            !CellSubRequestDataValidation.TryGetBoolean(sub.SubRequestDataAttributes, "Coalesce", out var coalesce) || !coalesce ||
            !file.Url.EndsWith(".one", StringComparison.OrdinalIgnoreCase) ||
            file.RequestAttributes.Keys.Any(k =>
                k is not ("UserAgentClient" or "UserAgentPlatform" or "Build" or "MetaData" or "ClientIsMipTrusted")) ||
            !Uri.TryCreate(file.Url, UriKind.Absolute, out var uri) || uri.Scheme != Uri.UriSchemeHttps ||
            !string.Equals(uri.Authority, origin.Authority, StringComparison.OrdinalIgnoreCase) ||
            origin.Scheme != uri.Scheme || uri.Query.Length != 0 || uri.Fragment.Length != 0 ||
            !DocumentUrlPaths.TryDecode(file.Url, out var path) || !DocumentUrlPaths.StripMount(ref path, mount) ||
            path.LastIndexOf('/') < 1)
            return false;

        var attributes = sub.SubRequestDataAttributes;
        if (attributes.Keys.Any(k => k is not ("BinaryDataSize" or "Coalesce" or "IncludeHref" or "PartitionID")) ||
            !TryResolvePartition(sub, out var kind) || kind != DocumentPartitionKind.FileContents ||
            !attributes.TryGetValue("BinaryDataSize", out var size) ||
            !CellSubRequestDataValidation.TryParseXmlInt64(size, out long length) ||
            length <= 0 || length > service.Provider.Limits.MaxDocumentBytes)
            return false;

        var request = sub.SubRequestDataBinaryMemory is { } bytes
            ? bytes.Length == length ? TryDecodeFsshttpbBinary(bytes, log) : null
            : TryDecodeInlineFsshttpbPayload(sub, length, log);
        if (request is not { HashOptions: null, DataElementPackage: { } package, SubRequests:
                [{ RequestType: RequestTypes.PutChanges, Data: PutChangesSubRequestData } operation] } ||
            request.TryGetValidationError(out _, out _) || !CellPartitionSelector.MatchesTarget(operation, kind))
            return false;

        CellExecution? result;
        try { result = await service.PublishNewSectionAsync(path, actor, operation, package, ct); }
        catch (StorageQuotaExceededException ex)
        {
            log.LogWarning("OneNote section creation exceeded the {Budget} limit", ex.Budget);
            response.ErrorCode = "FileNotExistsOrCannotBeCreated";
            response.ErrorMessage = "The new section exceeds the storage limit.";
            return true;
        }
        if (result is null) return false;
        accepted.AddRange(result.AcceptedSaves);
        var reply = new FssHttpSubResponse
        {
            Type = SubRequestType.Cell, SubRequestToken = sub.SubRequestToken, ErrorCode = "Success", HResult = "0",
        };
        reply.SetBinaryResponse(result.Response);
        response.ResourceId = result.State.ResourceId.ToString("N");
        response.Url = DocumentRequestResolver.CanonicalUrl(result.State, publicBase);
        response.IntervalOverride = 0;
        response.SubResponses.Add(reply);
        return true;
    }
}
