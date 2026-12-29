using System.Globalization;
using System.Collections.Immutable;
using System.Xml;
using System.Xml.Linq;
using CellBridge.FssHttp;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

internal static class OuterDocumentOperations
{
    private const string AccessTokenTtl = "DocumentAccessTokenTtl";
    private const string WopiAccessToken = "WopiAccessToken";

    public static bool Handles(SubRequestType type) => type is SubRequestType.GetVersions or
        SubRequestType.Versioning or SubRequestType.FileOperation or SubRequestType.Properties;

    public static async Task ExecuteAsync(CellBridgeDocumentService service, Guid resourceId,
        FssHttpSubRequest request, FssHttpSubResponse response, string origin, CellBridgeActor actor,
        CancellationToken cancellationToken, OfficeDocumentLibrary? library = null,
        IOfficeRealTimePropertiesProvider? realTimeProperties = null,
        IOfficeCollaborationPropertiesProvider? collaborationProperties = null)
    {
        var attributes = request.SubRequestDataAttributes;
        try
        {
            if (request.Type == SubRequestType.Versioning && attributes.GetValueOrDefault("VersioningRequestType") == "RestoreVersion")
            {
                if (!TryVersion(attributes.GetValueOrDefault("Version"), out var number, out var minor))
                { response.ErrorCode = "InvalidArgument"; return; }
                if (minor != 0) { response.ErrorCode = "VersionNotFound"; return; }
                var current = await service.Provider.Documents.FindAsync(new DocumentIdentity.Resource(resourceId), cancellationToken)
                    ?? throw new KeyNotFoundException();
                // SOAP tokens correlate messages; they do not identify retries across requests.
                await service.RestoreRevisionAsync(resourceId, number, current.LatestRevisionNumber,
                    Guid.NewGuid().ToString("N"), actor, attributes, cancellationToken);
                return;
            }
            if (request.Type == SubRequestType.FileOperation)
            {
                if (attributes.GetValueOrDefault("FileOperation") != "Rename")
                { response.ErrorCode = attributes.ContainsKey("FileOperation") ? "RequestNotSupported" : "InvalidArgument"; return; }
                await service.RenameDocumentAsync(resourceId, attributes.GetValueOrDefault("NewFileName") ?? "", actor, attributes, cancellationToken);
                return;
            }
            var state = await service.GetDocumentMetadataAsync(resourceId, actor, cancellationToken);
                switch (request.Type)
                {
                    case SubRequestType.GetVersions:
                        if (library is null) { response.ErrorCode = "RequestNotSupported"; break; }
                        response.SubResponseXml = MetadataVersioningResponseBuilder.BuildGetVersions(await service.ListRevisionsAsync(resourceId, actor, cancellationToken), origin, library).SubResponseXml;
                        break;
                    case SubRequestType.Versioning:
                        if (attributes.GetValueOrDefault("VersioningRequestType") != "GetVersionList")
                        { response.ErrorCode = attributes.ContainsKey("VersioningRequestType") ? "RequestNotSupported" : "InvalidArgument"; break; }
                        response.SubResponseDataXml = BuildVersionListDataXml(
                            await service.ListRevisionsAsync(resourceId, actor, cancellationToken));
                        break;
                    case SubRequestType.Properties:
                        await PropertiesAsync(state, request, response, actor, origin, realTimeProperties,
                            collaborationProperties, cancellationToken);
                        break;
                }

        }
        catch (UnauthorizedAccessException) { response.ErrorCode = "FileUnauthorizedAccess"; response.HResult = "2147942405"; }
        catch (KeyNotFoundException) { response.ErrorCode = request.Type == SubRequestType.Versioning ? "VersionNotFound" : "FileNotExistsOrCannotBeCreated"; }
        catch (ArgumentException) { response.ErrorCode = "InvalidArgument"; }
        catch (NotSupportedException) { response.ErrorCode = "RequestNotSupported"; }
        catch (DocumentOperationLockException ex) { response.ErrorCode = ex.ErrorCode; }
        catch (InvalidOperationException) { response.ErrorCode = "SubRequestFail"; }
    }

    private static string BuildVersionListDataXml(IReadOnlyList<DocumentRevisionRecord> revisions)
    {
        var userIds = new Dictionary<string, int>(StringComparer.Ordinal);
        var userTable = new XElement("UserTable");
        var versions = new XElement("Versions");
        for (var index = 0; index < revisions.Count; index++)
        {
            var revision = revisions[index];
            var author = revision.Author;
            if (!userIds.TryGetValue(author.Subject, out var userId))
            {
                userId = userIds.Count + 1;
                userIds.Add(author.Subject, userId);
                userTable.Add(new XElement("User",
                    new XAttribute("UserId", userId),
                    new XAttribute("UserLogin", author.Login),
                    new XAttribute("UserName", author.DisplayName)));
            }

            versions.Add(new XElement("Version",
                index == 0 ? new XAttribute("IsCurrent", "true") : null,
                new XAttribute("Number", Version(revision.RevisionNumber)),
                new XAttribute("LastModifiedTime", revision.CreatedUtc.ToFileTimeUtc()),
                new XAttribute("UserId", userId)));
        }

        return userTable.ToString(SaveOptions.DisableFormatting) +
            versions.ToString(SaveOptions.DisableFormatting);
    }

    public static string Version(ulong number) => number.ToString(CultureInfo.InvariantCulture) + ".0";
    public static string HistoricalUrl(Guid resourceId, long generation, ulong number, string origin) =>
        origin.TrimEnd('/') + "/_cellbridge/history/" + resourceId.ToString("D") + "/" +
        generation.ToString(CultureInfo.InvariantCulture) + "/" + number.ToString(CultureInfo.InvariantCulture);

    private static bool TryVersion(string? value, out ulong number, out ulong minor)
    {
        number = minor = 0;
        var parts = value?.Split('.');
        if (parts is not { Length: 2 } || parts.Any(p => p.Length == 0 || p.Any(c => c is < '0' or > '9'))) return false;
        _ = ulong.TryParse(parts[0], NumberStyles.None, CultureInfo.InvariantCulture, out number);
        minor = parts[1].Any(c => c != '0') ? 1UL : 0UL;
        return true;
    }

    private static async ValueTask PropertiesAsync(DocumentHead state, FssHttpSubRequest request,
        FssHttpSubResponse response, CellBridgeActor actor, string publicBase,
        IOfficeRealTimePropertiesProvider? realTimeProperties, IOfficeCollaborationPropertiesProvider? collaborationProperties,
        CancellationToken cancellationToken)
    {
        var props = MetadataVersioningResponseBuilder.GetDocumentProperties(state);
        XElement result;
        switch (request.SubRequestDataAttributes.GetValueOrDefault("Properties"))
        {
            case "PropertyEnumerate":
                if (realTimeProperties is not null)
                    foreach (var name in realTimeProperties.PropertyNames) props.TryAdd(name, "");
                if (collaborationProperties is not null &&
                    await collaborationProperties.CanDiscoverAsync(state, actor, publicBase, cancellationToken))
                    foreach (var name in collaborationProperties.PropertyNames) props.TryAdd(name, "");
                result = new("PropertyIds", props.Keys.Select(id => new XElement("PropertyId", new XAttribute("id", id))));
                break;
            case "PropertyGet":
                IReadOnlyList<string>? ids;
                try { ids = request.ReadPropertyIds(); }
                catch (XmlException) { response.ErrorCode = "InvalidArgument"; return; }
                if (ids is null) { response.ErrorCode = "InvalidArgument"; return; }
                if (collaborationProperties is not null && ids.Any(id => (id != AccessTokenTtl || realTimeProperties is null) &&
                    collaborationProperties.PropertyNames.Contains(id, StringComparer.Ordinal)))
                {
                    var extra = await collaborationProperties.GetPropertiesAsync(state, actor, publicBase,
                        ids.Contains(WopiAccessToken, StringComparer.Ordinal), cancellationToken);
                    foreach (var pair in extra)
                        if (collaborationProperties.PropertyNames.Contains(pair.Key, StringComparer.Ordinal))
                            props.TryAdd(pair.Key, pair.Value);
                }
                if (realTimeProperties is not null && ids.Any(id => (id != AccessTokenTtl || !props.ContainsKey(id)) &&
                    realTimeProperties.PropertyNames.Contains(id, StringComparer.Ordinal)))
                {
                    var extra = await realTimeProperties.GetPropertiesAsync(state.ResourceId, actor, publicBase, cancellationToken);
                    foreach (var pair in extra)
                    {
                        if (!realTimeProperties.PropertyNames.Contains(pair.Key, StringComparer.Ordinal)) continue;
                        // Mixed requests share one TTL. Use the deadline that applies to both tickets.
                        if (!props.TryAdd(pair.Key, pair.Value) && pair.Key == AccessTokenTtl &&
                            long.TryParse(pair.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var rtcExpiry) &&
                            long.TryParse(props[AccessTokenTtl], NumberStyles.None, CultureInfo.InvariantCulture, out var ocsExpiry) &&
                            rtcExpiry < ocsExpiry)
                            props[AccessTokenTtl] = pair.Value;
                    }
                }
                result = new("PropertyValues", ids.Where(props.ContainsKey)
                    .Select(id => new XElement("PropertyValue", new XAttribute("id", id), new XAttribute("value", props[id]))));
                break;
            default:
                response.ErrorCode = request.SubRequestDataAttributes.ContainsKey("Properties") ? "RequestNotSupported" : "InvalidArgument"; return;
        }
        response.SubResponseDataXml = result.ToString(SaveOptions.DisableFormatting);
    }
}

public sealed partial class CellBridgeDocumentService
{
    public async ValueTask<DocumentHead> RenameDocumentAsync(Guid resourceId, string newFileName, CellBridgeActor actor,
        IReadOnlyDictionary<string, string>? lockAttributes = null, CancellationToken cancellationToken = default)
    {
        if (!ValidPathSegment(newFileName) || ReservedPathSegment(newFileName))
            throw new ArgumentException("A valid filename without a relative path is required.", nameof(newFileName));
        return await ChangePathAsync(resourceId,
            current => current.Path[..(current.Path.LastIndexOf('/') + 1)] + newFileName,
            actor, lockAttributes, cancellationToken);
    }

    /// <summary>Atomically moves a resource to a decoded application-rooted path without changing its identity or content.</summary>
    /// <remarks>The input is not URL-decoded. A retry to the same exact path checks permissions and locks but does not change state.</remarks>
    public ValueTask<DocumentHead> MoveDocumentAsync(Guid resourceId, string newPath, CellBridgeActor actor,
        IReadOnlyDictionary<string, string>? lockAttributes = null, CancellationToken cancellationToken = default)
    {
        if (string.IsNullOrEmpty(newPath) || newPath[0] != '/' || newPath == "/" ||
            newPath.Split('/').Skip(1).Any(segment => !ValidPathSegment(segment) || ReservedPathSegment(segment)))
            throw new ArgumentException("An application-rooted document path is required.", nameof(newPath));
        return ChangePathAsync(resourceId, _ => newPath, actor, lockAttributes, cancellationToken);
    }

    private static bool ReservedPathSegment(string segment) =>
        segment.Equals("_vti_bin", StringComparison.OrdinalIgnoreCase) ||
        segment.Equals("_vti_inf.html", StringComparison.OrdinalIgnoreCase) ||
        segment.Equals("_cellbridge", StringComparison.OrdinalIgnoreCase);

    private static bool ValidPathSegment(string segment) =>
        segment.Length is > 0 and <= 255 && segment is not ("." or "..") &&
        segment.IndexOfAny(['/', '\\', ':', '?', '*', '"', '<', '>', '|']) < 0 &&
        !segment.Any(char.IsControl);

    private async ValueTask<DocumentHead> ChangePathAsync(Guid resourceId, Func<DocumentHead, string> pathFor,
        CellBridgeActor actor, IReadOnlyDictionary<string, string>? lockAttributes, CancellationToken cancellationToken)
    {
        var current = await CurrentAsync(resourceId, cancellationToken);
        actor = await AuthorizeActorAsync(actor, current, DocumentAccess.Write, cancellationToken);
        Demand(actor, current, DocumentAccess.Write);
        var path = pathFor(current);
        var currentFormat = OfficeDocumentFormat.ForPath(current.Path);
        var nextFormat = OfficeDocumentFormat.ForPath(path);
        var currentHostExtension = HostFileValidation.ExtensionForPath(current.Path);
        if (currentHostExtension != HostFileValidation.ExtensionForPath(path) ||
            current.Package.HostFileExtension is { } storedExtension && storedExtension != currentHostExtension ||
            currentFormat != nextFormat && (currentFormat?.MacroEnabled == true || nextFormat?.MacroEnabled == true))
            throw new DocumentOperationLockException("InvalidRequest");
        using var lease = CollaborationWrites is { } writes && path != current.Path && SupportsOfficeCollaboration(current)
            ? await writes.TryAcquireWriteAsync(current, cancellationToken) ??
                throw new DocumentOperationLockException("CoherencyFailure")
            : null;
        var result = await provider.Documents.ChangePathAsync(new(resourceId, Admission(actor, current), path,
            StorageIds.PathKey(path), (lockAttributes ?? ImmutableDictionary<string, string>.Empty).ToImmutableDictionary(StringComparer.Ordinal)), cancellationToken);
        if (result.ErrorCode is { } error) throw new DocumentOperationLockException(error);
        return result.Current;
    }
}
