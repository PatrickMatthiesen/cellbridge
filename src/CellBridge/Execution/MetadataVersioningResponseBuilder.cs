using System.Globalization;
using System.Xml.Linq;
using CellBridge.FssHttp;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>
/// Builds the two metadata responses that Word requests when the server
/// advertises FSSHTTP 1.1 or later.
///
/// The DocumentState overload lists versions that can be restored. The legacy
/// detached-document overload reports only current state with versioning disabled.
/// The host supplies the catalog identity and its versioning settings page.
/// </summary>
public static class MetadataVersioningResponseBuilder
{
    /// <summary>Lists exactly the resource revisions available through the authorized history route.</summary>
    public static FssHttpSubResponse BuildGetVersions(IReadOnlyList<DocumentRevisionRecord> revisions, string publicOrigin,
        OfficeDocumentLibrary library)
    {
        ArgumentNullException.ThrowIfNull(library);
        if (revisions.Count == 0) throw new ArgumentException("GetVersions requires at least one publication.", nameof(revisions));
        var results = new XElement("results",
            new XElement("list", new XAttribute("id", library.Id.ToString("B"))),
            new XElement("versioning", new XAttribute("enabled", "1")),
            new XElement("settings", new XAttribute("url", library.SettingsUrl)));
        for (int i = 0; i < revisions.Count; i++)
        {
            var revision = revisions[i];
            results.Add(new XElement("result",
                new XAttribute("version", (i == 0 ? "@" : "") + OuterDocumentOperations.Version(revision.RevisionNumber)),
                new XAttribute("url", OuterDocumentOperations.HistoricalUrl(revision.ResourceId, revision.LifecycleGeneration, revision.RevisionNumber, publicOrigin)),
                new XAttribute("created", revision.CreatedUtc.ToString("M/d/yyyy h:mm tt", CultureInfo.InvariantCulture)),
                new XAttribute("createdRaw", FormatProtocolDate(revision.CreatedUtc)),
                new XAttribute("createdBy", revision.Author.Login), new XAttribute("createdByName", revision.Author.DisplayName),
                new XAttribute("size", revision.Package.Length), new XAttribute("comments", "")));
        }
        return new() { Type = SubRequestType.GetVersions, ErrorCode = "Success", HResult = "0",
            SubResponseXml = new XElement("GetVersionsResponse", new XElement("GetVersionsResult", results)).ToString(SaveOptions.DisableFormatting) };
    }

    public static FssHttpSubResponse BuildGetDocMetaInfo(DocumentHead document) =>
        BuildDocPropsResponse(GetDocumentProperties(document));

    internal static Dictionary<string, string> GetDocumentProperties(DocumentHead document) =>
        GetDocumentProperties(document.Package.Length, document.ContentVersion, document.CreatedUtc,
            document.Security.ModifiedBy?.Login ?? "unknown", document.Security.CreatedBy?.Login ?? "unknown");

    private static Dictionary<string, string> GetDocumentProperties(long length, uint version, DateTime createdUtc,
        string modifiedBy, string author) => new(StringComparer.Ordinal)
    {
        ["vti_filesize"] = length.ToString(CultureInfo.InvariantCulture),
        ["vti_contentversion"] = version.ToString(CultureInfo.InvariantCulture),
        ["vti_docstoreversion"] = version.ToString(CultureInfo.InvariantCulture),
        ["vti_modifiedby"] = modifiedBy,
        ["vti_author"] = author,
        ["vti_timecreated"] = FormatProtocolDate(createdUtc),
        ["vti_contentversionisdirty"] = "false",
        ["vti_level"] = CapturedItemLevel,
        ["vti_streamschema"] = CapturedStreamSchema,
    };

    // These are the values observed repeatedly in the SharePoint capture for
    // Document.docx (20260925T084814Z-session-f088f59e). They describe the
    // FSSHTTP document stream and item level; they are not generated version
    // history or a SharePoint list identity.
    private const string CapturedStreamSchema = "66";
    private const string CapturedItemLevel = "1";

    /// <summary>
    /// Creates the XML DocProps payload used by GetDocMetaInfo.
    /// [MS-FSSHTTP] places DocProps inside SubResponseData.
    /// </summary>
    public static FssHttpSubResponse BuildGetDocMetaInfo(
        StoredDocument document,
        string? userName = null)
    {
        ArgumentNullException.ThrowIfNull(document);

        return BuildDocPropsResponse(GetDocumentProperties(document.ContentLength, document.ContentVersion, document.CreatedUtc,
            document.Security.ModifiedBy?.Login ?? userName ?? "unknown",
            document.Security.CreatedBy?.Login ?? userName ?? "unknown"));
    }

    private static FssHttpSubResponse BuildDocPropsResponse(Dictionary<string, string> properties) => new()
    {
        Type = SubRequestType.GetDocMetaInfo,
        ErrorCode = "Success",
        HResult = "0",
        SubResponseDataXml = new XElement("DocProps", properties.Select(pair => Property(pair.Key, pair.Value)))
            .ToString(SaveOptions.DisableFormatting),
    };

    /// <summary>
    /// Creates the nested GetVersions result used by SharePoint's SOAP
    /// response. The supplied URL is the public origin advertised to Word;
    /// the document path is taken from the store key.
    /// </summary>
    public static FssHttpSubResponse BuildGetVersions(
        StoredDocument document,
        string publicOrigin,
        OfficeDocumentLibrary library,
        string? userName = null)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentException.ThrowIfNullOrWhiteSpace(publicOrigin);
        ArgumentNullException.ThrowIfNull(library);

        string user = document.Security.ModifiedBy?.Login ?? userName ?? "unknown";
        string documentUrl = DocumentRequestResolver.CanonicalUrl(document, publicOrigin);
        string version = $"@{Math.Max(1, document.ContentVersion)}.0";
        string createdRaw = FormatProtocolDate(document.LastModifiedUtc);
        string created = document.LastModifiedUtc.ToString("M/d/yyyy h:mm tt", CultureInfo.InvariantCulture);

        var nested = new XElement("GetVersionsResponse",
            new XElement("GetVersionsResult",
                new XElement("results",
                    new XElement("list", new XAttribute("id", library.Id.ToString("B"))),
                    // This detached-document overload has no revision repository.
                    // Only the DocumentState overload can advertise retained
                    // history through the authorized download route.
                    new XElement("versioning", new XAttribute("enabled", "0")),
                    new XElement("settings", new XAttribute("url", library.SettingsUrl)),
                    new XElement("result",
                        new XAttribute("version", version),
                        new XAttribute("url", documentUrl),
                        new XAttribute("created", created),
                        new XAttribute("createdRaw", createdRaw),
                        new XAttribute("createdBy", user),
                        new XAttribute("createdByName", document.Security.ModifiedBy?.DisplayName ?? userName ?? "unknown"),
                        new XAttribute("size", document.ContentLength.ToString(CultureInfo.InvariantCulture)),
                        new XAttribute("comments", string.Empty)))));

        return new FssHttpSubResponse
        {
            Type = SubRequestType.GetVersions,
            ErrorCode = "Success",
            HResult = "0",
            SubResponseXml = nested.ToString(SaveOptions.DisableFormatting),
        };
    }

    private static XElement Property(string key, string value) =>
        new("Property", new XAttribute("Key", key), new XAttribute("Value", value));

    private static string FormatProtocolDate(DateTime value) =>
        value.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);

}
