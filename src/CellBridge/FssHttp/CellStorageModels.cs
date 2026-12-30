using System.Globalization;
using System.Text;
using System.Xml.Linq;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp;

/// <summary>
/// The cell storage service subrequest types. [MS-FSSHTTP] section 2.2.4.5
/// (SubRequestAttributeType).
/// </summary>
public enum SubRequestType
{
    Cell,
    Coauth,
    SchemaLock,
    WhoAmI,
    ServerTime,
    ExclusiveLock,
    EditorsTable,
    GetDocMetaInfo,
    GetVersions,
    FileOperation,
    Versioning,
    AmIAlone,
    LockStatus,
    Properties,
}

/// <summary>
/// A cell storage service request message. [MS-FSSHTTP] section 2.2.2.1.
/// </summary>
public sealed class CellStorageRequest
{
    /// <summary>The SOAP action for ExecuteCellStorageRequest.</summary>
    public const string ExecuteAction =
        "http://schemas.microsoft.com/sharepoint/soap/ICellStorages/ExecuteCellStorageRequest";

    /// <summary>The SOAP action for ExecuteCellStorageQuery.</summary>
    public const string QueryAction =
        "http://schemas.microsoft.com/sharepoint/soap/ICellStorages/ExecuteCellStorageQuery";

    /// <summary>The protocol namespace.</summary>
    public const string Namespace = "http://schemas.microsoft.com/sharepoint/soap/";

    /// <summary>The SOAP 1.1 envelope namespace used by default.</summary>
    public const string Soap11Namespace = "http://schemas.xmlsoap.org/soap/envelope/";

    /// <summary>The SOAP 1.2 envelope namespace.</summary>
    public const string Soap12Namespace = "http://www.w3.org/2003/05/soap-envelope";

    /// <summary>The protocol version carried in RequestVersion (major).</summary>
    public uint Version { get; set; } = 2;

    /// <summary>The minor version carried in RequestVersion.</summary>
    public uint MinorVersion { get; set; }

    /// <summary>The CorrelationId from RequestCollection.</summary>
    public Guid CorrelationId { get; set; }

    /// <summary>The per-file requests.</summary>
    public List<FssHttpRequest> Requests { get; set; } = new();

    /// <summary>The expected file revision for a trusted in-process QueryChanges or PutChanges request.</summary>
    [System.Text.Json.Serialization.JsonIgnore]
    [System.Xml.Serialization.XmlIgnore]
    public DocumentPackage? ExpectedPackage { get; set; }

    // A trusted host edit selects the file index and lifecycle independently of metadata revisions.
    internal DocumentPackage? ExpectedHostPackage { get; set; }

    /// <summary>The SOAP envelope namespace used by the request.</summary>
    public string SoapNamespace { get; set; } = Soap11Namespace;

    /// <summary>The media type for a standalone SOAP request.</summary>
    public string SoapContentType => SoapNamespace == Soap12Namespace
        ? $"application/soap+xml; charset=utf-8; action=\"{ExecuteAction}\""
        : "text/xml; charset=utf-8";

    /// <summary>Serializes the request with inline base64 Cell data.</summary>
    public string ToSoapEnvelope() => CellStorageRequestSerializer.Serialize(this, null);

    /// <summary>Serializes the request with Cell data in separate XOP parts.</summary>
    public (string ContentType, byte[] Body) ToMtomMessage()
    {
        var message = PrepareMtomMessage();
        return (message.ContentType, message.ToArray());
    }

    /// <summary>Prepares a streaming MTOM request. The binary buffers are borrowed until writing completes.</summary>
    public MtomResponseMessage PrepareMtomMessage() => PrepareMtomMessage(SoapNamespace);

    internal MtomResponseMessage PrepareMtomMessage(string soapNamespace,
        Func<ReadOnlyMemory<byte>, bool>? attachBinary = null)
    {
        var parts = new List<ReadOnlyMemory<byte>>();
        return MtomResponseMessage.Create(
            CellStorageRequestSerializer.Serialize(this, parts, soapNamespace, attachBinary), soapNamespace, parts);
    }
}

/// <summary>
/// A Request element: a synchronization request for one file.
/// [MS-FSSHTTP] section 2.2.3.2.
/// </summary>
public sealed class FssHttpRequest
{
    /// <summary>Whether ResourceID takes precedence over Url for existing files.</summary>
    public bool UseResourceId { get; set; }

    /// <summary>The client's invariant file identity, when supplied.</summary>
    public string? ResourceId { get; set; }

    /// <summary>The URL of the file.</summary>
    public string Url { get; set; } = string.Empty;

    /// <summary>The request token that uniquely identifies this request.</summary>
    public ulong RequestToken { get; set; }

    /// <summary>The UserAgent attribute.</summary>
    public Guid? UserAgent { get; set; }

    /// <summary>Additional Request attributes, such as UserAgentClient and Build.</summary>
    public Dictionary<string, string> RequestAttributes { get; } = new(StringComparer.Ordinal);

    /// <summary>The subrequests for this file.</summary>
    public List<FssHttpSubRequest> SubRequests { get; set; } = new();
}

/// <summary>
/// A SubRequest element. [MS-FSSHTTP] section 2.2.3.8.
/// </summary>
public sealed class FssHttpSubRequest
{
    /// <summary>The subrequest type.</summary>
    public SubRequestType Type { get; set; }

    /// <summary>The token Word uses to correlate this subrequest response.</summary>
    public ulong? SubRequestToken { get; set; }

    /// <summary>The token this request depends on, if present.</summary>
    public ulong? DependsOn { get; set; }

    /// <summary>The dependency condition, such as OnNotSupported or OnExecute.</summary>
    public string? DependencyType { get; set; }

    /// <summary>The complete SubRequestData element as XML, if supplied.</summary>
    public string? SubRequestDataXml { get; set; }

    internal ParsedSubRequestData? ParsedData { get; set; }
    internal bool HasSubRequestDataElement => SubRequestDataXml is not null || ParsedData is not null;

    internal string? ReadSubRequestDataText() =>
        SubRequestDataXml is { } xml ? XElement.Parse(xml).Value : ParsedData?.Text;

    internal IReadOnlyList<string>? ReadPropertyIds() =>
        SubRequestDataXml is { } xml ? ParsedSubRequestData.ReadPropertyIds(XElement.Parse(xml)) : ParsedData?.PropertyIds;

    private ReadOnlyMemory<byte>? _binary;
    private byte[]? _binaryArray;
    internal bool? IsCellUpload { get; set; }
    // Set only by the in-process editor. A SOAP client cannot set this flag.
    internal bool IsBrowserCoauthor { get; set; }
    /// <summary>The raw Cell payload to encode inline or as an XOP attachment.</summary>
    public ReadOnlyMemory<byte>? SubRequestDataBinaryMemory
    {
        get => _binaryArray is null ? _binary : _binaryArray.AsMemory();
        set { _binary = value; _binaryArray = null; }
    }
    public byte[]? SubRequestDataBinary
    {
        get => _binaryArray ??= _binary?.ToArray();
        set { _binaryArray = value; _binary = value is null ? null : value.AsMemory(); }
    }

    /// <summary>SubRequestData attributes (e.g. CoauthID, ExclusiveLockID, BinaryDataSize).</summary>
    public Dictionary<string, string> SubRequestDataAttributes { get; } = new(StringComparer.Ordinal);
}

// Internal execution requests retain only the inputs used by the operations.
internal sealed class ParsedSubRequestData(string? text = null, IReadOnlyList<string>? propertyIds = null)
{
    private static readonly ParsedSubRequestData Empty = new();

    public string? Text { get; } = text;
    public IReadOnlyList<string>? PropertyIds { get; } = propertyIds;

    internal static ParsedSubRequestData FromElement(FssHttpSubRequest request, XElement element) =>
        request.Type switch
        {
            SubRequestType.Cell when element.Value is { Length: > 0 } inline => new(text: inline),
            SubRequestType.EditorsTable when request.SubRequestDataAttributes.GetValueOrDefault("EditorsTableRequestType") ==
                "UpdateEditorMetadata" => new(text: element.Value),
            SubRequestType.Properties when request.SubRequestDataAttributes.GetValueOrDefault("Properties") ==
                "PropertyGet" => ReadPropertyIds(element) is { } ids ? new(propertyIds: ids) : Empty,
            _ => Empty,
        };

    internal static IReadOnlyList<string>? ReadPropertyIds(XElement input)
    {
        var containers = input.Elements().Where(e => e.Name.LocalName == "PropertyIds");
        using var matches = containers.GetEnumerator();
        if (!matches.MoveNext()) return null;
        var container = matches.Current;
        if (matches.MoveNext()) return null;

        var ids = new List<string>();
        foreach (var element in container.Elements())
        {
            if (ids.Count == 256 || element.Name.LocalName != "PropertyId" || element.Attribute("id") is not { } id)
                return null;
            ids.Add(id.Value);
        }
        return ids;
    }
}

/// <summary>
/// A parsed cell storage service response message. [MS-FSSHTTP] section 2.2.2.2.
/// </summary>
public sealed class CellStorageResponse
{
    /// <summary>The ResponseVersion values echoed back.</summary>
    public uint Version { get; set; } = 2;

    /// <summary>The minor version.</summary>
    public uint MinorVersion { get; set; }

    /// <summary>An optional version-level error code.</summary>
    public string? VersionErrorCode { get; set; }

    /// <summary>Optional detail for a version-level error.</summary>
    public string? VersionErrorMessage { get; set; }

    /// <summary>The fault returned in place of an MS-FSSHTTP response.</summary>
    public CellStorageSoapFault? Fault { get; set; }

    /// <summary>The WebUrl for the ResponseCollection.</summary>
    public string WebUrl { get; set; } = string.Empty;

    /// <summary>Whether WebUrl is already URL encoded.</summary>
    public bool WebUrlIsEncoded { get; set; }

    /// <summary>The per-file responses.</summary>
    public List<FssHttpResponse> Responses { get; set; } = new();

    /// <summary>The SOAP envelope namespace used by the response.</summary>
    public string SoapNamespace { get; set; } = CellStorageRequest.Soap11Namespace;

    /// <summary>The SOAP media type for a standalone XML response.</summary>
    public string SoapContentType => SoapNamespace == CellStorageRequest.Soap12Namespace
        ? "application/soap+xml; charset=utf-8"
        : "text/xml; charset=utf-8";

    /// <summary>Serializes this response to a SOAP envelope string.</summary>
    public string ToSoapEnvelope() => SerializeSoapEnvelope(null);

    private string SerializeSoapEnvelope(List<MtomResponseMessage.Part>? binaryParts)
    {
        var sb = new StringBuilder();
        var normalize = SoapNamespace is not (CellStorageRequest.Soap11Namespace or CellStorageRequest.Soap12Namespace);
        if (binaryParts is null)
            sb.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
        sb.Append("<soap:Envelope xmlns:soap=\"").Append(XmlEscape(SoapNamespace)).Append("\" ");
        sb.Append("xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" ");
        sb.Append("xmlns:xsd=\"http://www.w3.org/2001/XMLSchema\"");
        if (binaryParts is not null)
            sb.Append(" xmlns:xop=\"http://www.w3.org/2004/08/xop/include\"");
        sb.Append('>');
        sb.Append("<soap:Body>");
        if (Fault is not null)
        {
            sb.Append(Fault.Xml).Append("</soap:Body></soap:Envelope>");
            return binaryParts is null ? sb.ToString() : MtomEnvelopeXml.Normalize(sb.ToString());
        }
        sb.Append("<ResponseVersion xmlns=\"").Append(CellStorageRequest.Namespace)
            .Append("\" Version=\"").Append(Version)
            .Append("\" MinorVersion=\"").Append(MinorVersion).Append("\"");
        if (VersionErrorCode is not null)
        {
            sb.Append(" ErrorCode=\"").Append(XmlEscape(VersionErrorCode)).Append("\"");
        }
        if (VersionErrorMessage is not null)
        {
            sb.Append(" ErrorMessage=\"").Append(XmlEscape(VersionErrorMessage)).Append("\"");
        }

        sb.Append(" />");
        sb.Append("<ResponseCollection xmlns=\"").Append(CellStorageRequest.Namespace)
            .Append("\" WebUrl=\"").Append(XmlEscape(WebUrl))
            .Append("\" WebUrlIsEncoded=\"").Append(WebUrlIsEncoded ? "true" : "false").Append("\">");

        foreach (var response in Responses)
        {
            // Encoded paths must not be advertised as unencoded: Office would
            // otherwise turn each '%' into '%25' on its next request.
            var responseUrl = response.UrlIsEncoded && Uri.TryCreate(response.Url, UriKind.Absolute, out var absoluteUrl)
                && absoluteUrl.Scheme is "http" or "https" ? absoluteUrl.AbsoluteUri : response.Url;
            sb.Append("<Response Url=\"").Append(XmlEscape(responseUrl))
              .Append("\" UrlIsEncoded=\"").Append(response.UrlIsEncoded ? "true" : "false").Append('"');
            if (response.RequestToken is not null)
            {
                sb.Append(" RequestToken=\"").Append(response.RequestToken.Value).Append("\"");
            }

            sb.Append(" HealthScore=\"").Append(response.HealthScore).Append('"');
            if (response.IntervalOverride is not null)
            {
                sb.Append(" IntervalOverride=\"").Append(response.IntervalOverride.Value).Append('"');
            }
            if (!string.IsNullOrEmpty(response.ResourceId))
            {
                sb.Append(" ResourceID=\"").Append(XmlEscape(response.ResourceId)).Append('"');
            }
            if (response.ErrorCode is not null)
            {
                sb.Append(" ErrorCode=\"").Append(XmlEscape(response.ErrorCode)).Append("\"");
                if (!string.Equals(response.ErrorCode, "Success", StringComparison.Ordinal))
                {
                    sb.Append(" ErrorMessage=\"")
                        .Append(XmlEscape(response.ErrorMessage ?? response.ErrorCode))
                        .Append('"');
                }
            }

            sb.Append(">");

            foreach (var subResponse in response.SubResponses)
            {
                sb.Append("<SubResponse");
                if (subResponse.SubRequestToken is not null)
                {
                    sb.Append(" SubRequestToken=\"").Append(subResponse.SubRequestToken.Value).Append("\"");
                }
                if (subResponse.ErrorCode is not null)
                {
                    sb.Append(" ErrorCode=\"").Append(XmlEscape(subResponse.ErrorCode)).Append("\"");
                }
                if (subResponse.HResult is not null)
                {
                    sb.Append(" HResult=\"").Append(XmlEscape(subResponse.HResult)).Append("\"");
                }
                if (subResponse.ErrorMessage is not null)
                {
                    sb.Append(" ErrorMessage=\"").Append(XmlEscape(subResponse.ErrorMessage)).Append('"');
                }
                if (subResponse.ServerCorrelationId is not null)
                {
                    sb.Append(" ServerCorrelationId=\"").Append(XmlEscape(subResponse.ServerCorrelationId)).Append("\"");
                }

                sb.Append(">");
                if (subResponse.SubResponseXml is not null)
                {
                    normalize = true;
                    sb.Append(subResponse.SubResponseXml);
                }
                else if (subResponse.SubResponseDataXml is not null ||
                    subResponse.HasBinaryData ||
                    subResponse.SubResponseDataAttributes.Count > 0 ||
                    subResponse.EmitEmptySubResponseData)
                {
                    sb.Append("<SubResponseData");
                    foreach (var attr in subResponse.SubResponseDataAttributes)
                    {
                        if (binaryParts is not null && !normalize)
                            normalize = !IsSimpleAttributeName(attr.Key);
                        sb.Append(' ').Append(attr.Key).Append("=\"")
                          .Append(XmlEscape(attr.Value)).Append('"');
                    }

                    if (subResponse.SubResponseDataXml is not null)
                    {
                        normalize = true;
                        sb.Append('>').Append(subResponse.SubResponseDataXml).Append("</SubResponseData>");
                    }
                    else if (subResponse.HasBinaryData)
                    {
                        sb.Append('>');
                        if (binaryParts is not null && subResponse.BinaryLength > 0)
                        {
                            var contentId = MtomResponseMessage.ContentId(binaryParts.Count + 1);
                            binaryParts.Add(subResponse.BinaryPart);
                            sb.Append("<xop:Include href=\"cid:").Append(contentId).Append("\" />");
                        }
                        else
                            sb.Append(Convert.ToBase64String(subResponse.SubResponseDataBase64!));
                        sb.Append("</SubResponseData>");
                    }
                    else
                        sb.Append(" />");
                }
                if (subResponse.SubResponseStreamInvalid)
                    sb.Append("<SubResponseStreamInvalid />");
                sb.Append("</SubResponse>");
            }

            sb.Append("</Response>");
        }

        sb.Append("</ResponseCollection>");
        sb.Append("</soap:Body>");
        sb.Append("</soap:Envelope>");
        var xml = sb.ToString();
        // Generated markup with escaped printable ASCII attributes is already in wire form.
        // Let the XML reader validate fragments, namespace declarations and unusual characters,
        // including whitespace that XML normalizes inside attributes.
        return binaryParts is not null && (normalize || xml.AsSpan().ContainsAnyExceptInRange(' ', '~'))
            ? MtomEnvelopeXml.Normalize(xml) : xml;
    }

    private static bool IsSimpleAttributeName(string name) =>
        name.Length != 0 && char.IsAsciiLetter(name[0]) && name != "xmlns" &&
        name.All(c => char.IsAsciiLetterOrDigit(c) || c is '_' or '-' or '.');

    /// <summary>Creates an MTOM response matching Word's multipart request.</summary>
    public (string ContentType, byte[] Body) ToMtomMessage()
    {
        var message = PrepareMtomMessage();
        return (message.ContentType, message.ToArray());
    }

    /// <summary>
    /// Prepares one multipart message for buffering, capture, or streaming.
    /// Binary arrays are borrowed and must not be mutated until writing completes.
    /// Changes to response collections after preparation do not change the message.
    /// </summary>
    public MtomResponseMessage PrepareMtomMessage()
    {
        var binaryParts = new List<MtomResponseMessage.Part>();
        var xml = SerializeSoapEnvelope(binaryParts);
        return MtomResponseMessage.Create(xml, SoapNamespace, binaryParts);
    }

    private static string XmlEscape(string value) => value
        .Replace("&", "&amp;")
        .Replace("<", "&lt;")
        .Replace(">", "&gt;")
        .Replace("\"", "&quot;");
}

/// <summary>
/// A Response element for one file. [MS-FSSHTTP] section 2.2.3.5.
/// </summary>
public sealed class FssHttpResponse
{
    /// <summary>The URL of the file (echoed from the request).</summary>
    public string Url { get; set; } = string.Empty;

    /// <summary>Whether Url is already URL encoded.</summary>
    public bool UrlIsEncoded { get; set; } = true;

    /// <summary>The server health score.</summary>
    public uint HealthScore { get; set; }

    /// <summary>The request token echoed from the request.</summary>
    public ulong? RequestToken { get; set; }

    /// <summary>An optional response-level error code.</summary>
    public string? ErrorCode { get; set; }

    /// <summary>Required detail when <see cref="ErrorCode"/> is a non-success response error.</summary>
    public string? ErrorMessage { get; set; }

    /// <summary>The server override interval in seconds.</summary>
    public uint? IntervalOverride { get; set; }

    /// <summary>The opaque server-defined document resource identifier.</summary>
    public string? ResourceId { get; set; }

    /// <summary>The subresponses.</summary>
    public List<FssHttpSubResponse> SubResponses { get; set; } = new();
}

/// <summary>
/// A SubResponse element. [MS-FSSHTTP] section 2.2.3.10.
/// </summary>
public sealed class FssHttpSubResponse
{
    /// <summary>The subrequest type, when assigned by the server, matched by token, or inferred from the payload.</summary>
    public SubRequestType? Type { get; set; }

    /// <summary>The echoed subrequest correlation token.</summary>
    public ulong? SubRequestToken { get; set; }

    /// <summary>An optional error code (success when null).</summary>
    public string? ErrorCode { get; set; }

    /// <summary>Optional HRESULT returned with a protocol subresponse error.</summary>
    public string? HResult { get; set; }

    /// <summary>Optional detail for a subresponse error.</summary>
    public string? ErrorMessage { get; set; }

    /// <summary>
    /// Optional SharePoint correlation identifier. [MS-FSSHTTP] does not
    /// require this diagnostic attribute, but SharePoint emits it on several
    /// successful subresponses.
    /// </summary>
    public string? ServerCorrelationId { get; set; }

    /// <summary>Whether to emit an empty SubResponseData element.</summary>
    public bool EmitEmptySubResponseData { get; set; }

    /// <summary>
    /// Raw XML payload placed directly under SubResponse. This is used by the
    /// GetVersions response, whose schema is GetVersionsResponse rather than
    /// SubResponseData.
    /// </summary>
    public string? SubResponseXml { get; set; }

    /// <summary>
    /// XML content placed inside SubResponseData, used by GetDocMetaInfo.
    /// The value must be an XML fragment, not an escaped string.
    /// </summary>
    public string? SubResponseDataXml { get; set; }

    private byte[]? _binary;
    private IReadOnlyList<ReadOnlyMemory<byte>>? _segments;
    private MtomResponseMessage.Part? _streamedBinary;

    internal bool HasBinaryData => _binary is not null || _segments is not null || _streamedBinary is not null;
    internal long BinaryLength => _streamedBinary?.Length ?? _binary?.LongLength ?? _segments?.Sum(segment => (long)segment.Length) ?? 0;
    internal MtomResponseMessage.Part BinaryPart => _streamedBinary ?? new(_segments ?? [_binary!]);

    /// <summary>Prepares a Cell response for MTOM. Keep its element buffers unchanged until transmission completes.</summary>
    public void SetBinaryResponse(FsshttpbResponse response,
        FsshttpbSerializationProfile profile = FsshttpbSerializationProfile.SharePoint13_11)
    {
        ArgumentNullException.ThrowIfNull(response);
        _segments = response.PrepareSegments(profile);
        _binary = null;
        _streamedBinary = null;
        BinaryResponse = response;
    }

    internal void SetStreamedBinaryResponse(FsshttpbResponse response, MtomResponseMessage.Part part)
    {
        _streamedBinary = part;
        _binary = null;
        _segments = null;
        BinaryResponse = response;
    }

    /// <summary>Accessing contiguous binary data explicitly materializes a segmented Cell response.</summary>
    public byte[]? SubResponseDataBase64
    {
        get
        {
            if (_streamedBinary is not null) throw new InvalidOperationException("This Cell response requires MTOM streaming.");
            if (_segments is null) return _binary;
            var bytes = GC.AllocateUninitializedArray<byte>(checked((int)BinaryLength));
            int offset = 0;
            foreach (var segment in _segments)
            {
                segment.Span.CopyTo(bytes.AsSpan(offset));
                offset += segment.Length;
            }
            _segments = null;
            return _binary = bytes;
        }
        set
        {
            _binary = value;
            _segments = null;
            _streamedBinary = null;
            BinaryResponse = null;
        }
    }

    /// <summary>The typed FSSHTTPB response selected by the server or decoded by the SOAP parser.</summary>
    public FsshttpbResponse? BinaryResponse { get; internal set; }

    /// <summary>Whether the server marked the Cell stream invalid.</summary>
    public bool SubResponseStreamInvalid { get; set; }

    /// <summary>SubResponseData attributes (e.g. CoauthID, LockType, LockScope).</summary>
    public Dictionary<string, string> SubResponseDataAttributes { get; } = new(StringComparer.Ordinal);

    internal string? FailedCoalesceHResult =>
        SubResponseDataAttributes.TryGetValue("CoalesceHResult", out var hresult) &&
        (!int.TryParse(hresult, NumberStyles.Integer, CultureInfo.InvariantCulture, out int code) || code != 0)
            ? hresult
            : null;

    internal bool MayContainHotboxData =>
        SubResponseDataAttributes.TryGetValue("ContainsHotboxData", out var text) &&
        (!(bool.TryParse(text, out bool containsHotboxData) ||
            CellSubRequestDataValidation.TryParseXmlBoolean(text, out containsHotboxData)) || containsHotboxData);
}

/// <summary>A SOAP fault with the complete fault element, including any detail.</summary>
public sealed record CellStorageSoapFault(string? Code, string? Reason, string Xml);
