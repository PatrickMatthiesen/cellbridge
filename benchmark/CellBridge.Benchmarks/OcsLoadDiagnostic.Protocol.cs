using System.Buffers.Binary;
using System.IO.Hashing;
using System.Net;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.Client;
using CellBridge.FssHttp;
using CellBridge.Storage.Abstractions;

internal static partial class OcsLoadDiagnostic
{
    private const string Origin = "https://ocs.benchmark.test";
    private const string EndpointProperty = "OfficeCollaborationServiceEndpointUrl";
    private const string SourceProperty = "WopiSrc";
    private const string TokenProperty = "WopiAccessToken";
    private const string SessionHeader = "MOCSI-SessionID";
    private const string ParticipantHeader = "MOCSI-ClientSessionID";
    private const string SessionTokenHeader = "MOCSI-SessionToken";
    private const string MediaType = "ocs/framejson";
    private const int FrameHeaderLength = 16;
    private const uint TerminatorFrame = 1, BlobFrame = 2, JsonFrame = 3;

    private sealed record Ticket(string Endpoint, string Source, string Token);
    private sealed record Member(HttpClient Host, Ticket Ticket, string ClientId, string? Session = null,
        string? Participant = null, string? SessionToken = null);

    private sealed record Reply(HttpStatusCode Status, JsonElement Control, Dictionary<string, byte[]> Blobs,
        string? Session = null, string? Participant = null, string? SessionToken = null)
    {
        public Revision Revision => ReadRevision(Control.GetProperty("NewRevisionId"));
    }

    private sealed record Revision(long SequenceNumber, string OCSSessionId, int RevisionStreamType);
    private sealed record Part(string Key, string BlobReference, string Attributes, byte[] Payload);

    private static async Task<Member> JoinAsync(HttpClient issuer, HttpClient host, DocumentHead head, string actor,
        int expectedCount, CancellationToken ct)
    {
        string id = Guid.NewGuid().ToString("B");
        await SoapAsync(issuer, head, actor, new FssHttpSubRequest
        {
            Type = SubRequestType.Coauth,
            SubRequestDataAttributes =
            {
                ["CoauthRequestType"] = "JoinCoauthoring",
                ["ClientID"] = id,
                ["SchemaLockID"] = CellBridgeDocumentSession.ExcelSchemaLockId,
                ["Timeout"] = "3600",
            },
        }, ct);
        var discovery = await SoapAsync(issuer, head, actor, new FssHttpSubRequest
        {
            Type = SubRequestType.Properties,
            SubRequestDataAttributes = { ["Properties"] = "PropertyGet" },
            SubRequestDataXml = new XElement("SubRequestData", new XElement("PropertyIds",
                new[] { EndpointProperty, SourceProperty, TokenProperty }
                    .Select(name => new XElement("PropertyId", new XAttribute("id", name))))).ToString(),
        }, ct);
        var properties = XElement.Parse(discovery.SubResponseDataXml!).Elements().ToDictionary(
            e => (string)e.Attribute("id")!, e => (string)e.Attribute("value")!);
        var endpoint = new Uri(properties[EndpointProperty]);
        Check(endpoint.GetLeftPart(UriPartial.Authority) == Origin, "Discovery returned an unexpected OCS origin.");
        var member = new Member(host, new(endpoint.PathAndQuery, properties[SourceProperty], properties[TokenProperty]), id);
        var reply = await SendAsync(host, member, "JOIN_SESSION", """{"SupportedFormats":["revStream"]}"""u8.ToArray(), ct);
        Check(reply.Control.GetProperty("ConnectedClientCount").GetInt32() == expectedCount
            && reply.Control.GetProperty("SessionFormat").ValueEquals("revStream")
            && Guid.TryParse(reply.Session, out _) && Guid.TryParse(reply.Participant, out _)
            && !string.IsNullOrEmpty(reply.SessionToken), $"Invalid join reply for member {actor}.");
        return member with { Session = reply.Session, Participant = reply.Participant, SessionToken = reply.SessionToken };
    }

    private static async Task<FssHttpSubResponse> SoapAsync(HttpClient host, DocumentHead head, string actor,
        FssHttpSubRequest operation, CancellationToken ct)
    {
        operation.SubRequestToken = 1;
        var soap = new CellStorageRequest
        {
            CorrelationId = Guid.NewGuid(),
            Requests = [new()
            {
                Url = Origin + head.Path, RequestToken = 1,
                ResourceId = head.ResourceId.ToString("N"), UseResourceId = true,
                SubRequests = [operation],
            }],
        };
        using var request = new HttpRequestMessage(HttpMethod.Post, "/_vti_bin/cellstorage.svc")
        {
            Content = new StringContent(soap.ToSoapEnvelope(), Encoding.UTF8, "text/xml"),
        };
        request.Headers.Add(ActorHeader, actor);
        using var response = await host.SendAsync(request, ct);
        response.EnsureSuccessStatusCode();
        var parsed = CellStorageResponseParser.Parse(await response.Content.ReadAsStringAsync(ct));
        var reply = parsed.Responses.Single().SubResponses.Single();
        Check(reply.ErrorCode == "Success", $"SOAP {operation.Type} for {actor} returned {reply.ErrorCode}.");
        return reply;
    }

    private static byte[] PollBody(Revision revision) => JsonSerializer.SerializeToUtf8Bytes(new { BaseRevisionId = new[] { revision } });

    private static byte[] UpdateBody(Member member, Revision revision, Part part) => JsonSerializer.SerializeToUtf8Bytes(new
    {
        RequestId = Guid.NewGuid().ToString("N"),
        ClockData = new[] { new { member.ClientId, ClockPrefix = member.ClientId, ClockValue = revision.SequenceNumber } },
        BaseRevisionId = new[] { revision },
        UpdateDictionaryFormat = 1,
        UpdateDictionary = new
        {
            Items = new[] { new { part.Key, Value = new[] { new { part.BlobReference, BlobSize = part.Payload.Length, part.Attributes } } } },
        },
    });

    private static Part RevisionPart(string key, int value, string reference)
    {
        // Stored UTF-8 members and their wire blob IDs from OfficeCollaborationMultipleHostTests.
        string xml = $$"""<revStream xmlns="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"><xrr rev="1" uid="{11111111-1111-1111-1111-111111111111}" sh="{00000000-0000-0000-0000-000000000000}" genVer="47" genBld="16.0.0.0" author="Example" time="2026-01-02T03:04:05"><c r="B2"><c><v>{{value}}</v></c></c></xrr></revStream>""";
        byte[] payload = Encoding.UTF8.GetBytes(xml);
        Span<byte> attributes = stackalloc byte[16];
        BinaryPrimitives.WriteUInt16LittleEndian(attributes, 1);
        BinaryPrimitives.WriteUInt16LittleEndian(attributes[2..], 0);
        BinaryPrimitives.WriteUInt32LittleEndian(attributes[4..], Crc32.HashToUInt32(payload));
        BinaryPrimitives.WriteUInt32LittleEndian(attributes[8..], (uint)payload.Length);
        BinaryPrimitives.WriteUInt32LittleEndian(attributes[12..], (uint)payload.Length);
        return new(key, reference, Convert.ToBase64String(attributes), payload);
    }

    private static Revision ReadRevision(JsonElement value) => new(value.GetProperty("SequenceNumber").GetInt64(),
        value.GetProperty("OCSSessionId").GetString()!, value.GetProperty("RevisionStreamType").GetInt32());

    private static async Task<Reply> SendAsync(HttpClient host, Member member, string operation, byte[] control,
        CancellationToken ct, Part? part = null, bool allowConflict = false)
    {
        using var bytes = new MemoryStream();
        WriteFrame(bytes, JsonFrame, [], control);
        if (part is not null)
            WriteFrame(bytes, BlobFrame, Encoding.UTF8.GetBytes($$"""{"BlobId":"{{part.BlobReference}}"}"""), part.Payload);
        WriteFrame(bytes, TerminatorFrame, [], []);

        using var request = new HttpRequestMessage(HttpMethod.Post, member.Ticket.Endpoint)
        {
            Content = new ByteArrayContent(bytes.GetBuffer(), 0, checked((int)bytes.Length)),
        };
        request.Content.Headers.ContentType = new(MediaType);
        request.Headers.Add("MOCSI-Override", operation);
        request.Headers.Add("MOCSI-ClientID", member.ClientId);
        request.Headers.Add("MOCSI-WopiSrc", member.Ticket.Source);
        request.Headers.Add("MOCSI-AccessToken", member.Ticket.Token);
        if (member.Session is not null)
        {
            request.Headers.Add(SessionHeader, member.Session);
            request.Headers.Add(ParticipantHeader, member.Participant);
            request.Headers.Add(SessionTokenHeader, member.SessionToken);
        }

        using var response = await host.SendAsync(request, ct);
        string? Header(string name) => response.Headers.TryGetValues(name, out var values) ? values.Single() : null;
        if (allowConflict && response.StatusCode == HttpStatusCode.Conflict)
            return new(response.StatusCode, default, []);
        if (response.StatusCode != HttpStatusCode.OK)
            throw new InvalidOperationException(
                $"OCS {operation} returned {(int)response.StatusCode} on {host.BaseAddress} ({Header("MOCSI-BadRequestFailureReason")}).");
        if (response.Content.Headers.ContentType?.MediaType != MediaType)
            throw new InvalidOperationException($"OCS {operation} returned an invalid content type.");
        var (reply, blobs) = ReadFrames(await response.Content.ReadAsByteArrayAsync(ct));
        return new(response.StatusCode, reply, blobs, Header(SessionHeader), Header(ParticipantHeader), Header(SessionTokenHeader));
    }

    private static void WriteFrame(Stream stream, uint type, ReadOnlySpan<byte> name, ReadOnlySpan<byte> payload)
    {
        Span<byte> header = stackalloc byte[FrameHeaderLength];
        BinaryPrimitives.WriteUInt32BigEndian(header, type);
        BinaryPrimitives.WriteUInt32BigEndian(header[4..], (uint)name.Length);
        BinaryPrimitives.WriteUInt64BigEndian(header[8..], (ulong)payload.Length);
        stream.Write(header);
        stream.Write(name);
        stream.Write(payload);
    }

    private static (JsonElement Control, Dictionary<string, byte[]> Blobs) ReadFrames(byte[] body)
    {
        int offset = 0;
        var frame = ReadFrame();
        Check(frame.Type == JsonFrame && frame.Name.IsEmpty, "Invalid OCS control frame.");
        using var control = JsonDocument.Parse(frame.Payload);
        var blobs = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        frame = ReadFrame();
        while (frame.Type == BlobFrame)
        {
            using var name = JsonDocument.Parse(frame.Name);
            blobs.Add(name.RootElement.GetProperty("BlobId").GetString()!, frame.Payload.ToArray());
            frame = ReadFrame();
        }
        Check(frame.Type == TerminatorFrame && frame.Name.IsEmpty && frame.Payload.IsEmpty
            && body.Length == offset, "Invalid OCS frame terminator.");
        return (control.RootElement.Clone(), blobs);

        (uint Type, ReadOnlyMemory<byte> Name, ReadOnlyMemory<byte> Payload) ReadFrame()
        {
            var header = body.AsSpan(offset, FrameHeaderLength);
            uint type = BinaryPrimitives.ReadUInt32BigEndian(header);
            int nameLength = checked((int)BinaryPrimitives.ReadUInt32BigEndian(header[4..]));
            int payloadLength = checked((int)BinaryPrimitives.ReadUInt64BigEndian(header[8..]));
            offset += FrameHeaderLength;
            var name = body.AsMemory(offset, nameLength);
            var payload = body.AsMemory(offset + nameLength, payloadLength);
            offset += nameLength + payloadLength;
            return (type, name, payload);
        }
    }
}
