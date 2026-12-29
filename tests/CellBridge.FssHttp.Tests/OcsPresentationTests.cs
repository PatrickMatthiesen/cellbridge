using System.Buffers.Binary;
using System.IO.Compression;
using System.Net;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    private const string PresentationPath = "/shared/slides.pptx";
    private const string PresentationFormat = "ppt.wire-ooxml.2.0";
    private const string PresentationFormatV1 = "ppt.wire-ooxml.1.0";
    private const string InitialTitle = "Original slide title";
    private const string UpdatedTitle = "Saved through PowerPoint OCS";
    private const string PresentationManifest = "[Content_Types].xml";
    private const string PresentationSlide = "ppt/slides/slide1.xml";
    private const string WireSlide = "ppt/slides/slide_100_A1B2C3D4.xml";
    private const string WireMaster = "ppt/slideMasters/slideMaster_80000000_ABCDE123.xml";
    private const string WireLayout = "ppt/slideLayouts/slideLayout_80000001_1234ABCD.xml";
    private const string WireTheme = "ppt/theme/theme_80000000_ABCDE123.xml";
    private const string SparsePresentationManifest = """
        <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
          <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
          <Default Extension="xml" ContentType="application/xml"/>
          <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
        </Types>
        """;
    private static readonly XNamespace PresentationXml = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace DrawingXml = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Presentation2010Xml = "http://schemas.microsoft.com/office/powerpoint/2010/main";

    [Fact]
    public async Task PowerPoint_revision_normalizes_part_names_and_saves_a_native_title_update()
    {
        var original = CreateOcsPresentation();
        AssertPresentationTitle(original, InitialTitle);
        await using var fixture = await Fixture.StartAsync(enabled: true, originalWorkbook: original, documentPath: PresentationPath);
        await fixture.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var writerLock = await OpenPresentationWriterAsync(owner);
        await using var peerLock = await OpenPresentationWriterAsync(editor);
        var ticket = await fixture.GetTicketAsync(owner);
        var peerTicket = await fixture.GetTicketAsync(editor);
        Assert.Equal(Origin + PresentationPath, ticket.Source);
        var writer = await JoinPresentationAsync(ocs, ticket, writerLock.ClientId.ToString("B"));
        var peer = await JoinPresentationAsync(ocs, peerTicket, peerLock.ClientId.ToString("B"));
        Assert.Equal(writer.SessionId, peer.SessionId);
        Assert.NotEqual(writer.ParticipantId, peer.ParticipantId);

        var (baseline, blobs) = await GetRevisionAsync(ocs, peerTicket, peer, PresentationPoll());
        Assert.Equal(PresentationFormat, baseline.GetProperty("RevisionFormat").GetString());
        Assert.Equal(2, baseline.GetProperty("RevisionContentFormat").GetInt32());
        var baseRevision = baseline.GetProperty("NewRevisionId");
        var baselineParts = PresentationParts(baseline);
        Assert.All(baselineParts.Keys, key =>
        {
            Assert.False(key.StartsWith("main/", StringComparison.Ordinal));
            Assert.False(key.StartsWith("alt/", StringComparison.Ordinal));
        });
        Assert.DoesNotContain(PresentationSlide, baselineParts.Keys);
        AssertPresentationTarget(baselineParts, blobs, "_rels/.rels", "officeDocument", "ppt/presentation.xml");
        AssertPresentationTarget(baselineParts, blobs, "ppt/_rels/presentation.xml.rels", "slide", WireSlide["ppt/".Length..]);
        AssertPresentationTarget(baselineParts, blobs, "ppt/_rels/presentation.xml.rels", "slideMaster", WireMaster["ppt/".Length..]);
        AssertPresentationTarget(baselineParts, blobs, "ppt/slides/_rels/slide_100_A1B2C3D4.xml.rels",
            "slideLayout", "../" + WireLayout["ppt/".Length..]);
        AssertPresentationTarget(baselineParts, blobs, "ppt/slideLayouts/_rels/slideLayout_80000001_1234ABCD.xml.rels",
            "slideMaster", "../" + WireMaster["ppt/".Length..]);
        const string masterRelationships = "ppt/slideMasters/_rels/slideMaster_80000000_ABCDE123.xml.rels";
        AssertPresentationTarget(baselineParts, blobs, masterRelationships, "slideLayout", "../" + WireLayout["ppt/".Length..]);
        AssertPresentationTarget(baselineParts, blobs, masterRelationships, "theme", "../" + WireTheme["ppt/".Length..]);
        Assert.All(new[] { PresentationManifest, "ppt/presentation.xml", WireMaster, WireLayout, WireTheme },
            key => ReadPresentationBlob(baselineParts[key], blobs));
        var slide = ReadPresentationBlob(baselineParts[WireSlide], blobs);
        var title = Assert.Single(slide.Descendants(DrawingXml + "t"));
        Assert.Equal(InitialTitle, title.Value);

        title.Value = UpdatedTitle;
        var part = CreatePart(WireSlide, slide.ToString(SaveOptions.DisableFormatting));
        // The native slide dictionary adds 16 opaque bytes after the ZIP attributes.
        byte[] attributes = [.. Convert.FromBase64String(part.Attributes), .. "opaque PPT bytes"u8];
        UpdatePart[] changes =
        [
            part with { Attributes = Convert.ToBase64String(attributes) },
            CreatePart(PresentationManifest, SparsePresentationManifest),
        ];
        await StageAsync(ocs, ticket, writer, changes);
        var update = PresentationUpdate(baseRevision, changes);
        var accepted = await AcceptUpdateAsync(ocs, ticket, writer, update);
        Assert.Equal(PresentationFormat, accepted.GetProperty("RevisionFormat").GetString());
        var saved = AssertNextRevision(baseRevision, accepted);
        Assert.True(JsonElement.DeepEquals(saved, SavedRevision(accepted)));
        var host = Assert.Single(accepted.GetProperty("LastKnownHostState").EnumerateArray());
        Assert.NotEqual(baseline.GetProperty("LastKnownHostState").GetProperty("VersionToken").GetString(),
            host.GetProperty("VersionToken").GetString());
        var replay = await AcceptUpdateAsync(ocs, ticket, writer, update, replay: true);
        Assert.True(JsonElement.DeepEquals(saved, replay.GetProperty("NewRevisionId")));

        using (var stale = SessionRequest(peerTicket, peer, "UPDATE", update))
        using (var response = await ocs.SendAsync(stale))
        {
            var (conflict, payloads) = await ReadReplyAsync(response);
            Assert.False(conflict.GetProperty("ChangeAccepted").GetBoolean());
            Assert.False(conflict.TryGetProperty("AppResponse", out _));
            Assert.True(JsonElement.DeepEquals(saved, conflict.GetProperty("NewRevisionId")));
            AssertBlobs(payloads, changes);
        }

        var (overlay, overlayBlobs) = await GetRevisionAsync(ocs, peerTicket, peer, PresentationPoll(baseRevision));
        Assert.Equal(PresentationFormat, overlay.GetProperty("RevisionFormat").GetString());
        AssertOverlay(saved, overlay, changes);
        AssertBlobs(overlayBlobs, changes);
        AssertPresentationTitle(await owner.GetByteArrayAsync(PresentationPath), UpdatedTitle);

        foreach (var (memberTicket, member) in new[] { (ticket, writer), (peerTicket, peer) })
        {
            using var leave = SessionRequest(memberTicket, member, "LEAVE_SESSION", "{}");
            using var response = await ocs.SendAsync(leave);
            await ReadReplyAsync(response);
        }
        var freshTicket = await fixture.GetTicketAsync(owner);
        var fresh = await JoinPresentationAsync(ocs, freshTicket, Guid.NewGuid().ToString("B"));
        Assert.NotEqual(writer.SessionId, fresh.SessionId);
        var (reopened, reopenedBlobs) = await GetRevisionAsync(ocs, freshTicket, fresh, PresentationPoll());
        Assert.Equal(2, reopened.GetProperty("RevisionContentFormat").GetInt32());
        var reopenedSlide = ReadPresentationBlob(PresentationParts(reopened)[WireSlide], reopenedBlobs);
        Assert.Equal(UpdatedTitle, Assert.Single(reopenedSlide.Descendants(DrawingXml + "t")).Value);
    }

    [Fact]
    public async Task PowerPoint_adds_a_slide_by_reusing_wire_relationships_without_uploading_them_again()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true, originalWorkbook: CreateOcsPresentation(),
            documentPath: PresentationPath);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var writerLock = await OpenPresentationWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinPresentationAsync(ocs, ticket, writerLock.ClientId.ToString("B"));
        var (snapshot, blobs) = await GetRevisionAsync(ocs, ticket, writer, PresentationPoll());
        var revision = snapshot.GetProperty("NewRevisionId");
        var parts = PresentationParts(snapshot);
        const string main = "ppt/presentation.xml";
        const string links = "ppt/_rels/presentation.xml.rels";
        const string second = "ppt/slides/slide_101_11223344.xml";
        const string secondLinks = "ppt/slides/_rels/slide_101_11223344.xml.rels";
        const string relationship = "rIdNewSlide";
        var deck = ReadPresentationBlob(parts[main], blobs);
        deck.Root!.Element(PresentationXml + "sldIdLst")!.Add(new XElement(PresentationXml + "sldId",
            new XAttribute("id", 257), new XAttribute(XName.Get("id", OfficeRelationships), relationship)));
        var rels = ReadPresentationBlob(parts[links], blobs);
        rels.Root!.Add(new XElement(rels.Root.Name.Namespace + "Relationship",
            new XAttribute("Id", relationship), new XAttribute("Type", OfficeRelationships + "/slide"),
            new XAttribute("Target", second["ppt/".Length..])));
        var slide = ReadPresentationBlob(parts[WireSlide], blobs);
        Assert.Single(slide.Descendants(DrawingXml + "t")).Value = UpdatedTitle;
        Assert.Single(slide.Descendants(Presentation2010Xml + "creationId")).SetAttributeValue("val", 0x11223344);
        var linksValue = parts["ppt/slides/_rels/slide_100_A1B2C3D4.xml.rels"];
        var id = linksValue.GetProperty("BlobReference").GetString()!;
        var reused = new UpdatePart(secondLinks, id, linksValue.GetProperty("Attributes").GetString()!,
            Assert.Single(blobs, blob => blob.Reference == id).Payload.ToArray());
        UpdatePart[] changes =
        [
            CreatePart(main, deck.ToString(SaveOptions.DisableFormatting)),
            CreatePart(links, rels.ToString(SaveOptions.DisableFormatting)),
            CreatePart(second, slide.ToString(SaveOptions.DisableFormatting)),
            reused,
        ];
        using var request = SessionRequestWithBlobs(ticket, writer, "UPDATE", PresentationUpdate(revision, changes),
            changes[..^1]);
        using var response = await ocs.SendAsync(request);
        var (accepted, result) = await ReadReplyAsync(response);
        Assert.True(accepted.GetProperty("ChangeAccepted").GetBoolean());
        AssertPresentationResult(accepted, result);
        var (overlay, payloads) = await GetRevisionAsync(ocs, ticket, writer, PresentationPoll(revision));
        AssertOverlay(AssertNextRevision(revision, accepted), overlay, changes);
        AssertBlobs(payloads, changes);

        using var download = new MemoryStream(await owner.GetByteArrayAsync(PresentationPath));
        using var package = PresentationDocument.Open(download, false);
        var slides = package.PresentationPart!.SlideParts.ToArray();
        Assert.Equal(2, slides.Length);
        Assert.All(slides, saved => Assert.NotNull(saved.SlideLayoutPart?.SlideMasterPart?.ThemePart));
        Assert.Contains(slides, saved => saved.Slide?.Descendants<A.Text>().Any(title => title.Text == UpdatedTitle) == true);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task PowerPoint_update_rejects_malformed_part_names_and_attributes(bool invalidName)
    {
        var original = CreateOcsPresentation();
        await using var fixture = await Fixture.StartAsync(enabled: true, originalWorkbook: original, documentPath: PresentationPath);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var writerLock = await OpenPresentationWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinPresentationAsync(ocs, ticket, writerLock.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer, PresentationPoll());
        var revision = baseline.GetProperty("NewRevisionId");
        var part = CreatePart(PresentationManifest, SparsePresentationManifest);
        byte[] truncatedAttributes = [.. Convert.FromBase64String(part.Attributes), .. new byte[8]];
        var invalid = invalidName ? part with { Key = "ppt/../" + part.Key }
            : part with { Attributes = Convert.ToBase64String(truncatedAttributes) };

        using var request = SessionRequestWithBlobs(ticket, writer, "UPDATE", PresentationUpdate(revision, [invalid]), [invalid]);
        await AssertRejectedAsync(ocs, request, HttpStatusCode.BadRequest);
        var (unchanged, blobs) = await GetRevisionAsync(ocs, ticket, writer, PresentationPoll(revision));
        AssertOverlay(revision, unchanged, []);
        Assert.Empty(blobs);
        Assert.Equal(original, await owner.GetByteArrayAsync(PresentationPath));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Join_rejects_formats_for_the_other_document_kind(bool presentation)
    {
        await using var fixture = presentation
            ? await Fixture.StartAsync(enabled: true, originalWorkbook: CreateOcsPresentation(), documentPath: PresentationPath)
            : await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        using var request = presentation ? JoinRequest(ticket) : PresentationJoinRequest(ticket, Guid.NewGuid().ToString("B"));
        await AssertRejectedAsync(ocs, request, HttpStatusCode.NotImplemented);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void PowerPoint_omits_the_optional_application_result_when_the_blob_is_suppressed(bool noBlobs)
    {
        var known = BlobChecksum("""{"Result":1}"""u8.ToArray());
        var options = OcsBlobOptions.Parse(JsonSerializer.SerializeToElement(new
        {
            BlobOptions = new[] { new { NoBlobsInResponse = noBlobs, AlreadyKnownBlobs = noBlobs ? Array.Empty<string>() : [known] } },
        }), update: true);
        var control = new Dictionary<string, object>();
        var reply = OcsPresentation.Acknowledge(control, options);
        Assert.False(control.ContainsKey("AppResponse"));
        Assert.Empty(reply.Blobs);
    }

    private static void AssertPresentationResult(JsonElement control, List<Blob> blobs)
    {
        var id = Assert.Single(control.GetProperty("AppResponse").EnumerateArray()).GetString();
        var result = Assert.Single(blobs);
        Assert.Equal(id, result.Reference);
        Assert.Equal(BlobChecksum(result.Payload.ToArray()), id);
        using var document = JsonDocument.Parse(result.Payload);
        Assert.Equal(1, document.RootElement.GetProperty("Result").GetInt32());
    }

    private static Task<CellBridgeDocumentSession> OpenPresentationWriterAsync(HttpClient client) =>
        CellBridgeDocumentSession.OpenAsync(new HttpCellBridgeTransport(client, new Uri(Origin)),
            new Uri(Origin + PresentationPath), new CellBridgeDocumentSessionOptions
            {
                Mode = CellBridgeDocumentSessionMode.EagerWriter,
                EnableRealTime = false,
                AutomaticallyRenewParticipation = false,
            });

    private static async Task<Session> JoinPresentationAsync(HttpClient client, Ticket ticket, string clientId)
    {
        using var request = PresentationJoinRequest(ticket, clientId);
        using var response = await client.SendAsync(request);
        var (control, blobs) = await ReadReplyAsync(response);
        Assert.Equal(PresentationFormat, control.GetProperty("SessionFormat").GetString());
        Assert.Empty(blobs);
        return new(clientId, ReadResponseHeader(response, SessionHeader), ReadResponseHeader(response, ParticipantHeader),
            ReadResponseHeader(response, SessionTokenHeader));
    }

    private static HttpRequestMessage PresentationJoinRequest(Ticket ticket, string clientId) =>
        OcsRequest(ticket, "JOIN_SESSION", clientId, Frame(JsonSerializer.Serialize(new
        {
            SupportedFormats = new[] { PresentationFormat, PresentationFormatV1 },
            CanAcceptCollabFormatChange = true,
            ClientJoinRequestMetadata = new[] { new { OfficeClientId = new[] { Guid.NewGuid() } } },
            ClientRequestMetadata = new[] { new { OfficeSessionId = new[] { Guid.NewGuid() } } },
        })));

    private static string PresentationPoll(JsonElement? revision = null) => JsonSerializer.Serialize(new
    {
        BaseRevisionId = revision is { } value ? new[] { value } : [],
        BaseFormat = PresentationFormat,
        RequestedFormat = PresentationFormat,
    });

    private static string PresentationUpdate(JsonElement revision, UpdatePart[] parts) => JsonSerializer.Serialize(new
    {
        RequestId = "ppt-title-update",
        RequestedFormat = PresentationFormat,
        BaseFormat = PresentationFormat,
        UpdateFormat = PresentationFormat,
        BaseRevisionId = new[] { revision },
        GetNewRevisionContent = true,
        UpdateDictionaryFormat = 1,
        UpdateDictionary = new
        {
            Items = parts.Select(part => new
            {
                part.Key,
                Value = new[] { new { part.BlobReference, BlobSize = part.Payload.Length, part.Attributes } },
            }),
        },
        ClientRequestMetadata = new[] { new { OfficeSessionId = new[] { Guid.NewGuid() } } },
    });

    private static Dictionary<string, JsonElement> PresentationParts(JsonElement control) =>
        control.GetProperty("RevisionContent").GetProperty("Items").EnumerateArray().ToDictionary(
            item => item.GetProperty("Key").GetString()!,
            item => Assert.Single(item.GetProperty("Value").EnumerateArray()), StringComparer.Ordinal);

    private static XDocument ReadPresentationBlob(JsonElement value, List<Blob> blobs)
    {
        var reference = value.GetProperty("BlobReference").GetString();
        var payload = Assert.Single(blobs, blob => blob.Reference == reference).Payload.ToArray();
        Assert.Equal(value.GetProperty("BlobSize").GetInt32(), payload.Length);
        Assert.Equal(reference, BlobChecksum(payload));
        var attributes = Convert.FromBase64String(value.GetProperty("Attributes").GetString()!);
        var method = BinaryPrimitives.ReadUInt16LittleEndian(attributes.AsSpan(2));
        using var bytes = new MemoryStream(payload);
        if (method == 0) return XDocument.Load(bytes);
        Assert.Equal(8, method);
        using var deflated = new DeflateStream(bytes, CompressionMode.Decompress);
        return XDocument.Load(deflated);
    }

    private static void AssertPresentationTarget(Dictionary<string, JsonElement> parts, List<Blob> blobs,
        string relationshipsPart, string type, string target)
    {
        var document = ReadPresentationBlob(parts[relationshipsPart], blobs);
        XNamespace relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
        var relationship = Assert.Single(document.Root!.Elements(relationships + "Relationship"),
            element => (string?)element.Attribute("Type") == OfficeRelationships + "/" + type);
        Assert.Equal(target, (string?)relationship.Attribute("Target"));
    }

    private static byte[] CreateOcsPresentation()
    {
        using var bytes = new MemoryStream();
        bytes.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
        bytes.Position = 0;
        using (var zip = new ZipArchive(bytes, ZipArchiveMode.Update, leaveOpen: true))
        {
            foreach (var (path, creationId) in new (string, uint)[]
            {
                (PresentationSlide, 0xA1B2C3D4),
                ("ppt/slideMasters/slideMaster1.xml", 0xABCDE123),
                ("ppt/slideLayouts/slideLayout1.xml", 0x1234ABCD),
            })
            {
                var entry = zip.GetEntry(path)!;
                XDocument part;
                using (var input = entry.Open()) part = XDocument.Load(input);
                var slideData = part.Root!.Element(PresentationXml + "cSld")!;
                slideData.Add(new XElement(PresentationXml + "extLst", new XElement(PresentationXml + "ext",
                    new XAttribute("uri", "{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"),
                    new XElement(Presentation2010Xml + "creationId", new XAttribute(XNamespace.Xmlns + "p14", Presentation2010Xml),
                        new XAttribute("val", creationId)))));
                if (path == PresentationSlide)
                    slideData.Element(PresentationXml + "spTree")!.Add(XElement.Parse($"""
                        <p:sp xmlns:p="{PresentationXml}" xmlns:a="{DrawingXml}">
                          <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
                          <p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{InitialTitle}</a:t></a:r></a:p></p:txBody>
                        </p:sp>
                        """));
                entry.Delete();
                using var output = zip.CreateEntry(path).Open();
                part.Save(output, SaveOptions.DisableFormatting);
            }
        }
        return bytes.ToArray();
    }

    private static void AssertPresentationTitle(byte[] bytes, string title)
    {
        using var stream = new MemoryStream(bytes);
        using var package = PresentationDocument.Open(stream, false);
        var presentation = Assert.IsType<PresentationPart>(package.PresentationPart);
        var slide = Assert.Single(presentation.SlideParts);
        var content = slide.Slide;
        Assert.NotNull(content);
        Assert.Equal(title, Assert.Single(content.Descendants<A.Text>()).Text);
        Assert.NotNull(slide.SlideLayoutPart?.SlideMasterPart?.ThemePart?.Theme);
    }
}
