using System.Buffers.Binary;
using System.IO.Compression;
using System.IO.Hashing;
using System.Net;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using CellBridge.Client;
using CellBridge.Client.Excel;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    private const string WorksheetPart = "xl/worksheets/sheet1.xml";
    private const string RevisionIndexPart = "alt/xl/revisionEx/revIndex.xml";
    private const string RevisionStreamPart = "alt/xl/revisionEx/revStream1.xml";
    private const string SpreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string RevisionRelationships = "http://schemas.microsoft.com/office/2014/relationships";
    private const string RevisionNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
    private const string Revision10Namespace = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10";
    private const string RevisionDocumentId = "test-document";
    private const string EditId = "{11111111-1111-1111-1111-111111111111}";
    private const string SheetUid = "{00000000-0000-0000-0000-000000000000}";
    private const string EndpointId = "{22222222-2222-2222-2222-222222222222}";
    private const string EditTime = "2026-01-02T03:04:05";
    private const string CellEdit = """<c r="B2"><c><v>42</v></c></c><l ur="vba"/>""";

    [Fact]
    public async Task Staged_revision_reaches_a_peer_before_the_checkpoint_and_replay_preserves_the_saved_version()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        await fixture.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
        var publications = new OfficeFilePublicationProbe(fixture.Documents);
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var clientId = excel.ClientId.ToString("B");
        var ticket = await fixture.GetTicketAsync(owner);
        var peerTicket = await fixture.GetTicketAsync(editor);
        var writer = await JoinAsync(ocs, ticket, clientId);
        var peer = await JoinAsync(ocs, peerTicket);
        Assert.Equal(writer.SessionId, peer.SessionId);
        var (baseline, _) = await GetRevisionAsync(ocs, peerTicket, peer);
        var baseRevision = baseline.GetProperty("NewRevisionId");
        var liveParts = CreateRevisionParts();
        var stream = Assert.Single(liveParts, part => part.Key == RevisionStreamPart);

        await StageAsync(ocs, ticket, writer, liveParts);
        using (var unpublished = BlobRequest(peerTicket, peer, "GET_BLOBS", [stream]))
            await AssertBlobsMissingAsync(ocs, unpublished);

        var clockPrefix = Guid.NewGuid();
        var edit = UpdateControl(baseRevision, clientId, clockPrefix, 1, "live-edit", liveParts);
        var live = await AcceptUpdateAsync(ocs, ticket, writer, edit);
        var liveRevision = AssertNextRevision(baseRevision, live);
        Assert.True(JsonElement.DeepEquals(baseRevision, SavedRevision(live)));
        AssertNoUpdateContent(live);
        var (liveOverlay, liveBlobs) = await GetRevisionAsync(ocs, peerTicket, peer, PollControl(baseRevision));
        AssertOverlay(liveRevision, liveOverlay, liveParts);
        AssertBlobs(liveBlobs, liveParts);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));

        var savedWorkbook = CreateSavedWorkbookPart();
        var checkpointParts = new[] { CreateRevisionIndex(saved: true), CreateWorksheetPart(), savedWorkbook };
        await StageAsync(ocs, ticket, writer, checkpointParts);
        Assert.Empty(publications.Observed);
        var save = UpdateControl(liveRevision, clientId, clockPrefix, 2, "checkpoint", checkpointParts);
        var saved = await AcceptUpdateAsync(ocs, ticket, writer, save);
        var savedRevision = AssertNextRevision(liveRevision, saved);
        Assert.True(JsonElement.DeepEquals(savedRevision, SavedRevision(saved)));
        AssertNoUpdateContent(saved);
        var committed = await fixture.Documents.GetDocumentMetadataAsync(fixture.Head.ResourceId, TestActor.Value);
        Assert.Equal(fixture.Head.ContentVersion + 1, committed.ContentVersion);
        Assert.Equal(fixture.Head.LatestRevisionNumber + 1, committed.LatestRevisionNumber);
        publications.AssertSingle(committed);

        var (savedOverlay, savedBlobs) = await GetRevisionAsync(ocs, peerTicket, peer, PollControl(liveRevision));
        AssertOverlay(savedRevision, savedOverlay, checkpointParts);
        AssertBlobs(savedBlobs, checkpointParts);
        var worksheet = Assert.Single(checkpointParts, part => part.Key == "main/" + WorksheetPart);
        using (var getBlobs = BlobRequest(peerTicket, peer, "GET_BLOBS", [worksheet, stream]))
        using (var response = await ocs.SendAsync(getBlobs))
        {
            var (_, blobs) = await ReadReplyAsync(response);
            AssertBlobs(blobs, [worksheet, stream]);
        }

        using var download = await owner.GetAsync(WorkbookPath);
        Assert.Equal(HttpStatusCode.OK, download.StatusCode);
        var tag = Assert.IsType<System.Net.Http.Headers.EntityTagHeaderValue>(download.Headers.ETag);
        var workbook = await download.Content.ReadAsByteArrayAsync();
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(workbook, 1, "B2")).Value);
        Assert.Equal(worksheet.Payload, ReadZipMember(workbook, WorksheetPart).Payload.ToArray());
        Assert.Equal(savedWorkbook.Payload, ReadZipMember(workbook, WorkbookPart).Payload.ToArray());
        const string stylesPart = "xl/styles.xml";
        Assert.Equal(ReadZipMember(fixture.Workbook, stylesPart).Payload.ToArray(),
            ReadZipMember(workbook, stylesPart).Payload.ToArray());

        using (var extra = SessionRequestWithBlobs(ticket, writer, "UPDATE", save, [stream]))
            await AssertRejectedAsync(ocs, extra, HttpStatusCode.BadRequest);
        var replay = await AcceptUpdateAsync(ocs, ticket, writer, save, replay: true);
        Assert.True(JsonElement.DeepEquals(savedRevision, replay.GetProperty("NewRevisionId")));
        Assert.True(JsonElement.DeepEquals(saved.GetProperty("LastKnownHostState"), replay.GetProperty("LastKnownHostState")));
        Assert.True(Assert.Single(replay.GetProperty("ContainsChangeOnlyFromThisUpdate").EnumerateArray()).GetBoolean());
        AssertNoUpdateContent(replay);
        var changedReplay = UpdateControl(liveRevision, clientId, clockPrefix, 3, "checkpoint", checkpointParts);
        using (var mismatch = SessionRequest(ticket, writer, "UPDATE", changedReplay))
            await AssertRejectedAsync(ocs, mismatch, HttpStatusCode.Conflict);
        var (afterReplay, afterReplayBlobs) = await GetRevisionAsync(ocs, peerTicket, peer, PollControl(savedRevision));
        AssertOverlay(savedRevision, afterReplay, []);
        Assert.Empty(afterReplayBlobs);
        using var afterDownload = await owner.GetAsync(WorkbookPath);
        Assert.Equal(HttpStatusCode.OK, afterDownload.StatusCode);
        Assert.Equal(tag, afterDownload.Headers.ETag);
        Assert.Equal(workbook, await afterDownload.Content.ReadAsByteArrayAsync());
        publications.AssertSingle(committed);
    }

    [Fact]
    public async Task Native_checkpoint_preserves_the_uploaded_cell_value_when_the_live_log_differs()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var start = baseline.GetProperty("NewRevisionId");
        var parts = CreateRevisionParts();
        await StageAsync(ocs, ticket, writer, parts);
        var prefix = Guid.NewGuid();
        var update = UpdateControl(start, writer.ClientId, prefix, 1, "live", parts);
        var pending = AssertNextRevision(start, await AcceptUpdateAsync(ocs, ticket, writer, update));
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));

        var worksheet = CreatePart("main/" + WorksheetPart, $"""
                <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
                  <row r="2"><c r="B2"><v>43</v></c></row>
                </sheetData></worksheet>
                """);
        UpdatePart[] save = [CreateRevisionIndex(saved: true), CreateSavedWorkbookPart(), worksheet];
        await StageAsync(ocs, ticket, writer, save);
        var control = UpdateControl(pending, writer.ClientId, prefix, 2, "native-checkpoint", save);
        var accepted = await AcceptUpdateAsync(ocs, ticket, writer, control);
        Assert.True(JsonElement.DeepEquals(AssertNextRevision(pending, accepted), SavedRevision(accepted)));

        var download = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(43), Assert.Single(ExcelWorkbook.ReadRange(download, 1, "B2")).Value);
        Assert.Equal(worksheet.Payload, ReadZipMember(download, WorksheetPart).Payload.ToArray());
    }

    [Theory]
    [InlineData(true, 1)]
    [InlineData(false, 0)]
    [InlineData(false, 1)]
    public async Task Idle_update_keeps_the_host_and_room_revision_unchanged(bool includeDictionary, int format)
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var revision = baseline.GetProperty("NewRevisionId");
        var idle = UpdateControl(revision, writer.ClientId, Guid.NewGuid(), 1, "idle", []);
        if (!includeDictionary)
        {
            idle = JsonSerializer.Serialize(new
            {
                RequestId = "post-save",
                BaseRevisionId = new[] { revision },
                UpdateDictionaryFormat = format,
                GetNewRevisionContent = true,
                BlobOptions = new[] { new { AlreadyKnownBlobs = Array.Empty<string>() } },
                ClockData = new[] { new { ClientId = writer.ClientId, ClockPrefix = Guid.NewGuid(), ClockValue = 1 } },
                ClientRequestMetadata = new[] { new { OfficeSessionId = new[] { Guid.NewGuid() } } }
            });
        }
        using var request = SessionRequest(ticket, writer, "UPDATE", idle);
        using var response = await ocs.SendAsync(request);
        var (control, blobs) = await ReadReplyAsync(response);
        Assert.Empty(control.EnumerateObject());
        Assert.Empty(blobs);
        var (unchanged, _) = await GetRevisionAsync(ocs, ticket, writer, PollControl(revision));
        AssertOverlay(revision, unchanged, []);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Forced_revision_request_conflicts_until_a_native_checkpoint(bool conditional)
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var revision = baseline.GetProperty("NewRevisionId");
        var prefix = Guid.NewGuid();
        var (live, parts) = await AcceptPendingCellEditAsync(ocs, ticket, writer, revision, prefix);
        var force = conditional
            ? JsonSerializer.Serialize(new { BaseRevisionId = new[] { live },
                ForceSynchronizeIfConditions = new[] { new { OcsRevisionNotOnHost = new[] { live } } } })
            : JsonSerializer.Serialize(new { BaseRevisionId = new[] { live }, ForceHostSaveBeforeReturn = true });
        using (var request = RevisionRequest(ticket, writer, force))
            await AssertRejectedAsync(ocs, request, HttpStatusCode.Conflict);
        var (unchanged, liveBlobs) = await GetRevisionAsync(ocs, ticket, writer, PollControl(revision));
        AssertOverlay(live, unchanged, parts);
        AssertBlobs(liveBlobs, parts);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));

        var saved = await SendPendingCellCheckpointAsync(ocs, ticket, writer, live, prefix);
        var (synchronized, _) = await GetRevisionAsync(ocs, ticket, writer, force);
        Assert.True(JsonElement.DeepEquals(saved, synchronized.GetProperty("NewRevisionId")));
        Assert.True(JsonElement.DeepEquals(saved, synchronized.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));
        var workbook = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(workbook, 1, "B2")).Value);
    }

    [Fact]
    public async Task Last_leave_conflicts_and_a_new_participant_can_recover_the_pending_revision()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var peer = await JoinAsync(ocs, ticket, Guid.NewGuid().ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var start = baseline.GetProperty("NewRevisionId");
        var (live, parts) = await AcceptPendingCellEditAsync(ocs, ticket, writer, start);
        const string leaveControl = """{"LastKnownHostStateRequired":true}""";
        using (var departure = SessionRequest(ticket, writer, "LEAVE_SESSION", leaveControl))
        using (var response = await ocs.SendAsync(departure))
        {
            var (left, blobs) = await ReadReplyAsync(response);
            Assert.Empty(blobs);
            Assert.True(JsonElement.DeepEquals(start, SavedRevision(left)));
        }

        var (pending, changes) = await GetRevisionAsync(ocs, ticket, peer, PollControl(start));
        AssertOverlay(live, pending, parts);
        AssertBlobs(changes, parts);
        using (var last = SessionRequest(ticket, peer, "LEAVE_SESSION", leaveControl))
            await AssertRejectedAsync(ocs, last, HttpStatusCode.Conflict);
        using (var departed = RevisionRequest(ticket, peer, PollControl(start)))
            await AssertRejectedAsync(ocs, departed, HttpStatusCode.Conflict);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));

        var join = JsonNode.Parse(JoinControl)!.AsObject();
        join["OCSSessionId"] = new JsonArray(JsonValue.Create(writer.SessionId));
        using var rejoin = OcsRequest(ticket, "JOIN_EXISTING_SESSION", writer.ClientId, Frame(join.ToJsonString()));
        using var joined = await ocs.SendAsync(rejoin);
        var (acknowledged, _) = await ReadReplyAsync(joined);
        Assert.Equal(1, acknowledged.GetProperty("ConnectedClientCount").GetInt32());
        var recovered = new Session(writer.ClientId, ReadResponseHeader(joined, SessionHeader),
            ReadResponseHeader(joined, ParticipantHeader), ReadResponseHeader(joined, SessionTokenHeader));
        Assert.Equal(writer.SessionId, recovered.SessionId);
        Assert.NotEqual(writer.ParticipantId, recovered.ParticipantId);
        var (recoveredRevision, recoveredBlobs) = await GetRevisionAsync(ocs, ticket, recovered, PollControl(start));
        AssertOverlay(live, recoveredRevision, parts);
        AssertBlobs(recoveredBlobs, parts);
        var saved = await SendPendingCellCheckpointAsync(ocs, ticket, recovered, live, Guid.NewGuid(), clock: 1);
        var workbook = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(workbook, 1, "B2")).Value);
        using var finalLeave = SessionRequest(ticket, recovered, "LEAVE_SESSION", leaveControl);
        using var finished = await ocs.SendAsync(finalLeave);
        var (state, finalBlobs) = await ReadReplyAsync(finished);
        Assert.True(JsonElement.DeepEquals(saved, SavedRevision(state)));
        Assert.Empty(finalBlobs);
    }

    [Fact]
    public async Task Update_requires_a_valid_session_and_the_matching_Excel_lock_subject_and_client()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        await fixture.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var editorTicket = await fixture.GetTicketAsync(editor);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var unmatchedClient = await JoinAsync(ocs, ticket, Guid.NewGuid().ToString("B"));
        var unmatchedSubject = await JoinAsync(ocs, editorTicket, writer.ClientId);
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var revision = baseline.GetProperty("NewRevisionId");
        var parts = CreateRevisionParts();
        await StageAsync(ocs, ticket, writer, parts);

        var prefix = Guid.NewGuid();
        var edit = UpdateControl(revision, writer.ClientId, prefix, 1, "edit", parts);
        using (var invalid = SessionRequest(ticket, writer with { Token = ChangeToken(writer.Token) }, "UPDATE", edit))
            await AssertRejectedAsync(ocs, invalid, HttpStatusCode.Unauthorized);
        var wrongClientEdit = UpdateControl(revision, unmatchedClient.ClientId, prefix, 1, "edit", parts);
        using (var wrongClient = SessionRequestWithBlobs(ticket, unmatchedClient, "UPDATE", wrongClientEdit, parts))
            await AssertRejectedAsync(ocs, wrongClient, HttpStatusCode.Conflict);
        using (var wrongSubject = SessionRequestWithBlobs(editorTicket, unmatchedSubject, "UPDATE", edit, parts))
            await AssertRejectedAsync(ocs, wrongSubject, HttpStatusCode.Conflict);

        var (unchanged, blobs) = await GetRevisionAsync(ocs, ticket, writer, PollControl(revision));
        AssertOverlay(revision, unchanged, []);
        Assert.Empty(blobs);
        AssertNextRevision(revision, await AcceptUpdateAsync(ocs, ticket, writer, edit));
    }

    [Theory]
    [InlineData("hash")]
    [InlineData("method")]
    [InlineData("crc")]
    [InlineData("expanded length")]
    [InlineData("compressed length")]
    [InlineData("truncated DEFLATE")]
    public async Task Corrupt_alternate_member_cannot_advance_the_room_or_publish_main_parts(string corruption)
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var revision = baseline.GetProperty("NewRevisionId");
        var valid = CreatePart("alt/xl/revisionEx/native-state.bin", "opaque alternate data");
        var attributes = Convert.FromBase64String(valid.Attributes);
        byte[] payload = valid.Payload;
        switch (corruption)
        {
            case "method":
                BinaryPrimitives.WriteUInt16LittleEndian(attributes.AsSpan(2), 99);
                break;
            case "crc":
                attributes[4] ^= 1;
                break;
            case "expanded length":
                attributes[8] ^= 1;
                break;
            case "compressed length":
                attributes[12] ^= 1;
                break;
            case "truncated DEFLATE":
                payload = payload[..^2];
                BinaryPrimitives.WriteUInt32LittleEndian(attributes.AsSpan(12), (uint)payload.Length);
                break;
        }
        var corrupt = valid with
        {
            BlobReference = corruption == "hash" ? BlobChecksum([0]) : BlobChecksum(payload),
            Attributes = Convert.ToBase64String(attributes),
            Payload = payload,
        };
        var worksheet = CreateWorksheetPart();
        var prefix = Guid.NewGuid();
        UpdatePart[] invalidParts = [worksheet, corrupt];
        var edit = UpdateControl(revision, writer.ClientId, prefix, 1, "native-checkpoint", invalidParts);
        using (var request = SessionRequestWithBlobs(ticket, writer, "UPDATE", edit, invalidParts))
            await AssertRejectedAsync(ocs, request, HttpStatusCode.BadRequest);

        var (unchanged, blobs) = await GetRevisionAsync(ocs, ticket, writer, PollControl(revision));
        AssertOverlay(revision, unchanged, []);
        Assert.Empty(blobs);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));
        UpdatePart[] corrected = [worksheet, valid];
        await StageAsync(ocs, ticket, writer, corrected);
        var retry = UpdateControl(revision, writer.ClientId, prefix, 1, "native-checkpoint", corrected);
        var saved = await AcceptUpdateAsync(ocs, ticket, writer, retry);
        Assert.True(JsonElement.DeepEquals(AssertNextRevision(revision, saved), SavedRevision(saved)));
    }

    [Fact]
    public async Task Multi_sheet_formula_format_and_structure_survive_a_native_checkpoint_and_reopen()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        await fixture.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var peerTicket = await fixture.GetTicketAsync(editor);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var peer = await JoinAsync(ocs, peerTicket);
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var start = baseline.GetProperty("NewRevisionId");
        const string secondSheetUid = "{44444444-4444-4444-4444-444444444444}";
        const string summarySheetUid = "{55555555-5555-5555-5555-555555555555}";
        const string alternateState = "xl/revisionEx/native-state.bin";
        UpdatePart[] logs =
        [
            .. CreateRevisionParts().Where(part => part.Key is not (RevisionIndexPart or RevisionStreamPart)),
            CreateTwoEditRevisionIndex(),
            CreatePart(RevisionStreamPart, $"""
                <revStream xmlns="{RevisionNamespace}">
                  <xrr rev="1" uid="{EditId}" sh="{summarySheetUid}" genVer="47" genBld="16.0.0.0" author="Example" time="{EditTime}">
                    <sheetInsert sh="{secondSheetUid}" name="Inputs" after="1"/>
                    <c r="B2"><c s="1"><f>Inputs!A2*2</f><v>42</v></c></c>
                  </xrr>
                  <ext:metadata xmlns:ext="urn:extension"><xrr rev="999"/></ext:metadata>
                  <xrr rev="2" uid="{SecondEditId}" sh="{secondSheetUid}" genVer="47" genBld="16.0.0.0" author="Example" time="{EditTime}">
                    <rowInsert ref="2:2"/><c r="A2"><c><v>21</v></c></c>
                  </xrr>
                </revStream>
                """),
            CreatePart("alt/" + alternateState, "\0\u0001opaque native state"),
        ];

        var prefix = Guid.NewGuid();
        await StageAsync(ocs, ticket, writer, logs);
        var edit = UpdateControl(start, writer.ClientId, prefix, 1, "multi-sheet-edit", logs);
        var accepted = await AcceptUpdateAsync(ocs, ticket, writer, edit);
        var live = AssertNextRevision(start, accepted);
        Assert.True(JsonElement.DeepEquals(start, SavedRevision(accepted)));
        var (liveOverlay, liveBlobs) = await GetRevisionAsync(ocs, peerTicket, peer, PollControl(start));
        AssertOverlay(live, liveOverlay, logs);
        AssertBlobs(liveBlobs, logs);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));

        const string newSheet = "xl/worksheets/sheet2.xml";
        const string stylesPart = "xl/styles.xml";
        const string workbookRelationships = "xl/_rels/workbook.xml.rels";
        XNamespace spreadsheet = SpreadsheetNamespace;
        using var originalZip = new ZipArchive(new MemoryStream(fixture.Workbook));
        XDocument LoadPart(string path)
        {
            using var stream = originalZip.GetEntry(path)!.Open();
            return XDocument.Load(stream);
        }
        var styles = LoadPart(stylesPart);
        var cellFormats = styles.Root!.Element(spreadsheet + "cellXfs")!;
        cellFormats.SetAttributeValue("count", 2);
        var numberFormat = new XElement(cellFormats.Elements().Single());
        numberFormat.SetAttributeValue("numFmtId", 4);
        numberFormat.SetAttributeValue("applyNumberFormat", 1);
        cellFormats.Add(numberFormat);
        var types = LoadPart("[Content_Types].xml");
        types.Root!.Add(new XElement(types.Root.Name.Namespace + "Override",
            new XAttribute("PartName", "/" + newSheet),
            new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")));
        var relationships = LoadPart(workbookRelationships);
        relationships.Root!.Add(new XElement(relationships.Root.Name.Namespace + "Relationship",
            new XAttribute("Id", "rId3"), new XAttribute("Type", OfficeRelationships + "/worksheet"),
            new XAttribute("Target", "worksheets/sheet2.xml")));
        UpdatePart[] checkpoint =
        [
            CreateTwoEditRevisionIndex(saved: 2),
            CreatePart("main/[Content_Types].xml", types.ToString(SaveOptions.DisableFormatting)),
            CreatePart("main/" + workbookRelationships, relationships.ToString(SaveOptions.DisableFormatting)),
            CreatePart("main/" + stylesPart, styles.ToString(SaveOptions.DisableFormatting)),
            CreatePart("main/" + WorkbookPart, $"""
                <workbook xmlns="{SpreadsheetNamespace}" xmlns:r="{OfficeRelationships}"
                  xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                  xmlns:xr="{RevisionNamespace}" xmlns:xr10="{Revision10Namespace}" mc:Ignorable="xr xr10">
                  <xr:revisionPtr revIDLastSave="2" documentId="{RevisionDocumentId}" xr10:uidLastSave="{SecondEditId}"/>
                  <sheets>
                    <sheet name="Summary" sheetId="1" r:id="rId1"/>
                    <sheet name="Inputs" sheetId="2" r:id="rId3"/>
                  </sheets>
                </workbook>
                """),
            CreatePart("main/" + WorksheetPart, $"""
                <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
                  <row r="2"><c r="B2" s="1"><f>Inputs!A2*2</f><v>42</v></c></row>
                </sheetData></worksheet>
                """),
            CreatePart("main/" + newSheet, $"""
                <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
                  <row r="1"><c r="A1" t="inlineStr"><is><t>Quantity</t></is></c></row>
                  <row r="2"><c r="A2"><v>21</v></c></row>
                </sheetData></worksheet>
                """),
        ];
        await StageAsync(ocs, ticket, writer, checkpoint);
        var save = UpdateControl(live, writer.ClientId, prefix, 2, "multi-sheet-checkpoint", checkpoint);
        var saved = await AcceptUpdateAsync(ocs, ticket, writer, save);
        var committed = AssertNextRevision(live, saved);
        Assert.True(JsonElement.DeepEquals(committed, SavedRevision(saved)));
        var (savedOverlay, savedBlobs) = await GetRevisionAsync(ocs, peerTicket, peer, PollControl(live));
        AssertOverlay(committed, savedOverlay, checkpoint);
        AssertBlobs(savedBlobs, checkpoint);

        await using var reopened = await OpenExcelWriterAsync(editor);
        var package = reopened.GetSnapshot().Package;
        Assert.Equal(await owner.GetByteArrayAsync(WorkbookPath), package);
        foreach (var part in checkpoint.Where(part => part.Key.StartsWith("main/", StringComparison.Ordinal)))
            Assert.Equal(part.Payload, ReadZipMember(package, part.Key[5..]).Payload.ToArray());
        using (var zip = new ZipArchive(new MemoryStream(package)))
        {
            Assert.Null(zip.GetEntry(RevisionStreamPart[4..]));
            Assert.Null(zip.GetEntry(alternateState));
        }
        var summary = Assert.Single(ExcelWorkbook.ReadRange(package, 1, "B2"));
        Assert.Equal(ExcelCellValue.Formula("Inputs!A2*2"), summary.Value);
        Assert.Equal(ExcelCellValue.Number(42), summary.CachedValue);
        Assert.Equal(1u, summary.StyleIndex);
        var inputs = ExcelWorkbook.ReadRange(package, 2, "A1:A2");
        Assert.Equal(ExcelCellValue.String("Quantity"), inputs[0].Value);
        Assert.Equal(ExcelCellValue.Number(21), inputs[1].Value);
    }

    [Fact]
    public async Task FssHttp_save_fences_staged_ocs_update_while_the_Excel_writers_remain_joined()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        await fixture.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        await using var external = await OpenExcelWriterAsync(editor);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var parts = CreateRevisionParts(saved: true).Concat([CreateWorksheetPart(), CreateSavedWorkbookPart()]).ToArray();
        await StageAsync(ocs, ticket, writer, parts);
        var edit = UpdateControl(baseline.GetProperty("NewRevisionId"), writer.ClientId, Guid.NewGuid(), 1,
            "staged-before-external-save", parts);

        var replacement = RewriteWorkbookPart(fixture.Workbook, CompressionLevel.Optimal, sheetName: "External");
        var committed = await external.TryCommitAsync(external.Revision, replacement);
        Assert.Equal(CellBridgeCommitStatus.Committed, committed.Status);
        using (var stale = SessionRequest(ticket, writer, "UPDATE", edit))
            await AssertRejectedAsync(ocs, stale, HttpStatusCode.Gone);
        Assert.Equal(replacement, await owner.GetByteArrayAsync(WorkbookPath));

        var joined = await JoinAsync(ocs, ticket, writer.ClientId);
        Assert.NotEqual(writer.SessionId, joined.SessionId);
        var (fresh, freshBlobs) = await GetRevisionAsync(ocs, ticket, joined);
        AssertWorkbookBlob(fresh, freshBlobs, ReadZipMember(replacement, WorkbookPart));
    }

    private static Task<CellBridgeDocumentSession> OpenExcelWriterAsync(HttpClient client) =>
        CellBridgeDocumentSession.OpenAsync(new HttpCellBridgeTransport(client, new Uri(Origin)),
            new Uri(Origin + WorkbookPath), new CellBridgeDocumentSessionOptions
            {
                Mode = CellBridgeDocumentSessionMode.EagerWriter,
                EnableRealTime = false,
                AutomaticallyRenewParticipation = false,
            });

    private static string PollControl(JsonElement revision) => JsonSerializer.Serialize(new
    {
        BaseRevisionId = new[] { revision },
        BaseFormat = "revStream",
        RequestedFormat = "revStream",
        RevisionStreamType = 0,
    });

    private static string UpdateControl(JsonElement revision, string client, Guid clockPrefix, int clock, string requestId,
        UpdatePart[] parts, bool getNewRevisionContent = false) => JsonSerializer.Serialize(new
    {
        RequestId = requestId,
        BaseRevisionId = new[] { revision },
        BaseFormat = "revStream",
        UpdateFormat = "revStream",
        RequestedFormat = "revStream",
        RevisionStreamType = 0,
        GetNewRevisionContent = getNewRevisionContent,
        UpdateDictionaryFormat = 1,
        UpdateDictionary = new
        {
            Items = parts.Select(part => new
            {
                part.Key,
                Value = new[] { new { part.BlobReference, BlobSize = part.Payload.Length, part.Attributes } },
            }),
        },
        ClockData = new[] { new { ClientId = client, ClockPrefix = clockPrefix.ToString("B"), ClockValue = clock } },
    });

    private static async Task StageAsync(HttpClient ocs, Ticket ticket, Session session, UpdatePart[] parts)
    {
        using var request = BlobRequest(ticket, session, "PUT_BLOBS", parts);
        using var response = await ocs.SendAsync(request);
        var (control, blobs) = await ReadReplyAsync(response);
        Assert.True(control.GetProperty("BlobTtl").GetInt32() > 0);
        Assert.Empty(blobs);
    }

    private static HttpRequestMessage BlobRequest(Ticket ticket, Session session, string operation, UpdatePart[] parts)
    {
        var control = JsonSerializer.Serialize(new { Blobs = parts.Select(part => part.BlobReference) });
        return operation == "PUT_BLOBS" ? SessionRequestWithBlobs(ticket, session, operation, control, parts)
            : SessionRequest(ticket, session, operation, control);
    }

    private static HttpRequestMessage SessionRequestWithBlobs(Ticket ticket, Session session, string operation,
        string control, UpdatePart[] parts)
    {
        using var bytes = new MemoryStream();
        var message = Frame(control);
        bytes.Write(message.AsSpan(0, message.Length - FrameHeaderBytes));
        Span<byte> header = stackalloc byte[FrameHeaderBytes];
        foreach (var part in parts)
        {
            var name = Encoding.UTF8.GetBytes($$"""{"BlobId":"{{part.BlobReference}}"}""");
            BinaryPrimitives.WriteUInt32BigEndian(header, BlobFrame);
            BinaryPrimitives.WriteUInt32BigEndian(header[4..], (uint)name.Length);
            BinaryPrimitives.WriteUInt64BigEndian(header[8..], (ulong)part.Payload.Length);
            bytes.Write(header);
            bytes.Write(name);
            bytes.Write(part.Payload);
        }
        bytes.Write(message.AsSpan(message.Length - FrameHeaderBytes));
        var request = SessionRequest(ticket, session, operation, control);
        request.Content!.Dispose();
        request.Content = OcsContent(bytes.ToArray());
        return request;
    }

    private static async Task AssertBlobsMissingAsync(HttpClient client, HttpRequestMessage request)
    {
        using var response = await client.SendAsync(request);
        Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        Assert.Equal("BlobsMissing", ReadResponseHeader(response, "MOCSI-BadRequestFailureReason"));
        AssertCachePolicy(response);
        Assert.Empty(await response.Content.ReadAsByteArrayAsync());
    }

    private static async Task<JsonElement> AcceptUpdateAsync(HttpClient client, Ticket ticket, Session session,
        string json, bool replay = false)
    {
        using var request = SessionRequest(ticket, session, "UPDATE", json);
        using var response = await client.SendAsync(request);
        var (control, blobs) = await ReadReplyAsync(response);
        Assert.True(control.GetProperty("ChangeAccepted").GetBoolean());
        Assert.Equal(replay, control.GetProperty("UpdateSkippedDueToReplay").GetBoolean());
        if (control.GetProperty("RevisionFormat").GetString() is PresentationFormat or PresentationFormatV1)
            AssertPresentationResult(control, blobs);
        else
        {
            Assert.False(control.TryGetProperty("AppResponse", out _));
            Assert.Empty(blobs);
        }
        return control;
    }

    private static JsonElement AssertNextRevision(JsonElement previous, JsonElement control)
    {
        var current = control.GetProperty("NewRevisionId");
        Assert.Equal(previous.GetProperty("SequenceNumber").GetInt64() + 1, current.GetProperty("SequenceNumber").GetInt64());
        Assert.Equal(previous.GetProperty("OCSSessionId").GetString(), current.GetProperty("OCSSessionId").GetString());
        return current;
    }

    private static JsonElement SavedRevision(JsonElement control) =>
        Assert.Single(control.GetProperty("LastKnownHostState").EnumerateArray()).GetProperty("OCSRevisionId");

    private static void AssertNoUpdateContent(JsonElement control)
    {
        Assert.False(control.TryGetProperty("NewRevisionContent", out _));
        Assert.False(control.TryGetProperty("NewRevisionContentFormat", out _));
    }

    private static void AssertOverlay(JsonElement revision, JsonElement control, UpdatePart[] parts)
    {
        Assert.Equal(1, control.GetProperty("RevisionContentFormat").GetInt32());
        Assert.True(JsonElement.DeepEquals(revision, control.GetProperty("NewRevisionId")));
        var items = control.GetProperty("RevisionContent").GetProperty("Items").EnumerateArray().ToArray();
        Assert.Equal(parts.Length, items.Length);
        foreach (var part in parts)
        {
            var item = Assert.Single(items, item => item.GetProperty("Key").ValueEquals(part.Key));
            var value = Assert.Single(item.GetProperty("Value").EnumerateArray());
            Assert.Equal(part.BlobReference, value.GetProperty("BlobReference").GetString());
            Assert.Equal(part.Payload.Length, value.GetProperty("BlobSize").GetInt32());
            Assert.Equal(part.Attributes, value.GetProperty("Attributes").GetString());
        }
    }

    private static void AssertBlobs(List<Blob> blobs, UpdatePart[] parts)
    {
        Assert.Equal(parts.Length, blobs.Count);
        foreach (var part in parts)
        {
            var blob = Assert.Single(blobs, blob => blob.Reference == part.BlobReference);
            Assert.Equal(part.Payload, blob.Payload.ToArray());
        }
    }

    private static UpdatePart[] CreateRevisionParts(bool saved = false, string operation = CellEdit, string sheetUid = SheetUid) =>
    [
        CreatePart("alt/[Content_Types].xml", """
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
              <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
              <Default Extension="xml" ContentType="application/xml"/>
              <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
              <Override PartName="/xl/revisionEx/revIndex.xml" ContentType="application/vnd.ms-excel.revexindex+xml"/>
              <Override PartName="/xl/revisionEx/revStream1.xml" ContentType="application/vnd.ms-excel.revexstream+xml"/>
            </Types>
            """),
        CreatePart("alt/_rels/.rels", RelationshipXml(OfficeRelationships + "/officeDocument", "xl/workbook.xml")),
        CreatePart("alt/xl/workbook.xml", ""),
        CreatePart("alt/xl/_rels/workbook.xml.rels", RelationshipXml(RevisionRelationships + "/revIndex", "revisionEx/revIndex.xml")),
        CreateRevisionIndex(saved),
        CreatePart("alt/xl/revisionEx/_rels/revIndex.xml.rels", RelationshipXml(RevisionRelationships + "/revStream", "revStream1.xml")),
        CreatePart(RevisionStreamPart, $"""
            <revStream xmlns="{RevisionNamespace}" xmlns:x="{SpreadsheetNamespace}">
              <xrr rev="1" uid="{EditId}" sh="{sheetUid}" genVer="47" genBld="16.0.0.0" author="Example" time="{EditTime}">
                {operation}
              </xrr>
            </revStream>
            """),
    ];

    private static UpdatePart CreateRevisionIndex(bool saved) => CreatePart(RevisionIndexPart, $"""
        <revHdrs xmlns="{RevisionNamespace}" xmlns:r="{OfficeRelationships}" minRev="1" maxRev="1" docId="{RevisionDocumentId}" endpointId="{EndpointId}" savedRev="{(saved ? 1 : 0)}">
          <hdr r:id="rId1" minRev="1" maxRev="1" minRevUid="{EditId}" maxRevUid="{EditId}" time="{EditTime}" flags="0"/>
        </revHdrs>
        """);

    private static UpdatePart CreateWorksheetPart() => CreatePart("main/" + WorksheetPart, $"""
        <worksheet xmlns="{SpreadsheetNamespace}"><sheetData><row r="2"><c r="B2"><v>42</v></c></row></sheetData></worksheet>
        """);

    private static UpdatePart CreateSavedWorkbookPart() => CreatePart("main/" + WorkbookPart, $"""
        <workbook xmlns="{SpreadsheetNamespace}" xmlns:r="{OfficeRelationships}">
          <xr:revisionPtr xmlns:xr="{RevisionNamespace}" xmlns:xr10="{Revision10Namespace}"
            revIDLastSave="1" documentId="{RevisionDocumentId}" xr10:uidLastSave="{EditId}"/>
          <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
        </workbook>
        """);

    private static string RelationshipXml(string type, string target) => $"""
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rId1" Type="{type}" Target="{target}"/>
        </Relationships>
        """;

    private static UpdatePart CreatePart(string key, string xml)
    {
        var uncompressed = Encoding.UTF8.GetBytes(xml);
        using var packed = new MemoryStream();
        // The native empty alternate workbook is represented by a final empty DEFLATE block.
        if (uncompressed.Length == 0) packed.Write([0x03, 0x00]);
        else
        {
            using var deflater = new DeflateStream(packed, CompressionLevel.Fastest, leaveOpen: true);
            deflater.Write(uncompressed);
        }
        var payload = packed.ToArray();
        Span<byte> attributes = stackalloc byte[16];
        BinaryPrimitives.WriteUInt16LittleEndian(attributes, 1);
        BinaryPrimitives.WriteUInt16LittleEndian(attributes[2..], 8);
        BinaryPrimitives.WriteUInt32LittleEndian(attributes[4..], Crc32.HashToUInt32(uncompressed));
        BinaryPrimitives.WriteUInt32LittleEndian(attributes[8..], (uint)uncompressed.Length);
        BinaryPrimitives.WriteUInt32LittleEndian(attributes[12..], (uint)payload.Length);
        return new(key, BlobChecksum(payload), Convert.ToBase64String(attributes), payload);
    }

    private static string BlobChecksum(byte[] payload)
    {
        var hash = new OcsBlobHash();
        hash.Append(payload);
        return hash.Finish();
    }

    private sealed record UpdatePart(string Key, string BlobReference, string Attributes, byte[] Payload);
}
