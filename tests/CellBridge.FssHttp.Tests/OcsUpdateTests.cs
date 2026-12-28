using System.Buffers.Binary;
using System.IO.Compression;
using System.IO.Hashing;
using System.Net;
using System.Text;
using System.Text.Json;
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
        var (liveOverlay, liveBlobs) = await GetRevisionAsync(ocs, peerTicket, peer, PollControl(baseRevision));
        AssertOverlay(liveRevision, liveOverlay, liveParts);
        AssertBlobs(liveBlobs, liveParts);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));

        var savedWorkbook = CreateSavedWorkbookPart();
        var checkpointParts = new[] { CreateRevisionIndex(saved: true), CreateWorksheetPart(), savedWorkbook };
        await StageAsync(ocs, ticket, writer, checkpointParts);
        var save = UpdateControl(liveRevision, clientId, clockPrefix, 2, "checkpoint", checkpointParts);
        var saved = await AcceptUpdateAsync(ocs, ticket, writer, save);
        var savedRevision = AssertNextRevision(liveRevision, saved);
        Assert.True(JsonElement.DeepEquals(savedRevision, SavedRevision(saved)));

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
        var changedReplay = UpdateControl(liveRevision, clientId, clockPrefix, 3, "checkpoint", checkpointParts);
        using (var mismatch = SessionRequest(ticket, writer, "UPDATE", changedReplay))
            await AssertRejectedAsync(ocs, mismatch, HttpStatusCode.Conflict);
        var stale = UpdateControl(liveRevision, clientId, clockPrefix, 3, "new-request-on-old-revision", checkpointParts);
        using (var outdated = SessionRequest(ticket, writer, "UPDATE", stale))
            await AssertRejectedAsync(ocs, outdated, HttpStatusCode.Conflict);

        var (afterReplay, afterReplayBlobs) = await GetRevisionAsync(ocs, peerTicket, peer, PollControl(savedRevision));
        AssertOverlay(savedRevision, afterReplay, []);
        Assert.Empty(afterReplayBlobs);
        using var afterDownload = await owner.GetAsync(WorkbookPath);
        Assert.Equal(HttpStatusCode.OK, afterDownload.StatusCode);
        Assert.Equal(tag, afterDownload.Headers.ETag);
        Assert.Equal(workbook, await afterDownload.Content.ReadAsByteArrayAsync());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_save_pointer_alone_cannot_discard_a_pending_cell(bool wrongValue)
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

        UpdatePart[] save = [CreateRevisionIndex(saved: true), CreateSavedWorkbookPart()];
        if (wrongValue)
            save = [.. save, CreatePart("main/" + WorksheetPart, $"""
                <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
                  <row r="2"><c r="B2"><v>43</v></c></row>
                </sheetData></worksheet>
                """)];
        var control = UpdateControl(pending, writer.ClientId, prefix, 2, "incorrect-save", save);
        using var request = SessionRequestWithBlobs(ticket, writer, "UPDATE", control, save);
        await AssertRejectedAsync(ocs, request, HttpStatusCode.Conflict);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));

        var flush = JsonSerializer.Serialize(new { BaseRevisionId = new[] { pending }, ForceHostSaveBeforeReturn = true });
        var (saved, _) = await GetRevisionAsync(ocs, ticket, writer, flush);
        AssertNextRevision(pending, saved);
        var download = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(download, 1, "B2")).Value);
    }

    [Fact]
    public async Task Idle_update_keeps_the_host_and_room_revision_unchanged()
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
    [InlineData("force")]
    [InlineData("conditional")]
    [InlineData("leave")]
    public async Task Host_save_and_last_leave_publish_pending_cells_without_a_client_workbook_upload(string operation)
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var revision = baseline.GetProperty("NewRevisionId");
        var parts = CreateRevisionParts(sheetUid: Guid.Empty.ToString("B"));
        await StageAsync(ocs, ticket, writer, parts);
        var edit = UpdateControl(revision, writer.ClientId, Guid.NewGuid(), 1, "live", parts);
        var live = AssertNextRevision(revision, await AcceptUpdateAsync(ocs, ticket, writer, edit));
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));

        if (operation == "leave")
        {
            using var request = SessionRequest(ticket, writer, "LEAVE_SESSION", """{"LastKnownHostStateRequired":true}""");
            using var response = await ocs.SendAsync(request);
            var (control, blobs) = await ReadReplyAsync(response);
            Assert.Empty(blobs);
            Assert.Equal(3, SavedRevision(control).GetProperty("SequenceNumber").GetInt64());
        }
        else
        {
            var force = operation == "force"
                ? JsonSerializer.Serialize(new { BaseRevisionId = new[] { live }, ForceHostSaveBeforeReturn = true })
                : JsonSerializer.Serialize(new { BaseRevisionId = new[] { live },
                    ForceSynchronizeIfConditions = new[] { new { OcsRevisionNotOnHost = new[] { live } } } });
            var (control, blobs) = await GetRevisionAsync(ocs, ticket, writer, force);
            var saved = AssertNextRevision(live, control);
            Assert.True(JsonElement.DeepEquals(saved, control.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));
            var items = control.GetProperty("RevisionContent").GetProperty("Items").EnumerateArray().ToArray();
            var index = Assert.Single(items, item => item.GetProperty("Key").ValueEquals(RevisionIndexPart));
            var reference = index.GetProperty("Value")[0].GetProperty("BlobReference").GetString();
            var blob = Assert.Single(blobs, blob => blob.Reference == reference);
            Assert.Contains("savedRev=\"1\"", Encoding.UTF8.GetString(blob.Payload.Span));
            var (repeated, _) = await GetRevisionAsync(ocs, ticket, writer, force);
            Assert.True(JsonElement.DeepEquals(saved, repeated.GetProperty("NewRevisionId")));
        }
        var workbook = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(workbook, 1, "B2")).Value);
        using var zip = new ZipArchive(new MemoryStream(workbook));
        using var reader = new StreamReader(zip.GetEntry(WorkbookPart)!.Open());
        Assert.Contains("revIDLastSave=\"1\"", await reader.ReadToEndAsync());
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

    [Fact]
    public async Task Pending_edit_on_an_unknown_worksheet_fails_before_advancing_the_room()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var revision = baseline.GetProperty("NewRevisionId");
        var parts = CreateRevisionParts(sheetUid: Guid.NewGuid().ToString("B"));
        var edit = UpdateControl(revision, writer.ClientId, Guid.NewGuid(), 1, "wrong-sheet", parts);
        using (var request = SessionRequestWithBlobs(ticket, writer, "UPDATE", edit, parts))
            await AssertRejectedAsync(ocs, request, HttpStatusCode.NotImplemented);

        var (unchanged, blobs) = await GetRevisionAsync(ocs, ticket, writer, PollControl(revision));
        AssertOverlay(revision, unchanged, []);
        Assert.Empty(blobs);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));
        await AcceptPendingCellEditAsync(ocs, ticket, writer, revision);
    }

    [Fact]
    public async Task Unsupported_revision_operation_cannot_publish_its_main_payload()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        var revision = baseline.GetProperty("NewRevisionId");
        var parts = CreateRevisionParts(saved: true, operation: """<c r="B2"><c><f>40+2</f><v>42</v></c></c>""")
            .Concat([CreateWorksheetPart(), CreateSavedWorkbookPart()]).ToArray();
        var edit = UpdateControl(revision, writer.ClientId, Guid.NewGuid(), 1, "formula-checkpoint", parts);
        using (var unsupported = SessionRequestWithBlobs(ticket, writer, "UPDATE", edit, parts))
            await AssertRejectedAsync(ocs, unsupported, HttpStatusCode.BadRequest);

        var (unchanged, blobs) = await GetRevisionAsync(ocs, ticket, writer, PollControl(revision));
        AssertOverlay(revision, unchanged, []);
        Assert.Empty(blobs);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));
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
            await AssertRejectedAsync(ocs, stale, HttpStatusCode.Conflict);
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
        Assert.Empty(blobs);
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
