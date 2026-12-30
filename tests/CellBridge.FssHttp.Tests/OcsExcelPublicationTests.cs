using System.Buffers.Binary;
using System.IO.Compression;
using System.IO.Hashing;
using System.Net;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.Client.Excel;
using CellBridge.FssHttp;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    private const string NativeSheetUid = "{10C2D3EF-18A5-4A2F-A2FA-4CF0B0934A96}";
    private const string RevisionLinksPart = "alt/xl/revisionEx/_rels/revIndex.xml.rels";
    private const string AlternateTypesPart = "alt/[Content_Types].xml";
    private static readonly XNamespace Xr = RevisionNamespace;

    [Fact]
    public void Excel_may_reorder_the_stream_relationships_when_saving()
    {
        var budget = new OcsBlobBudget();
        var room = new OcsRoom();
        var edit = new OcsExcelWorkbookEdit(new(RevisionDocumentId, 0),
            [new(Guid.Parse(NativeSheetUid), [new("B2", "n", "42")])]);
        var now = DateTimeOffset.UtcNow;
        using var first = Assert.IsType<OcsExcelRevisionParts>(OcsExcelRevisionParts.Create(edit, room, budget, now, default));
        foreach (var pair in first.Entries) room.Alternate[pair.Key] = pair.Value;
        edit = edit with { Previous = null };
        using var second = Assert.IsType<OcsExcelRevisionParts>(OcsExcelRevisionParts.Create(edit, room, budget, now, default));
        foreach (var pair in second.Entries) room.Alternate[pair.Key] = pair.Value;

        using var source = OcsPartBuffer.Open(room.Alternate[RevisionLinksPart], default);
        var links = XElement.Load(source);
        links.ReplaceNodes(links.Elements().Reverse().ToArray());
        using var output = new OcsPartBuffer(budget);
        links.Save(output, SaveOptions.DisableFormatting);
        var reordered = output.Finish();
        using var blob = reordered.Blob;
        room.Alternate[RevisionLinksPart] = reordered;
        using var third = Assert.IsType<OcsExcelRevisionParts>(OcsExcelRevisionParts.Create(edit, room, budget, now, default));
        Assert.Equal(3, third.Last);
        Assert.Contains("alt/xl/revisionEx/revStream3.xml", third.Entries.Keys);
    }

    [Fact]
    public async Task Replacing_an_expired_Excel_coauthor_signals_the_remaining_writer_once()
    {
        var clock = new TicketClock();
        await using var fixture = await StartExcelPublicationFixtureAsync(clock);
        var first = Guid.NewGuid();
        var replacement = Guid.NewGuid();
        await ChangeExcelLeaseAsync(fixture, first, timeout: "7200");
        await ChangeExcelLeaseAsync(fixture, Guid.NewGuid());
        clock.Now += TimeSpan.FromMinutes(61);

        int arrivals = 0;
        fixture.Documents.ExcelCoauthorJoined += (_, _) => arrivals++;
        await ChangeExcelLeaseAsync(fixture, replacement);
        await ChangeExcelLeaseAsync(fixture, replacement);
        Assert.Equal(1, arrivals);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_full_Excel_read_can_confirm_a_new_or_replaced_writer_lease(bool previouslyOwned)
    {
        var clock = new TicketClock();
        await using var fixture = await StartExcelPublicationFixtureAsync(clock);
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        var client = Guid.NewGuid();
        if (previouslyOwned) await ChangeExcelLeaseAsync(fixture, client);
        var ticket = await fixture.GetTicketAsync(owner);
        var native = await JoinAsync(ocs, ticket, client.ToString("B"));
        var (first, _) = await GetRevisionAsync(ocs, ticket, native);

        if (previouslyOwned) await ChangeExcelLeaseAsync(fixture, client, "ExitCoauthoring");
        clock.Now += TimeSpan.FromSeconds(1);
        await ChangeExcelLeaseAsync(fixture, client);
        var (reopened, _) = await GetRevisionAsync(ocs, ticket, native);
        var revision = reopened.GetProperty("NewRevisionId");
        Assert.True(JsonElement.DeepEquals(first.GetProperty("NewRevisionId"), revision));

        await using var external = await OpenExcelWriterAsync(editor);
        await SaveExcelCellsAsync(new ExcelWorkbookSession(external), new ExcelCellEdit("B2", ExcelCellValue.Number(43)));
        var (next, _) = await GetRevisionAsync(ocs, ticket, native, PollControl(revision));
        AssertNextRevision(revision, next);
        Assert.Equal(1, next.GetProperty("RevisionContentFormat").GetInt32());
    }

    private static async Task ChangeExcelLeaseAsync(Fixture fixture, Guid client,
        string operation = "JoinCoauthoring", string timeout = "3600")
    {
        var result = await fixture.Documents.ExecuteControlAsync(fixture.Head.ResourceId, new FssHttpSubRequest
        {
            Type = SubRequestType.Coauth,
            SubRequestDataAttributes =
            {
                ["CoauthRequestType"] = operation,
                ["ClientID"] = client.ToString("B"),
                ["SchemaLockID"] = CellBridgeDocumentSession.ExcelSchemaLockId,
                ["Timeout"] = timeout,
            },
        }, TestActor.Value, default);
        Assert.Null(result.ErrorCode);
    }

    [Fact]
    public async Task Only_a_successful_initial_Excel_read_advances_the_room_cursor_for_the_merge_base()
    {
        await using var fixture = await StartExcelPublicationFixtureAsync();
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var nativeLease = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var native = await JoinAsync(ocs, ticket, nativeLease.ClientId.ToString("B"));
        var rooms = Assert.IsAssignableFrom<ICollaborationRepository>(fixture.Documents.Provider.Documents);
        var joined = await CursorAsync();

        await using var limited = await Fixture.StartAsync(shared: fixture, configure: options =>
        {
            options.EnableOfficeRealTime = true;
            options.MaxRequestBytes = 1024;
        });
        using var remote = limited.Client();
        using (var request = RevisionRequest(ticket, native))
            await AssertRejectedAsync(remote, request, HttpStatusCode.RequestEntityTooLarge);
        Assert.Equal(joined, await CursorAsync());

        var (baseline, _) = await GetRevisionAsync(ocs, ticket, native);
        var recorded = await CursorAsync();
        Assert.Equal(joined.Version + 1, recorded.Version);
        await GetRevisionAsync(ocs, ticket, native);
        await GetRevisionAsync(remote, ticket, native, PollControl(baseline.GetProperty("NewRevisionId")));
        Assert.Equal(recorded, await CursorAsync());

        async Task<CollaborationCursor> CursorAsync() =>
            Assert.IsType<CollaborationState>((await rooms.ReadCollaborationAsync(fixture.Head.ResourceId, null)).State).Cursor;
    }

    [Fact]
    public async Task A_joined_Excel_writer_can_finish_its_first_read_during_a_slow_open()
    {
        await using var fixture = await StartExcelPublicationFixtureAsync();
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var client = excel.ClientId.ToString("B");
        var metadata = await fixture.Documents.ExecuteControlAsync(fixture.Head.ResourceId, new FssHttpSubRequest
        {
            Type = SubRequestType.EditorsTable,
            SubRequestDataAttributes =
            {
                ["EditorsTableRequestType"] = "UpdateEditorMetadata", ["ClientID"] = client, ["Key"] = "Platform",
            },
            SubRequestDataXml = "<SubRequestData>V2luMzI=</SubRequestData>",
        }, TestActor.Value, default);
        Assert.Null(metadata.ErrorCode);
        var ticket = await fixture.GetTicketAsync(owner);
        var native = await JoinAsync(ocs, ticket, client);

        // Hold the publishing host's last ordinary lookup at the joined
        // cursor. Excel finishes its first GET_REVISION on the original host.
        var rooms = new PausingPollRepository((ICollaborationRepository)fixture.Documents.Provider.Documents);
        await using var publisher = await Fixture.StartAsync(shared: fixture, rooms: rooms,
            configure: options => options.EnableOfficeRealTime = true);
        using var editor = publisher.Client("editor");
        await using var external = await OpenExcelWriterAsync(editor);
        var waiting = new TaskCompletionSource<PollPause>(TaskCreationOptions.RunContinuationsAsynchronously);
        int reads = 0;
        rooms.OnRead = (_, _) =>
        {
            if (++reads == 3) waiting.SetResult(rooms.PauseNextRead());
        };
        var save = SaveExcelCellsAsync(new ExcelWorkbookSession(external), new ExcelCellEdit("B2", ExcelCellValue.Number(43)));
        using var pause = await waiting.Task.WaitAsync(TimeSpan.FromSeconds(10));
        await pause.Entered.WaitAsync(TimeSpan.FromSeconds(10));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, native);
        pause.Resume();
        await save;
        var revision = baseline.GetProperty("NewRevisionId");
        var (update, _) = await GetRevisionAsync(ocs, ticket, native, PollControl(revision));
        AssertNextRevision(revision, update);
    }

    [Fact]
    public async Task A_cold_Excel_publisher_skips_private_uploads_larger_than_its_room_budget()
    {
        await using var fixture = await StartExcelPublicationFixtureAsync();
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var native = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, native);
        var revision = baseline.GetProperty("NewRevisionId");
        const int budget = 256 * 1024;
        var upload = new byte[2 * budget];
        await StageAsync(ocs, ticket, native, [new("", BlobChecksum(upload), "", upload)]);

        await using var cold = await Fixture.StartAsync(shared: fixture, roomBudgetBytes: budget,
            configure: options => options.EnableOfficeRealTime = true);
        using var editor = cold.Client("editor");
        await using var external = await OpenExcelWriterAsync(editor);
        await SaveExcelCellsAsync(new ExcelWorkbookSession(external), new ExcelCellEdit("B2", ExcelCellValue.Number(43)));
        var (next, _) = await GetRevisionAsync(ocs, ticket, native, PollControl(revision));
        AssertNextRevision(revision, next);

        var rooms = Assert.IsAssignableFrom<ICollaborationRepository>(fixture.Documents.Provider.Documents);
        var current = await rooms.ReadCollaborationAsync(fixture.Head.ResourceId, null);
        var staged = Assert.Single(current.Records, record => record.Key.StartsWith("s:", StringComparison.Ordinal));
        Assert.Equal(upload.Length, staged.Pages.Sum(page => page.Length));
    }

    [Fact]
    public async Task Repeated_Excel_cell_saves_publish_to_the_same_Ocs_room_on_warm_and_fresh_hosts()
    {
        await using var fixture = await StartExcelPublicationFixtureAsync();
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var nativeLease = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var native = await JoinAsync(ocs, ticket, nativeLease.ClientId.ToString("B"));
        var (baseline, baselineBlobs) = await GetRevisionAsync(ocs, ticket, native);
        Assert.Equal(2, baseline.GetProperty("RevisionContentFormat").GetInt32());
        AssertWorkbookBlob(baseline, baselineBlobs, ReadZipMember(fixture.Workbook, WorkbookPart));
        var previous = baseline.GetProperty("NewRevisionId");
        var serial = await fixture.FileKnowledgeAsync();
        await using var external = await OpenExcelWriterAsync(editor);
        Assert.NotEqual(nativeLease.ClientId, external.ClientId);
        Assert.True((await fixture.Documents.Provider.Documents.ReadControlAsync(fixture.Head.ResourceId))!
            .Coordination.CoauthorTransitionPending);
        var workbook = new ExcelWorkbookSession(external);
        var inspectPublications = new List<Action>();

        foreach (var stream in new[] { 1, 2 })
        {
            var number = ExcelCellValue.Number(stream == 1 ? 42 : -2.5);
            var label = ExcelCellValue.String(stream == 1 ? "first" : "  second & <value>  ");
            await SaveExcelCellsAsync(workbook, new("B2", number), new("C2", label));
            Assert.False((await fixture.Documents.Provider.Documents.ReadControlAsync(fixture.Head.ResourceId))!
                .Coordination.CoauthorTransitionPending);
            var nextSerial = await fixture.FileKnowledgeAsync();
            Assert.True(nextSerial > serial);

            var poll = PollControl(previous);
            var (revision, blobs) = await GetRevisionAsync(ocs, ticket, native, poll);
            var current = AssertNextRevision(previous, revision);
            AssertSavedExcelRevision(revision, current, nextSerial);
            inspectPublications.Add(() => AssertExcelPublication(revision, blobs, ticket, native, stream, number.RawValue!, label.RawValue!));

            await using var peer = await Fixture.StartAsync(enabled: true, shared: fixture,
                configure: options => options.EnableOfficeRealTime = true);
            using var remote = peer.Client();
            using var remoteOwner = peer.Client("writer");
            var (restored, restoredBlobs) = await GetRevisionAsync(remote, ticket, native, poll);
            Assert.True(JsonElement.DeepEquals(current, restored.GetProperty("NewRevisionId")));
            AssertSavedExcelRevision(restored, current, nextSerial);
            inspectPublications.Add(() => AssertExcelPublication(restored, restoredBlobs, ticket, native, stream, number.RawValue!, label.RawValue!));

            var download = await remoteOwner.GetByteArrayAsync(WorkbookPath);
            Assert.Equal(download, await owner.GetByteArrayAsync(WorkbookPath));
            Assert.Equal(download, external.GetSnapshot().Package);
            Assert.Equal(number, Assert.Single(ExcelWorkbook.ReadRange(download, 1, "B2")).Value);
            Assert.Equal(label, Assert.Single(ExcelWorkbook.ReadRange(download, 1, "C2")).Value);
            using var zip = new ZipArchive(new MemoryStream(download));
            Assert.Null(ReadExcelXml(zip, WorkbookPart).Element(Xr + "revisionPtr"));
            Assert.DoesNotContain(zip.Entries, entry => entry.FullName.StartsWith("alt/", StringComparison.Ordinal) ||
                entry.FullName.Contains("/revisionEx/", StringComparison.Ordinal));

            previous = current;
            serial = nextSerial;
        }
        Assert.Multiple(inspectPublications.ToArray());
    }

    [Fact]
    public async Task A_fresh_host_recovers_missed_Excel_edits_up_to_the_stream_limit_then_falls_back_to_the_file()
    {
        await using var fixture = await StartExcelPublicationFixtureAsync();
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var nativeLease = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var native = await JoinAsync(ocs, ticket, nativeLease.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, native);
        await using var external = await OpenExcelWriterAsync(editor);
        var workbook = new ExcelWorkbookSession(external);
        const int limit = OcsExcelRevisionParts.MaxStreams;
        for (int i = 1; i < limit; i++)
            await SaveExcelCellsAsync(workbook, new ExcelCellEdit("B2", ExcelCellValue.Number(i)));

        await using var peer = await Fixture.StartAsync(enabled: true, shared: fixture,
            configure: options => options.EnableOfficeRealTime = true);
        using var remote = peer.Client();
        var (catchUp, _) = await GetRevisionAsync(remote, ticket, native, PollControl(baseline.GetProperty("NewRevisionId")));
        Assert.Equal(1, catchUp.GetProperty("RevisionContentFormat").GetInt32());
        var keys = catchUp.GetProperty("RevisionContent").GetProperty("Items").EnumerateArray()
            .Select(item => item.GetProperty("Key").GetString()!).ToHashSet(StringComparer.Ordinal);
        Assert.All(keys, key => Assert.StartsWith("alt/", key, StringComparison.Ordinal));
        for (int i = 1; i < limit; i++)
            Assert.Contains($"alt/xl/revisionEx/revStream{i}.xml", keys);

        await SaveExcelCellsAsync(workbook, new ExcelCellEdit("B2", ExcelCellValue.Number(limit)));
        var saved = catchUp.GetProperty("NewRevisionId");
        var (next, _) = await GetRevisionAsync(remote, ticket, native, PollControl(saved));
        Assert.Equal(1, next.GetProperty("RevisionContentFormat").GetInt32());
        AssertSavedExcelRevision(next, AssertNextRevision(saved, next), await fixture.FileKnowledgeAsync());

        var overLimit = ExcelCellValue.Number(limit + 1);
        await SaveExcelCellsAsync(workbook, new ExcelCellEdit("B2", overLimit));
        using var stale = RevisionRequest(ticket, native, PollControl(next.GetProperty("NewRevisionId")));
        await AssertRejectedAsync(remote, stale, HttpStatusCode.Gone);
        var file = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(overLimit, Assert.Single(ExcelWorkbook.ReadRange(file, 1, "B2")).Value);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task A_file_refresh_without_a_pointer_needs_a_verified_Excel_read_to_finish_the_transition(bool fullRead)
    {
        await using var fixture = await StartExcelPublicationFixtureAsync();
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        // A non-Excel writer removes the runtime revision pointer before Excel opens.
        await using (var first = await OpenExcelWriterAsync(editor))
            await SaveExcelCellsAsync(new ExcelWorkbookSession(first), new ExcelCellEdit("B2", ExcelCellValue.Number(41)));

        await using var nativeLease = await OpenExcelWriterAsync(owner);
        Assert.Null(ReadExcelWorkbook(nativeLease.GetSnapshot().Package).Element(Xr + "revisionPtr"));
        var ticket = await fixture.GetTicketAsync(owner);
        await using (var external = await OpenExcelWriterAsync(editor))
        {
            var native = await JoinAsync(ocs, ticket, nativeLease.ClientId.ToString("B"));
            if (fullRead) await GetRevisionAsync(ocs, ticket, native);
            Assert.True((await fixture.Documents.Provider.Documents.ReadControlAsync(fixture.Head.ResourceId))!
                .Coordination.CoauthorTransitionPending);
            await SaveExcelCellsAsync(new ExcelWorkbookSession(external), new ExcelCellEdit("B2", ExcelCellValue.Number(42)));
            using var stale = RevisionRequest(ticket, native);
            await AssertRejectedAsync(ocs, stale, HttpStatusCode.Gone);
        }

        var control = await fixture.Documents.Provider.Documents.ReadControlAsync(fixture.Head.ResourceId);
        Assert.Single(control!.Coordination.CoauthorClients);
        Assert.Equal(!fullRead, control.Coordination.CoauthorTransitionPending);
        var file = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(file, 1, "B2")).Value);

        static XElement ReadExcelWorkbook(byte[] package)
        {
            using var zip = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
            return ReadExcelXml(zip, WorkbookPart);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task A_borrowed_client_id_or_a_join_without_a_baseline_cannot_confirm_a_writer(bool borrowed)
    {
        await using var fixture = await StartExcelPublicationFixtureAsync();
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var nativeLease = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(borrowed ? editor : owner);
        var participant = await JoinAsync(ocs, ticket, nativeLease.ClientId.ToString("B"));
        if (borrowed) await GetRevisionAsync(ocs, ticket, participant);
        await using var external = await OpenExcelWriterAsync(editor);
        await SaveExcelCellsAsync(new ExcelWorkbookSession(external), new ExcelCellEdit("B2", ExcelCellValue.Number(43)));

        var control = await fixture.Documents.Provider.Documents.ReadControlAsync(fixture.Head.ResourceId);
        Assert.True(control!.Coordination.CoauthorTransitionPending);
        using var stale = RevisionRequest(ticket, participant);
        await AssertRejectedAsync(ocs, stale, HttpStatusCode.Gone);
        var file = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(43), Assert.Single(ExcelWorkbook.ReadRange(file, 1, "B2")).Value);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Excel_can_extend_a_native_checkpoint_only_with_matching_stream_relationships(bool complete)
    {
        await using var fixture = await StartExcelPublicationFixtureAsync();
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var nativeLease = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var native = await JoinAsync(ocs, ticket, nativeLease.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, native);
        var original = baseline.GetProperty("NewRevisionId");
        var parts = CreateRevisionParts(saved: true, sheetUid: NativeSheetUid);
        if (!complete)
        {
            int link = Array.FindIndex(parts, part => part.Key == RevisionLinksPart);
            parts[link] = CreatePart(RevisionLinksPart, RelationshipXml(RevisionRelationships + "/revStream", "other.xml"));
        }
        var sheet = CreatePart("main/" + WorksheetPart, $"""
            <worksheet xmlns="{SpreadsheetNamespace}" xmlns:xr="{RevisionNamespace}" xr:uid="{NativeSheetUid}"><sheetData><row r="2"><c r="B2"><v>42</v></c></row></sheetData></worksheet>
            """);
        parts = [.. parts, sheet, CreateSavedWorkbookPart()];
        await StageAsync(ocs, ticket, native, parts);
        var saved = AssertNextRevision(original, await AcceptUpdateAsync(ocs, ticket, native,
            UpdateControl(original, native.ClientId, Guid.NewGuid(), 1, "native-checkpoint", parts)));

        await using var external = await OpenExcelWriterAsync(editor);
        await SaveExcelCellsAsync(new ExcelWorkbookSession(external), new ExcelCellEdit("C2", ExcelCellValue.Boolean(true)));
        var file = await owner.GetByteArrayAsync(WorkbookPath);
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(file, 1, "B2")).Value);
        Assert.Equal(ExcelCellValue.Boolean(true), Assert.Single(ExcelWorkbook.ReadRange(file, 1, "C2")).Value);
        if (!complete)
        {
            using var request = RevisionRequest(ticket, native, PollControl(saved));
            await AssertRejectedAsync(ocs, request, HttpStatusCode.Gone);
            return;
        }

        var (next, _) = await GetRevisionAsync(ocs, ticket, native, PollControl(saved));
        AssertSavedExcelRevision(next, AssertNextRevision(saved, next), await fixture.FileKnowledgeAsync());
        var keys = next.GetProperty("RevisionContent").GetProperty("Items").EnumerateArray()
            .Select(i => i.GetProperty("Key").GetString()).ToArray();
        Assert.Contains("alt/xl/revisionEx/revStream2.xml", keys);
        Assert.DoesNotContain(RevisionStreamPart, keys);
        using var get = BlobRequest(ticket, native, "GET_BLOBS", [Assert.Single(parts, p => p.Key == RevisionStreamPart)]);
        using var response = await ocs.SendAsync(get);
        var (_, blobs) = await ReadReplyAsync(response);
        AssertBlobs(blobs, [Assert.Single(parts, p => p.Key == RevisionStreamPart)]);
    }

    [Fact]
    public async Task Excel_save_preserves_the_pending_native_revision_and_file_version()
    {
        await using var fixture = await StartExcelPublicationFixtureAsync();
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var nativeLease = await OpenExcelWriterAsync(owner);
        await using var external = await OpenExcelWriterAsync(editor);
        var ticket = await fixture.GetTicketAsync(owner);
        var native = await JoinAsync(ocs, ticket, nativeLease.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, native);
        var saved = baseline.GetProperty("NewRevisionId");
        var serial = await fixture.FileKnowledgeAsync();
        var snapshot = external.GetSnapshot();
        var parts = CreateRevisionParts(operation: """<c r="B2"><c><v>42</v></c></c>""", sheetUid: NativeSheetUid);
        await StageAsync(ocs, ticket, native, parts);
        var pending = AssertNextRevision(saved, await AcceptUpdateAsync(ocs, ticket, native,
            UpdateControl(saved, native.ClientId, Guid.NewGuid(), 1, "native-pending", parts)));

        var blocked = await external.TryCommitAsync(snapshot.Revision, EditCell(snapshot.Package, "B2", 99));
        Assert.Equal(CellBridgeCommitStatus.Conflict, blocked.Status);
        Assert.False(blocked.HasPendingCommit);
        Assert.Equal(snapshot.Revision, blocked.Revision);
        Assert.Equal(snapshot.Package, await owner.GetByteArrayAsync(WorkbookPath));
        Assert.Equal(serial, await fixture.FileKnowledgeAsync());
        var (stillPending, blobs) = await GetRevisionAsync(ocs, ticket, native, PollControl(saved));
        AssertOverlay(pending, stillPending, parts);
        AssertBlobs(blobs, parts);
        AssertSavedExcelRevision(stillPending, saved, serial);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Unsupported_Excel_edits_and_late_baselines_fall_back_to_the_current_file(bool lateBaseline)
    {
        await using var fixture = await StartExcelPublicationFixtureAsync();
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        await using var nativeLease = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var native = await JoinAsync(ocs, ticket, nativeLease.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, native);
        await using var external = await OpenExcelWriterAsync(editor);
        var workbook = new ExcelWorkbookSession(external);
        await SaveExcelCellsAsync(workbook, new ExcelCellEdit("B2", ExcelCellValue.Number(42)));
        var (first, _) = await GetRevisionAsync(ocs, ticket, native, PollControl(baseline.GetProperty("NewRevisionId")));
        var active = AssertNextRevision(baseline.GetProperty("NewRevisionId"), first);

        await using var lateLease = lateBaseline ? await OpenExcelWriterAsync(owner) : null;
        Session? late = null;
        if (lateLease is not null)
        {
            late = await JoinAsync(ocs, ticket, lateLease.ClientId.ToString("B"));
            Assert.Equal(native.SessionId, late.SessionId);
            var (opened, openedBlobs) = await GetRevisionAsync(ocs, ticket, late);
            Assert.Equal(2, opened.GetProperty("RevisionContentFormat").GetInt32());
            Assert.True(JsonElement.DeepEquals(active, opened.GetProperty("NewRevisionId")));
            AssertWorkbookBlob(opened, openedBlobs, ReadZipMember(lateLease.GetSnapshot().Package, WorkbookPart));
        }

        var value = lateBaseline ? ExcelCellValue.Number(99) : ExcelCellValue.Formula("B2+1");
        await SaveExcelCellsAsync(workbook, new ExcelCellEdit("C2", value));
        using (var stale = RevisionRequest(ticket, native, PollControl(active)))
            await AssertRejectedAsync(ocs, stale, HttpStatusCode.Gone);
        if (late is not null)
        {
            using var stale = RevisionRequest(ticket, late, PollControl(active));
            await AssertRejectedAsync(ocs, stale, HttpStatusCode.Gone);
        }

        var rejoined = await JoinAsync(ocs, ticket, native.ClientId);
        Assert.NotEqual(native.SessionId, rejoined.SessionId);
        var (full, fullBlobs) = await GetRevisionAsync(ocs, ticket, rejoined);
        Assert.Equal(2, full.GetProperty("RevisionContentFormat").GetInt32());
        Assert.All(full.GetProperty("RevisionContent").GetProperty("Items").EnumerateArray(),
            item => Assert.StartsWith("main/", item.GetProperty("Key").GetString()));
        AssertSavedExcelRevision(full, full.GetProperty("NewRevisionId"), await fixture.FileKnowledgeAsync());
        var download = await owner.GetByteArrayAsync(WorkbookPath);
        AssertWorkbookBlob(full, fullBlobs, ReadZipMember(download, WorkbookPart));
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(download, 1, "B2")).Value);
        Assert.Equal(value, Assert.Single(ExcelWorkbook.ReadRange(download, 1, "C2")).Value);
    }

    private static async Task<Fixture> StartExcelPublicationFixtureAsync(TimeProvider? clock = null)
    {
        using var bytes = new MemoryStream();
        bytes.Write(MinimalXlsx.Create());
        bytes.Position = 0;
        using (var zip = new ZipArchive(bytes, ZipArchiveMode.Update, leaveOpen: true))
        {
            Rewrite(WorkbookPart, root => root.AddFirst(new XElement(Xr + "revisionPtr",
                new XAttribute(XNamespace.Xmlns + "xr", Xr), new XAttribute("documentId", RevisionDocumentId),
                new XAttribute("revIDLastSave", 0))));
            Rewrite(WorksheetPart, root =>
            {
                root.SetAttributeValue(XNamespace.Xmlns + "xr", Xr);
                root.SetAttributeValue(Xr + "uid", NativeSheetUid);
            });

            void Rewrite(string name, Action<XElement> edit)
            {
                var root = ReadExcelXml(zip, name);
                edit(root);
                zip.GetEntry(name)!.Delete();
                using var replacement = zip.CreateEntry(name).Open();
                root.Save(replacement, SaveOptions.DisableFormatting);
            }
        }
        var fixture = await Fixture.StartAsync(enabled: true, originalWorkbook: bytes.ToArray(), clock: clock,
            configure: options => options.EnableOfficeRealTime = true);
        await fixture.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
        return fixture;
    }

    private static XElement ReadExcelXml(ZipArchive zip, string path)
    {
        using var part = zip.GetEntry(path)!.Open();
        return XElement.Load(part);
    }

    private static async Task SaveExcelCellsAsync(ExcelWorkbookSession workbook, params ExcelCellEdit[] edits)
    {
        var result = await workbook.SetCellsAsync(1, edits, workbook.Revision);
        Assert.Equal(ExcelWriteStatus.Success, result.Status);
        Assert.False(workbook.HasPendingCommit);
    }

    private static void AssertSavedExcelRevision(JsonElement control, JsonElement saved, ulong serial)
    {
        var state = control.GetProperty("LastKnownHostState");
        Assert.True(JsonElement.DeepEquals(saved, state.GetProperty("OCSRevisionId")));
        Assert.Equal(OcsHostVersion.Encode(serial), state.GetProperty("VersionToken").GetString());
    }

    private static void AssertExcelPublication(JsonElement control, List<Blob> blobs, Ticket ticket, Session native,
        int streamNumber, string number, string label)
    {
        const string emptyWorkbook = "alt/xl/workbook.xml";
        Assert.Equal("revStream", control.GetProperty("RevisionFormat").GetString());
        Assert.Equal(1, control.GetProperty("RevisionContentFormat").GetInt32());
        var items = control.GetProperty("RevisionContent").GetProperty("Items").EnumerateArray()
            .ToDictionary(item => item.GetProperty("Key").GetString()!,
                item => Assert.Single(item.GetProperty("Value").EnumerateArray()));
        var streamName = $"revStream{streamNumber}.xml";
        var streamPath = "alt/xl/revisionEx/" + streamName;
        List<string> expectedKeys = [AlternateTypesPart, RevisionLinksPart, RevisionIndexPart, streamPath];
        if (streamNumber == 1)
            expectedKeys.AddRange(["alt/_rels/.rels", emptyWorkbook, "alt/xl/_rels/workbook.xml.rels"]);
        Assert.Equal(expectedKeys.Order(StringComparer.Ordinal), items.Keys.Order(StringComparer.Ordinal));

        AssertPrivate(control.GetRawText());
        var parts = items.Keys.Where(key => key != emptyWorkbook).ToDictionary(key => key, ReadPart);
        var index = parts[RevisionIndexPart]!;
        Assert.Equal(Xr + "revHdrs", index.Name);
        Assert.Equal(RevisionDocumentId, (string?)index.Attribute("docId"));
        Assert.Equal(0, (int?)index.Attribute("savedRev"));
        Assert.Equal(1, (int?)index.Attribute("minRev"));
        Assert.Equal(2 * streamNumber, (int?)index.Attribute("maxRev"));
        var headers = index.Elements(Xr + "hdr").ToArray();
        Assert.Equal(streamNumber, headers.Length);
        var ids = Enumerable.Range(1, streamNumber).Select(n => $"rId{n}").ToArray();
        XNamespace officeRelationships = OfficeRelationships;
        Assert.Equal(ids, headers.Select(h => (string?)h.Attribute(officeRelationships + "id")));
        Assert.Equal(2 * streamNumber - 1, (int?)headers[^1].Attribute("minRev"));
        Assert.Equal(2 * streamNumber, (int?)headers[^1].Attribute("maxRev"));
        var links = parts[RevisionLinksPart]!.Elements().ToArray();
        Assert.Equal(ids, links.Select(link => (string?)link.Attribute("Id")));
        Assert.Equal(Enumerable.Range(1, streamNumber).Select(n => $"revStream{n}.xml"),
            links.Select(link => (string?)link.Attribute("Target")));
        Assert.Contains(parts[AlternateTypesPart]!.Elements(), element =>
            (string?)element.Attribute("PartName") == "/xl/revisionEx/" + streamName &&
            (string?)element.Attribute("ContentType") == "application/vnd.ms-excel.revexstream+xml");

        var log = parts[streamPath]!;
        Assert.Equal(Xr + "revStream", log.Name);
        Assert.Collection(log.Elements(), edit => AssertEdit(edit, 2 * streamNumber - 1, "B2", null, number),
            edit => AssertEdit(edit, 2 * streamNumber, "C2", "inlineStr", label));
        Assert.Equal((string?)headers[^1].Attribute("minRevUid"), (string?)log.Elements().First().Attribute("uid"));
        Assert.Equal((string?)headers[^1].Attribute("maxRevUid"), (string?)log.Elements().Last().Attribute("uid"));
        if (streamNumber == 1)
            Assert.Null(ReadPart(emptyWorkbook));

        void AssertEdit(XElement edit, int revision, string address, string? type, string text)
        {
            Assert.Equal(Xr + "xrr", edit.Name);
            Assert.Equal(revision, (int?)edit.Attribute("rev"));
            Assert.Equal(NativeSheetUid, (string?)edit.Attribute("sh"));
            Assert.True(Guid.TryParseExact((string?)edit.Attribute("uid"), "B", out var id) && id != Guid.Empty);
            var payload = Assert.Single(edit.Elements(Xr + "c"));
            Assert.Equal(address, (string?)payload.Attribute("r"));
            var cell = Assert.Single(payload.Elements(Xr + "c"));
            Assert.Equal(type, (string?)cell.Attribute("t"));
            XNamespace spreadsheet = SpreadsheetNamespace;
            Assert.Equal(text, type is null ? (string?)cell.Element(Xr + "v") :
                (string?)cell.Element(Xr + "is")?.Element(spreadsheet + "t"));
        }

        void AssertPrivate(string text)
        {
            Assert.DoesNotContain("tests:", text, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Test editor", text, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Test writer", text, StringComparison.OrdinalIgnoreCase);
            Assert.False(text.Contains(ticket.AccessToken, StringComparison.Ordinal), "The OCS ticket leaked into revision content.");
            Assert.False(text.Contains(native.Token, StringComparison.Ordinal), "The session token leaked into revision content.");
        }

        XElement? ReadPart(string key)
        {
            var item = items[key];
            var reference = item.GetProperty("BlobReference").GetString();
            var blob = Assert.Single(blobs, blob => blob.Reference == reference);
            var payload = blob.Payload.ToArray();
            Assert.Equal(reference, BlobChecksum(payload));
            Assert.Equal(payload.Length, item.GetProperty("BlobSize").GetInt32());
            var attributes = item.GetProperty("Attributes").GetBytesFromBase64();
            Assert.Equal(16, attributes.Length);
            Assert.Equal(1, BinaryPrimitives.ReadUInt16LittleEndian(attributes));
            var compressedLength = BinaryPrimitives.ReadUInt32LittleEndian(attributes.AsSpan(12));
            Assert.True(compressedLength == payload.Length,
                $"OCS ZIP member {key} advertises {compressedLength} compressed bytes but sends {payload.Length}.");
            var method = BinaryPrimitives.ReadUInt16LittleEndian(attributes.AsSpan(2));
            Assert.True(method is 0 or 8);
            if (method == 8)
            {
                using var inflated = new DeflateStream(new MemoryStream(payload), CompressionMode.Decompress);
                using var unpacked = new MemoryStream();
                inflated.CopyTo(unpacked);
                payload = unpacked.ToArray();
            }
            Assert.Equal((uint)payload.Length, BinaryPrimitives.ReadUInt32LittleEndian(attributes.AsSpan(8)));
            Assert.Equal(Crc32.HashToUInt32(payload), BinaryPrimitives.ReadUInt32LittleEndian(attributes.AsSpan(4)));
            if (payload.Length == 0) return null;
            var xml = Encoding.UTF8.GetString(payload);
            AssertPrivate(xml);
            var root = XElement.Parse(xml, LoadOptions.PreserveWhitespace);
            Assert.DoesNotContain(root.DescendantsAndSelf().Attributes(), attribute =>
                attribute.Name.LocalName.Equals("author", StringComparison.OrdinalIgnoreCase) ||
                attribute.Name.LocalName.Equals("subject", StringComparison.OrdinalIgnoreCase));
            return root;
        }
    }
}
