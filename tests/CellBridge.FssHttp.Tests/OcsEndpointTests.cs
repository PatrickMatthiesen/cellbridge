using System.Buffers.Binary;
using System.Globalization;
using System.IO.Compression;
using System.IO.Pipelines;
using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Http.Features;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    [Fact]
    public async Task Protocol_capture_omits_collaboration_credentials_and_workbook_frames()
    {
        var directory = Directory.CreateTempSubdirectory("cellbridge-ocs-");
        try
        {
            await using var fixture = await Fixture.StartAsync(enabled: true,
                configure: options => options.CaptureDirectory = directory.FullName);
            using var owner = fixture.Client("writer");
            using var ocs = fixture.Client();
            var ticket = await fixture.GetTicketAsync(owner);
            var session = await JoinAsync(ocs, ticket);
            var (_, blobs) = await GetRevisionAsync(ocs, ticket, session);
            Assert.NotEmpty(blobs);
            var files = directory.GetFiles("*", SearchOption.AllDirectories);
            Assert.Contains(files, file => file.Name.EndsWith(".summary.json", StringComparison.Ordinal));
            Assert.DoesNotContain(files, file => file.Name.EndsWith(".response.bin", StringComparison.Ordinal));
            foreach (var file in files)
            {
                var bytes = await File.ReadAllBytesAsync(file.FullName);
                Assert.Equal(-1, bytes.AsSpan().IndexOf(Encoding.UTF8.GetBytes(ticket.AccessToken)));
                Assert.Equal(-1, bytes.AsSpan().IndexOf(Encoding.UTF8.GetBytes(session.Token)));
                Assert.Equal(-1, bytes.AsSpan().IndexOf("RevisionContent"u8));
            }
        }
        finally { directory.Delete(recursive: true); }
    }

    private const string Origin = "https://office.example";
    private const string OcsPath = "/_cellbridge/ocs";
    private const string WorkbookPath = "/shared/workbook.xlsx";
    private const string WorkbookPart = "xl/workbook.xml";
    private const string MediaType = "ocs/framejson";
    private const string EndpointProperty = "OfficeCollaborationServiceEndpointUrl";
    private const string SourceProperty = "WopiSrc";
    private const string TokenProperty = "WopiAccessToken";
    private const string TtlProperty = "DocumentAccessTokenTtl";
    private const string OverrideHeader = "MOCSI-Override";
    private const string ClientHeader = "MOCSI-ClientID";
    private const string SourceHeader = "MOCSI-WopiSrc";
    private const string AccessHeader = "MOCSI-AccessToken";
    private const string SessionHeader = "MOCSI-SessionID";
    private const string ParticipantHeader = "MOCSI-ClientSessionID";
    private const string SessionTokenHeader = "MOCSI-SessionToken";
    private const string JoinControl = """{"SupportedFormats":["revStream"]}""";
    private const int FrameHeaderBytes = 16;
    private const uint TerminatorFrame = 1, BlobFrame = 2, JsonFrame = 3;

    [Fact]
    public async Task Explicitly_disabled_host_omits_collaboration_discovery_and_route()
    {
        await using var fixture = await Fixture.StartAsync(enabled: false);
        using var owner = fixture.Client("writer");
        AssertDiscoveryOmitted(await fixture.DiscoverAsync(owner));

        using var request = new HttpRequestMessage(HttpMethod.Post, OcsPath) { Content = OcsContent(Frame(JoinControl)) };
        using var response = await owner.SendAsync(request);
        Assert.Equal(HttpStatusCode.NotFound, response.StatusCode);
    }

    [Theory]
    [InlineData(false, 8)]
    [InlineData(true, 0)]
    public async Task Https_discovery_ticket_joins_and_reads_the_original_workbook_member(
        bool storeWorkbookPart, ushort compressionMethod)
    {
        await using var fixture = await Fixture.StartAsync(storeWorkbookPart: storeWorkbookPart);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        using var cleartext = fixture.Client("writer", https: false);
        AssertDiscoveryOmitted(await fixture.DiscoverAsync(cleartext));
        using (var anonymousDiscovery = fixture.DiscoveryRequest())
        using (var denied = await ocs.SendAsync(anonymousDiscovery))
            Assert.Equal(HttpStatusCode.Unauthorized, denied.StatusCode);

        var ticket = await fixture.GetTicketAsync(owner);
        Assert.Equal(Origin + OcsPath, ticket.Endpoint.AbsoluteUri);
        Assert.Equal(Origin + WorkbookPath, ticket.Source);
        Assert.True(ticket.Expires > DateTimeOffset.UtcNow);

        using (var insecure = JoinRequest(ticket))
        {
            insecure.RequestUri = new Uri(OcsPath, UriKind.Relative);
            await AssertRejectedAsync(cleartext, insecure, HttpStatusCode.Unauthorized);
        }

        // This client has no SOAP authentication. The ticket gives it access to OCS.
        var session = await JoinAsync(ocs, ticket);
        var (control, blobs) = await GetRevisionAsync(ocs, ticket, session);
        Assert.Equal("revStream", control.GetProperty("RevisionFormat").GetString());
        Assert.Equal(2, control.GetProperty("RevisionContentFormat").GetInt32());
        var workbook = ReadZipMember(fixture.Workbook, WorkbookPart);
        Assert.Equal(compressionMethod, workbook.Method);
        AssertWorkbookBlob(control, blobs, workbook);
    }

    [Fact]
    public async Task Blob_requests_can_precede_the_first_revision_and_carry_advisory_metadata()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        var session = await JoinAsync(ocs, ticket);
        var payload = ReadZipMember(fixture.Workbook, WorkbookPart).Payload.ToArray();
        var reference = BlobChecksum(payload);
        var metadata = new { OfficeSessionId = new[] { Guid.NewGuid() }, NewBuild = 1 };
        var get = JsonSerializer.Serialize(new
        {
            Blobs = new[] { reference },
            ClientRequestMetadata = new[] { metadata },
            ClientHints = new { Prefetch = true },
        });
        using (var request = SessionRequest(ticket, session, "GET_BLOBS", get))
        using (var response = await ocs.SendAsync(request))
        {
            var (_, blobs) = await ReadReplyAsync(response);
            var blob = Assert.Single(blobs);
            Assert.Equal(reference, blob.Reference);
            Assert.Equal(payload, blob.Payload.ToArray());
        }

        var part = CreatePart("alt/xl/revisionEx/revStream1.xml", "unpublished");
        var put = JsonSerializer.Serialize(new { Blobs = new[] { part.BlobReference }, ClientRequestMetadata = metadata });
        using (var request = SessionRequestWithBlobs(ticket, session, "PUT_BLOBS", put, [part]))
        using (var response = await ocs.SendAsync(request))
            await ReadReplyAsync(response);

        var leave = JsonSerializer.Serialize(new { ClientRequestMetadata = new[] { metadata }, LastKnownHostStateRequired = true });
        using (var request = SessionRequest(ticket, session, "LEAVE_SESSION", leave))
        using (var response = await ocs.SendAsync(request))
            await ReadReplyAsync(response);
        using var departed = RevisionRequest(ticket, session);
        await AssertRejectedAsync(ocs, departed, HttpStatusCode.Gone);
    }

    [Fact]
    public async Task Current_revision_accepts_multiple_host_version_identifiers_but_checks_the_file_serial()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        var session = await JoinAsync(ocs, ticket);
        var serial = await fixture.FileKnowledgeAsync();
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, session, """{"DesiredRevision":[]}""");
        var current = baseline.GetProperty("NewRevisionId");
        var poll = JsonSerializer.SerializeToNode(new
        {
            RequiredHostVersion = new object[] { new { CobaltBSN = serial }, new { WopiPlusSequenceNumber = 100, ZipItSyncToken = "other" } },
            DesiredRevision = new[] { current },
            BaseRevisionId = new[] { current },
            ForceSynchronizeIfConditions = new[] { new { OcsRevisionNotOnHost = new[] { current }, ExtraCondition = true } },
        })!;
        var (result, blobs) = await GetRevisionAsync(ocs, ticket, session, poll.ToJsonString());
        AssertOverlay(current, result, []);
        Assert.Empty(blobs);
        poll["DesiredRevision"]![0]!["SequenceNumber"] = 0;
        using (var unsupported = RevisionRequest(ticket, session, poll.ToJsonString()))
            await AssertRejectedAsync(ocs, unsupported, HttpStatusCode.Conflict);
        poll["DesiredRevision"] = JsonNode.Parse(current.GetRawText());
        poll["RequiredHostVersion"]![0]!["CobaltBSN"] = serial + 1;
        using var stale = RevisionRequest(ticket, session, poll.ToJsonString());
        await AssertRejectedAsync(ocs, stale, HttpStatusCode.BadRequest);
    }

    [Fact]
    public async Task Baseline_leaves_known_blobs_out_of_the_response_frames()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        var session = await JoinAsync(ocs, ticket);
        var (baseline, baselineBlobs) = await GetRevisionAsync(ocs, ticket, session);
        var workbook = GetWorkbookValue(baseline);
        var reference = workbook.GetProperty("BlobReference").GetString();
        Assert.Contains(baselineBlobs, blob => blob.Reference == reference);

        var options = JsonSerializer.Serialize(new { BlobOptions = new { AlreadyKnownBlobs = new[] { reference } } });
        var (filtered, filteredBlobs) = await GetRevisionAsync(ocs, ticket, session, options);
        Assert.Equal(2, filtered.GetProperty("RevisionContentFormat").GetInt32());
        Assert.True(JsonElement.DeepEquals(workbook, GetWorkbookValue(filtered)));
        Assert.DoesNotContain(filteredBlobs, blob => blob.Reference == reference);
        Assert.NotEmpty(filteredBlobs);
        Assert.Equal(baselineBlobs.Where(blob => blob.Reference != reference).Select(blob => blob.Reference).Order(),
            filteredBlobs.Select(blob => blob.Reference).Order());
    }

    [Fact]
    public async Task Polling_the_current_base_revision_returns_an_empty_overlay_with_the_same_id()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        var session = await JoinAsync(ocs, ticket);
        var (baseline, baselineBlobs) = await GetRevisionAsync(ocs, ticket, session);
        Assert.NotEmpty(baselineBlobs);

        var revisionId = baseline.GetProperty("NewRevisionId");
        var poll = JsonSerializer.Serialize(new { BaseRevisionId = new[] { revisionId } });
        var (overlay, blobs) = await GetRevisionAsync(ocs, ticket, session, poll);
        Assert.Equal(1, overlay.GetProperty("RevisionContentFormat").GetInt32());
        Assert.True(JsonElement.DeepEquals(revisionId, overlay.GetProperty("NewRevisionId")));
        Assert.Empty(overlay.GetProperty("RevisionContent").GetProperty("Items").EnumerateArray());
        Assert.Empty(blobs);
    }

    [Fact]
    public async Task Leaving_removes_the_participant_while_another_client_can_still_poll()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        var leaving = await JoinAsync(ocs, ticket, "leaving-client");
        var staying = await JoinAsync(ocs, ticket, "staying-client");
        Assert.Equal(leaving.SessionId, staying.SessionId);
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, leaving);
        var revisionId = baseline.GetProperty("NewRevisionId");

        const string leaveControl = """{"LastKnownHostStateRequired":true}""";
        using var leave = SessionRequest(ticket, leaving, "LEAVE_SESSION", leaveControl);
        using var response = await ocs.SendAsync(leave);
        var (control, blobs) = await ReadReplyAsync(response);
        Assert.Empty(blobs);
        var state = Assert.Single(control.GetProperty("LastKnownHostState").EnumerateArray());
        Assert.True(JsonElement.DeepEquals(revisionId, state.GetProperty("OCSRevisionId")));

        using var departed = RevisionRequest(ticket, leaving);
        await AssertRejectedAsync(ocs, departed, HttpStatusCode.Conflict);
        using var repeatedLeave = SessionRequest(ticket, leaving, "LEAVE_SESSION", leaveControl);
        await AssertRejectedAsync(ocs, repeatedLeave, HttpStatusCode.Conflict);
        var (remaining, _) = await GetRevisionAsync(ocs, ticket, staying);
        Assert.True(JsonElement.DeepEquals(revisionId, remaining.GetProperty("NewRevisionId")));
    }

    [Theory]
    [InlineData(null, false)]
    [InlineData("application/json", false)]
    [InlineData("ocs/framejson; charset=utf-8", false)]
    [InlineData(MediaType, true)]
    public async Task Join_rejects_unsupported_content_type_or_encoding(string? contentType, bool encoded)
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        using var request = JoinRequest(ticket);
        request.Content!.Headers.ContentType = contentType is null ? null : MediaTypeHeaderValue.Parse(contentType);
        if (encoded) request.Content.Headers.ContentEncoding.Add("gzip");
        await AssertRejectedAsync(ocs, request, HttpStatusCode.UnsupportedMediaType);
    }

    [Theory]
    [InlineData(OverrideHeader, false, HttpStatusCode.BadRequest)]
    [InlineData(ClientHeader, true, HttpStatusCode.BadRequest)]
    [InlineData(SourceHeader, true, HttpStatusCode.Unauthorized)]
    [InlineData(AccessHeader, false, HttpStatusCode.Unauthorized)]
    [InlineData(AccessHeader, true, HttpStatusCode.Unauthorized)]
    public async Task Join_requires_unambiguous_headers(string header, bool duplicate, HttpStatusCode expected)
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        using var request = JoinRequest(ticket);
        var original = Assert.Single(request.Headers.GetValues(header));
        if (duplicate) Assert.True(request.Headers.TryAddWithoutValidation(header, original));
        else Assert.True(request.Headers.Remove(header));
        await AssertRejectedAsync(ocs, request, expected);
    }

    [Fact]
    public async Task Join_rejects_modified_ticket_or_source()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);

        using var changedToken = JoinRequest(ticket with { AccessToken = ChangeToken(ticket.AccessToken) });
        await AssertRejectedAsync(ocs, changedToken, HttpStatusCode.Unauthorized);

        using var changedSource = JoinRequest(ticket with { Source = Origin + "/shared/different.xlsx" });
        await AssertRejectedAsync(ocs, changedSource, HttpStatusCode.Unauthorized);
    }

    [Fact]
    public async Task Revision_requires_the_matching_ticket_client_participant_and_session_token()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        await fixture.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
        using var owner = fixture.Client("writer");
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        var ownerTicket = await fixture.GetTicketAsync(owner);
        var editorTicket = await fixture.GetTicketAsync(editor);
        var ownerSession = await JoinAsync(ocs, ownerTicket, "owner-client");
        var editorSession = await JoinAsync(ocs, editorTicket, "editor-client");
        Assert.Equal(ownerSession.SessionId, editorSession.SessionId);
        Assert.NotEqual(ownerSession.ParticipantId, editorSession.ParticipantId);

        using var editorSeatWithOwnerTicket = RevisionRequest(ownerTicket, editorSession);
        await AssertRejectedAsync(ocs, editorSeatWithOwnerTicket, HttpStatusCode.Unauthorized);
        using var changedParticipant = RevisionRequest(ownerTicket, ownerSession with { ParticipantId = editorSession.ParticipantId });
        await AssertRejectedAsync(ocs, changedParticipant, HttpStatusCode.Unauthorized);
        using var changedClient = RevisionRequest(ownerTicket, ownerSession with { ClientId = editorSession.ClientId });
        await AssertRejectedAsync(ocs, changedClient, HttpStatusCode.Unauthorized);
        using var changedToken = RevisionRequest(ownerTicket, ownerSession with { Token = ChangeToken(ownerSession.Token) });
        await AssertRejectedAsync(ocs, changedToken, HttpStatusCode.Unauthorized);
        using var missingToken = RevisionRequest(ownerTicket, ownerSession);
        Assert.True(missingToken.Headers.Remove(SessionTokenHeader));
        await AssertRejectedAsync(ocs, missingToken, HttpStatusCode.Unauthorized);

        using var valid = RevisionRequest(editorTicket, editorSession);
        using var response = await ocs.SendAsync(valid);
        await ReadReplyAsync(response);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Excel_omits_discovery_when_the_initial_dictionary_cannot_be_served(bool longName)
    {
        using var package = new MemoryStream();
        package.Write(MinimalXlsx.Create());
        using (var zip = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true))
        {
            if (longName) zip.CreateEntry("xl/" + new string('a', 510));
            else
                for (int i = zip.Entries.Count; i <= OfficePackageValidation.MaxCollaborationEntries; i++)
                    zip.CreateEntry($"xl/data/{i}.bin");
        }
        await using var fixture = await Fixture.StartAsync(originalWorkbook: package.ToArray());
        using var owner = fixture.Client("writer");
        AssertDiscoveryOmitted(await fixture.DiscoverAsync(owner));
    }

    [Fact]
    public async Task Rejoining_while_a_ticket_refreshes_preserves_both_participants_on_a_warm_peer()
    {
        var clock = new TicketClock();
        await using var fixture = await Fixture.StartAsync(clock: clock);
        await using var peer = await Fixture.StartAsync(shared: fixture, clock: clock);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        using var remote = peer.Client();
        var original = await fixture.GetTicketAsync(owner);
        var first = await JoinAsync(ocs, original);
        await GetRevisionAsync(remote, original, first);
        clock.Now += TimeSpan.FromMinutes(1);
        var fresh = await fixture.GetTicketAsync(owner);
        using var request = RevisionRequest(fresh, first);
        using var response = await ocs.SendAsync(request);
        var renewed = first with { Token = ReadResponseHeader(response, SessionTokenHeader) };
        var second = await JoinAsync(ocs, original, first.ClientId);
        Assert.NotEqual(first.ParticipantId, second.ParticipantId);
        await GetRevisionAsync(remote, fresh, renewed);
        using var duplicate = RevisionRequest(fresh, second);
        await AssertRejectedAsync(remote, duplicate, HttpStatusCode.Conflict);
        Assert.Equal(second.ParticipantId, (await JoinAsync(remote, original, first.ClientId)).ParticipantId);
        Assert.Equal(first.ParticipantId, (await JoinAsync(remote, fresh, first.ClientId)).ParticipantId);
    }

    [Fact]
    public async Task A_lost_renewal_reply_can_only_replay_the_same_committed_update_until_confirmation()
    {
        var clock = new TicketClock();
        await using var fixture = await Fixture.StartAsync(clock: clock);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var original = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, original, excel.ClientId.ToString("B"));
        var (snapshot, _) = await GetRevisionAsync(ocs, original, writer);
        var baseline = snapshot.GetProperty("NewRevisionId");
        var parts = CreateRevisionParts();
        await StageAsync(ocs, original, writer, parts);
        clock.Now += TimeSpan.FromMinutes(1);
        var fresh = await fixture.GetTicketAsync(owner);
        var edit = UpdateControl(baseline, writer.ClientId, Guid.NewGuid(), 1, "renew", parts);
        var accepted = AssertNextRevision(baseline, await AcceptUpdateAsync(ocs, fresh, writer, edit));

        await using var peer = await Fixture.StartAsync(shared: fixture, clock: clock);
        using var remote = peer.Client();
        using var changed = SessionRequest(fresh, writer, "UPDATE", edit.Replace("\"renew\"", "\"different\""));
        await AssertRejectedAsync(remote, changed, HttpStatusCode.Conflict);
        using var retry = SessionRequest(fresh, writer, "UPDATE", edit);
        using var response = await remote.SendAsync(retry);
        var (replay, _) = await ReadReplyAsync(response);
        Assert.True(replay.GetProperty("UpdateSkippedDueToReplay").GetBoolean());
        Assert.True(JsonElement.DeepEquals(accepted, replay.GetProperty("NewRevisionId")));
        var renewed = writer with { Token = ReadResponseHeader(response, SessionTokenHeader) };
        await GetRevisionAsync(ocs, fresh, renewed);
        using var superseded = SessionRequest(fresh, writer, "UPDATE", edit);
        await AssertRejectedAsync(remote, superseded, HttpStatusCode.Conflict);
    }

    [Fact]
    public async Task Excel_can_refresh_the_access_ticket_without_rejoining_or_reusing_the_previous_grant()
    {
        var clock = new TicketClock();
        await using var fixture = await Fixture.StartAsync(enabled: true, clock: clock);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var original = await fixture.GetTicketAsync(owner);
        var session = await JoinAsync(ocs, original);
        var (first, _) = await GetRevisionAsync(ocs, original, session);

        var current = original;
        foreach (var beforeExpiry in new[] { TimeSpan.FromMinutes(12), TimeSpan.FromSeconds(3) })
        {
            clock.Now = current.Expires - beforeExpiry;
            using var poll = RevisionRequest(current, session);
            using var hint = await ocs.SendAsync(poll);
            Assert.Equal(HttpStatusCode.OK, hint.StatusCode);
            Assert.False(hint.Headers.Contains(SessionTokenHeader));
            if (beforeExpiry < TimeSpan.FromMinutes(1))
            {
                Assert.Equal("True", ReadResponseHeader(hint, "RenewAccessTokenSoon"));
                Assert.Equal("60", ReadResponseHeader(hint, "MinimumAccessTokenExpiryInSeconds"));
            }
            else Assert.False(hint.Headers.Contains("RenewAccessTokenSoon"));
            var fresh = await fixture.GetTicketAsync(owner);
            using var request = RevisionRequest(fresh, session);
            using var response = await ocs.SendAsync(request);
            var (continued, _) = await ReadReplyAsync(response);
            Assert.True(JsonElement.DeepEquals(first.GetProperty("NewRevisionId"), continued.GetProperty("NewRevisionId")));
            var next = session with { Token = ReadResponseHeader(response, SessionTokenHeader) };
            Assert.NotEqual(session.Token, next.Token);
            using var superseded = RevisionRequest(current, session);
            await AssertRejectedAsync(ocs, superseded, HttpStatusCode.Conflict);
            using var oldProof = RevisionRequest(fresh, session);
            await AssertRejectedAsync(ocs, oldProof, HttpStatusCode.Conflict);
            clock.Now = current.Expires.AddSeconds(1);
            using var expired = RevisionRequest(fresh, session);
            await AssertRejectedAsync(ocs, expired, HttpStatusCode.Unauthorized);
            await GetRevisionAsync(ocs, fresh, next);
            current = fresh;
            session = next;
        }

        clock.Now += TimeSpan.FromMinutes(20);
        using var departed = RevisionRequest(await fixture.GetTicketAsync(owner), session);
        await AssertRejectedAsync(ocs, departed, HttpStatusCode.Unauthorized);
    }

    [Fact]
    public async Task Revoking_write_access_fences_a_previously_authorized_ticket_and_session()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        await fixture.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
        using var editor = fixture.Client("editor");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(editor);
        var session = await JoinAsync(ocs, ticket);

        await fixture.SetEditorAccessAsync(DocumentAccess.Read);
        Assert.NotEqual(ticket.AccessToken, (await fixture.GetTicketAsync(editor)).AccessToken);
        using var revision = RevisionRequest(ticket, session);
        await AssertRejectedAsync(ocs, revision, HttpStatusCode.Forbidden);
        using var join = JoinRequest(ticket);
        await AssertRejectedAsync(ocs, join, HttpStatusCode.Forbidden);
    }

    [Fact]
    public async Task Publishing_new_content_fences_the_old_session_and_serves_the_new_baseline()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        var oldSession = await JoinAsync(ocs, ticket);

        var replacement = RewriteWorkbookPart(fixture.Workbook, CompressionLevel.Optimal, sheetName: "Published");
        await fixture.PublishAsync(replacement);
        using var stale = RevisionRequest(ticket, oldSession);
        await AssertRejectedAsync(ocs, stale, HttpStatusCode.Gone);

        var newSession = await JoinAsync(ocs, ticket);
        Assert.NotEqual(oldSession.SessionId, newSession.SessionId);
        var cached = JsonNode.Parse(JoinControl)!.AsObject();
        cached["OCSSessionId"] = oldSession.SessionId;
        using var rejoin = OcsRequest(ticket, "JOIN_EXISTING_SESSION", oldSession.ClientId, Frame(cached.ToJsonString()));
        await AssertRejectedAsync(ocs, rejoin, HttpStatusCode.Gone);
        var (control, blobs) = await GetRevisionAsync(ocs, ticket, newSession);
        AssertWorkbookBlob(control, blobs, ReadZipMember(replacement, WorkbookPart));
    }

    [Fact]
    public async Task Soap_and_collaboration_have_independent_admission_capacity()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true, configure: options =>
        {
            options.MaxConcurrentRequests = options.MaxConcurrentRequestsPerSubject = 1;
            options.MaxQueuedRequests = options.MaxQueuedRequestsPerSubject = 0;
        });
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        var soapAdmission = fixture.Services.GetRequiredService<ProtocolRequestAdmission>();
        var ocsAdmission = fixture.Services.GetRequiredService<OcsAccess>().Admission;
        var subject = TestActor.Value.Identity.Subject;

        using (var held = (await soapAdmission.AcquireAsync(subject)).Lease)
        {
            Assert.NotNull(held);
            using var soap = fixture.DiscoveryRequest();
            using var overloaded = await owner.SendAsync(soap);
            Assert.Equal(HttpStatusCode.TooManyRequests, overloaded.StatusCode);
            await JoinAsync(ocs, ticket);
        }

        using (var held = (await ocsAdmission.AcquireAsync(subject)).Lease)
        {
            Assert.NotNull(held);
            using var join = JoinRequest(ticket);
            await AssertRejectedAsync(ocs, join, HttpStatusCode.TooManyRequests);
            Assert.Equal(ticket.Source, (await fixture.GetTicketAsync(owner)).Source);
        }
    }

    [Theory]
    [InlineData("raw JSON")]
    [InlineData("truncated terminator")]
    [InlineData("trailing bytes")]
    [InlineData("invalid JSON")]
    [InlineData("duplicate property")]
    [InlineData("invalid format list")]
    public async Task Join_rejects_malformed_frames_or_control(string malformed)
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        var body = malformed switch
        {
            "raw JSON" => Encoding.UTF8.GetBytes(JoinControl),
            "truncated terminator" => Frame(JoinControl)[..^1],
            "trailing bytes" => [.. Frame(JoinControl), 0],
            "invalid JSON" => Frame("{"),
            "duplicate property" => Frame("""{"SupportedFormats":["revStream"],"SupportedFormats":["revStream"]}"""),
            "invalid format list" => Frame("""{"SupportedFormats":"revStream"}"""),
            _ => throw new ArgumentOutOfRangeException(nameof(malformed)),
        };
        using var request = JoinRequest(ticket, body: body);
        await AssertRejectedAsync(ocs, request, HttpStatusCode.BadRequest);
        await JoinAsync(ocs, ticket);
    }

    [Theory]
    [InlineData("SupportedFormats", """["revStream",5]""", HttpStatusCode.BadRequest)]
    [InlineData("SupportedFormats", """["revStream","revStream"]""", HttpStatusCode.BadRequest)]
    [InlineData("SupportedFormats", """["other"]""", HttpStatusCode.NotImplemented)]
    [InlineData("ReadOnlyScenarioType", "[false]", HttpStatusCode.BadRequest)]
    [InlineData("SupportedReadOnlyFormats", "false", HttpStatusCode.BadRequest)]
    [InlineData("IsEnlightedMVLClient", "null", HttpStatusCode.BadRequest)]
    [InlineData("IsZipItCapableClient", "[]", HttpStatusCode.BadRequest)]
    [InlineData("CanAcceptCollabFormatChange", "1", HttpStatusCode.BadRequest)]
    [InlineData("ClientSupportsZipMode", "\"true\"", HttpStatusCode.BadRequest)]
    [InlineData("OCSSessionId", "[null]", HttpStatusCode.BadRequest)]
    [InlineData("ClientRequestMetadata", """[{"OfficeDocSessionId":[false]}]""", HttpStatusCode.BadRequest)]
    [InlineData("OCSSessionId", """["11111111-1111-1111-1111-111111111111","22222222-2222-2222-2222-222222222222"]""",
        HttpStatusCode.BadRequest)]
    [InlineData("ClientJoinRequestMetadata", "{}", HttpStatusCode.BadRequest)]
    [InlineData("ClientJoinRequestMetadata", "[{},{}]", HttpStatusCode.BadRequest)]
    [InlineData("ClientJoinRequestMetadata", "[false]", HttpStatusCode.BadRequest)]
    [InlineData("ClientJoinRequestMetadata", """[{"OfficeClientId":["bad-guid"]}]""", HttpStatusCode.BadRequest)]
    [InlineData("UnknownField", "[]", HttpStatusCode.NotImplemented)]
    public async Task Join_rejects_invalid_control_without_adding_a_participant(string field, string value, HttpStatusCode status)
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        var session = await JoinAsync(ocs, ticket);

        var control = JsonNode.Parse(JoinControl)!.AsObject();
        control[field] = JsonNode.Parse(value);
        using var invalid = JoinRequest(ticket, "rejected-client", Frame(control.ToJsonString()));
        await AssertRejectedAsync(ocs, invalid, status);

        using var rejoin = JoinRequest(ticket, session.ClientId);
        using var response = await ocs.SendAsync(rejoin);
        var (reply, _) = await ReadReplyAsync(response);
        Assert.Equal(1, reply.GetProperty("ConnectedClientCount").GetInt32());
        Assert.Equal(session.ParticipantId, ReadResponseHeader(response, ParticipantHeader));
    }

    [Fact]
    public async Task Join_existing_accepts_the_native_capabilities_and_session_id_shapes()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        using var absent = OcsRequest(ticket, "JOIN_EXISTING_SESSION", "excel-client", Frame(JoinControl));
        await AssertRejectedAsync(ocs, absent, HttpStatusCode.Gone);

        const string nativeJoin = """
            {
                "SupportedFormats":["revStream"],
                "SupportedReadOnlyFormats":["revStream"],
                "NewBuildHints":{"SkipCache":true},
                "IsEnlightedMVLClient":true,
                "IsZipItCapableClient":true,
                "CanAcceptCollabFormatChange":false,
                "ClientSupportsZipMode":true,
                "ClientJoinRequestMetadata":[{"OfficeClientId":["11111111-1111-1111-1111-111111111111"]}],
                "ClientRequestMetadata":[{"OfficeSessionId":["22222222-2222-2222-2222-222222222222"],"OfficeDocSessionId":[1]}],
                "OCSSessionId":[]
            }
            """;
        using var join = JoinRequest(ticket, body: Frame(nativeJoin));
        using var joined = await ocs.SendAsync(join);
        var (control, _) = await ReadReplyAsync(joined);
        Assert.Equal("revStream", control.GetProperty("SessionFormat").GetString());
        Assert.False(control.GetProperty("SupportsZipMode").GetBoolean());
        string id = ReadResponseHeader(joined, SessionHeader);
        string participant = ReadResponseHeader(joined, ParticipantHeader);

        var rejoin = JsonNode.Parse(nativeJoin)!.AsObject();
        rejoin["SupportedFormats"] = new JsonArray("other:" + new string('a', 512), "revStream");
        rejoin["ReadOnlyScenarioType"] = new JsonArray();
        rejoin["ClientJoinRequestMetadata"] = JsonNode.Parse("""[{"OfficeClientId":"11111111-1111-1111-1111-111111111111"}]""");
        foreach (var requested in new[] { "[]", JsonSerializer.Serialize(id), JsonSerializer.Serialize(new[] { id }) })
        {
            rejoin["OCSSessionId"] = JsonNode.Parse(requested);
            using var request = OcsRequest(ticket, "JOIN_EXISTING_SESSION", "excel-client", Frame(rejoin.ToJsonString()));
            using var response = await ocs.SendAsync(request);
            var (reply, _) = await ReadReplyAsync(response);
            Assert.Equal(1, reply.GetProperty("ConnectedClientCount").GetInt32());
            Assert.Equal(id, ReadResponseHeader(response, SessionHeader));
            Assert.Equal(participant, ReadResponseHeader(response, ParticipantHeader));
        }
    }

    [Fact]
    public async Task Malformed_revision_controls_leave_the_staged_edit_available_without_checkpointing()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        const string metadata = """[{"OfficeSessionId":["11111111-1111-1111-1111-111111111111"],"OfficeDocSessionId":[1]}]""";
        var (baseline, blobs) = await GetRevisionAsync(ocs, ticket, writer, $$"""{"ClientRequestMetadata":{{metadata}}}""");
        AssertWorkbookBlob(baseline, blobs, ReadZipMember(fixture.Workbook, WorkbookPart));
        var revision = baseline.GetProperty("NewRevisionId");
        var parts = CreateRevisionParts();
        await StageAsync(ocs, ticket, writer, parts);

        string edit = UpdateControl(revision, writer.ClientId, Guid.NewGuid(), 1, "control-validation", parts);
        (string Field, string Value, HttpStatusCode Status)[] invalidUpdates =
        [
            ("ClientRequestMetadata", """[{"OfficeDocSessionId":["1"]}]""", HttpStatusCode.BadRequest),
            ("ClockData", "[0]", HttpStatusCode.BadRequest),
            ("ClockData", $$"""[{"ClientId":"{{writer.ClientId}}","ClockPrefix":"{{Guid.Empty:D}}","ClockValue":1}]""",
                HttpStatusCode.BadRequest),
            ("ClockData", $$"""[{"ClientId":"{{Guid.Empty:D}}","ClockPrefix":"{{Guid.NewGuid():D}}","ClockValue":1}]""",
                HttpStatusCode.BadRequest),
            ("UpdateDictionary", """{"Items":[{"Key":"main/xl/styles.xml","Value":[]}]}""", HttpStatusCode.BadRequest),
            ("BlobOptions", "{}", HttpStatusCode.BadRequest),
            ("BlobOptions", """[{"ExclusionFilter":[{"UnknownFilter":[]}]}]""", HttpStatusCode.NotImplemented),
            ("UnknownField", "[]", HttpStatusCode.NotImplemented),
        ];
        foreach (var (field, value, status) in invalidUpdates)
        {
            var invalid = JsonNode.Parse(edit)!.AsObject();
            invalid[field] = JsonNode.Parse(value);
            using var request = SessionRequest(ticket, writer, "UPDATE", invalid.ToJsonString());
            await AssertRejectedAsync(ocs, request, status);
        }

        var update = JsonNode.Parse(edit)!.AsObject();
        update["ClientRequestMetadata"] = JsonNode.Parse(metadata);
        var accepted = await AcceptUpdateAsync(ocs, ticket, writer, update.ToJsonString());
        var liveRevision = AssertNextRevision(revision, accepted);

        (string Field, string Value, HttpStatusCode Status)[] invalidPolls =
        [
            ("ClientRequestMetadata", "null", HttpStatusCode.BadRequest),
            ("ClientRequestMetadata", """[{"OfficeSessionId":[5]}]""", HttpStatusCode.BadRequest),
            ("BaseRevisionId", "[[]]", HttpStatusCode.BadRequest),
            ("ForceSynchronizeIfConditions", "[false]", HttpStatusCode.BadRequest),
            ("ForceSynchronizeIfConditions", """[{"OcsRevisionNotOnHost":[null]}]""", HttpStatusCode.BadRequest),
            ("BlobOptions", """{"ExclusionFilter":[{"MinimumBlobSize":[true]}]}""", HttpStatusCode.BadRequest),
            ("BlobOptions", """{"ExclusionFilter":[{"UnknownFilter":[]}]}""", HttpStatusCode.NotImplemented),
            ("RequiredHostVersion", "[{}]", HttpStatusCode.BadRequest),
            ("RequestedFormat", "[]", HttpStatusCode.BadRequest),
            ("UnknownField", "[]", HttpStatusCode.NotImplemented),
        ];
        foreach (var (field, value, status) in invalidPolls)
        {
            var invalid = JsonNode.Parse(PollControl(revision))!.AsObject();
            invalid["ForceHostSaveBeforeReturn"] = true;
            invalid[field] = JsonNode.Parse(value);
            using var request = RevisionRequest(ticket, writer, invalid.ToJsonString());
            await AssertRejectedAsync(ocs, request, status);
        }

        var poll = JsonNode.Parse(PollControl(revision))!.AsObject();
        poll["ClientRequestMetadata"] = JsonNode.Parse(
            """[{"OfficeSessionId":"11111111-1111-1111-1111-111111111111","OfficeDocSessionId":[1]}]""");
        var (overlay, liveBlobs) = await GetRevisionAsync(ocs, ticket, writer, poll.ToJsonString());
        AssertOverlay(liveRevision, overlay, parts);
        AssertBlobs(liveBlobs, parts);
        Assert.Equal(fixture.Workbook, await owner.GetByteArrayAsync(WorkbookPath));
    }

    [Fact]
    public async Task Key_only_update_item_removes_a_package_member()
    {
        const string part = "custom/unused.xml";
        const string key = "main/" + part;
        using var bytes = new MemoryStream();
        bytes.Write(MinimalXlsx.Create());
        bytes.Position = 0;
        using (var archive = new ZipArchive(bytes, ZipArchiveMode.Update, leaveOpen: true))
        using (var content = new StreamWriter(archive.CreateEntry(part).Open()))
            content.Write("<unused/>");

        await using var fixture = await Fixture.StartAsync(enabled: true, originalWorkbook: bytes.ToArray());
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (baseline, _) = await GetRevisionAsync(ocs, ticket, writer);
        Assert.Contains(baseline.GetProperty("RevisionContent").GetProperty("Items").EnumerateArray(),
            item => item.GetProperty("Key").ValueEquals(key));

        var revision = baseline.GetProperty("NewRevisionId");
        var update = JsonNode.Parse(UpdateControl(revision, writer.ClientId, Guid.NewGuid(), 1, "delete-part", [], getNewRevisionContent: true))!;
        update["UpdateDictionary"] = JsonSerializer.SerializeToNode(new { Items = new[] { new { Key = key } } });
        var accepted = await AcceptUpdateAsync(ocs, ticket, writer, update.ToJsonString());
        var deleted = Assert.Single(Assert.Single(accepted.GetProperty("NewRevisionContent").EnumerateArray())
            .GetProperty("Items").EnumerateArray());
        Assert.Equal(key, deleted.GetProperty("Key").GetString());
        Assert.False(deleted.TryGetProperty("Value", out _));
        using var saved = new MemoryStream(await owner.GetByteArrayAsync(WorkbookPath));
        using var package = new ZipArchive(saved, ZipArchiveMode.Read);
        Assert.Null(package.GetEntry(part));
    }

    [Fact]
    public async Task Failure_before_the_response_starts_discards_the_length_and_session_headers()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true, configureApp: app =>
        {
            app.Use(async (context, next) =>
            {
                if (context.Request.Path != OcsPath)
                {
                    await next(context);
                    return;
                }
                var previous = context.Features.Get<IHttpResponseBodyFeature>()!;
                context.Features.Set<IHttpResponseBodyFeature>(new RejectResponseWriter(previous));
                try { await next(context); }
                finally { context.Features.Set(previous); }
            });
        });
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        using var request = JoinRequest(ticket);
        using var response = await ocs.SendAsync(request);
        Assert.Equal(HttpStatusCode.InternalServerError, response.StatusCode);
        AssertCachePolicy(response);
        Assert.False(response.Headers.Contains(SessionHeader));
        Assert.False(response.Headers.Contains(ParticipantHeader));
        Assert.False(response.Headers.Contains(SessionTokenHeader));
        Assert.False(response.Content.Headers.Contains("Content-Length"));
        Assert.Null(response.Content.Headers.ContentType);
        Assert.Empty(await response.Content.ReadAsByteArrayAsync());
    }

    private sealed class RejectResponseWriter(IHttpResponseBodyFeature previous)
        : StreamResponseBodyFeature(previous.Stream, previous), IHttpResponseBodyFeature
    {
        PipeWriter IHttpResponseBodyFeature.Writer => throw new InvalidDataException("Test response write failure.");
    }

    private static void AssertDiscoveryOmitted(Dictionary<string, string> properties)
    {
        Assert.True(properties.ContainsKey("vti_filesize"));
        Assert.False(properties.ContainsKey(EndpointProperty));
        Assert.False(properties.ContainsKey(SourceProperty));
        Assert.False(properties.ContainsKey(TokenProperty));
    }

    private static async Task AssertRejectedAsync(HttpClient client, HttpRequestMessage request, HttpStatusCode status)
    {
        using var response = await client.SendAsync(request);
        Assert.Equal(status, response.StatusCode);
        AssertCachePolicy(response);
        Assert.False(response.Headers.Contains(SessionHeader));
        Assert.False(response.Headers.Contains(ParticipantHeader));
        Assert.False(response.Headers.Contains(SessionTokenHeader));
        Assert.Empty(await response.Content.ReadAsByteArrayAsync());
        if (status == HttpStatusCode.TooManyRequests)
            Assert.Equal(TimeSpan.FromSeconds(1), response.Headers.RetryAfter?.Delta);
    }

    private static async Task<Session> JoinAsync(HttpClient client, Ticket ticket, string clientId = "excel-client")
    {
        using var request = JoinRequest(ticket, clientId);
        using var response = await client.SendAsync(request);
        var (control, _) = await ReadReplyAsync(response);
        Assert.Equal("revStream", control.GetProperty("SessionFormat").GetString());
        return new(clientId, ReadResponseHeader(response, SessionHeader), ReadResponseHeader(response, ParticipantHeader),
            ReadResponseHeader(response, SessionTokenHeader));
    }

    private static HttpRequestMessage JoinRequest(Ticket ticket, string clientId = "excel-client", byte[]? body = null) =>
        OcsRequest(ticket, "JOIN_SESSION", clientId, body ?? Frame(JoinControl));

    private static async Task<(JsonElement Control, List<Blob> Blobs)> GetRevisionAsync(
        HttpClient client, Ticket ticket, Session session, string control = "{}")
    {
        using var request = RevisionRequest(ticket, session, control);
        using var response = await client.SendAsync(request, HttpCompletionOption.ResponseHeadersRead);
        return await ReadReplyAsync(response);
    }

    private static HttpRequestMessage RevisionRequest(Ticket ticket, Session session, string control = "{}") =>
        SessionRequest(ticket, session, "GET_REVISION", control);

    private static HttpRequestMessage SessionRequest(Ticket ticket, Session session, string operation, string control)
    {
        var request = OcsRequest(ticket, operation, session.ClientId, Frame(control));
        request.Headers.Add(SessionHeader, session.SessionId);
        request.Headers.Add(ParticipantHeader, session.ParticipantId);
        request.Headers.Add(SessionTokenHeader, session.Token);
        return request;
    }

    private static HttpRequestMessage OcsRequest(Ticket ticket, string operation, string clientId, byte[] body)
    {
        var request = new HttpRequestMessage(HttpMethod.Post, ticket.Endpoint) { Content = OcsContent(body) };
        request.Headers.Add(OverrideHeader, operation);
        request.Headers.Add(ClientHeader, clientId);
        request.Headers.Add(SourceHeader, ticket.Source);
        request.Headers.Add(AccessHeader, ticket.AccessToken);
        return request;
    }

    private static ByteArrayContent OcsContent(byte[] body)
    {
        var content = new ByteArrayContent(body);
        content.Headers.ContentType = new(MediaType);
        return content;
    }

    private static string ReadResponseHeader(HttpResponseMessage response, string name)
    {
        Assert.True(response.Headers.TryGetValues(name, out var values), $"Missing {name} response header.");
        var value = Assert.Single(values);
        Assert.False(string.IsNullOrWhiteSpace(value), $"Empty {name} response header.");
        return value;
    }

    private static void AssertCachePolicy(HttpResponseMessage response)
    {
        Assert.True(response.Headers.CacheControl?.Private);
        Assert.True(response.Headers.CacheControl?.NoStore);
    }

    private static byte[] Frame(string json)
    {
        var payload = Encoding.UTF8.GetBytes(json);
        var message = new byte[FrameHeaderBytes + payload.Length + FrameHeaderBytes];
        BinaryPrimitives.WriteUInt32BigEndian(message, JsonFrame);
        BinaryPrimitives.WriteUInt64BigEndian(message.AsSpan(8), (ulong)payload.Length);
        payload.CopyTo(message.AsSpan(FrameHeaderBytes));
        BinaryPrimitives.WriteUInt32BigEndian(message.AsSpan(FrameHeaderBytes + payload.Length), TerminatorFrame);
        return message;
    }

    // Read the wire envelope independently of the server codec.
    private static async Task<(JsonElement Control, List<Blob> Blobs)> ReadReplyAsync(HttpResponseMessage response)
    {
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal(MediaType, response.Content.Headers.ContentType?.ToString());
        AssertCachePolicy(response);
        Assert.True(response.Content.Headers.Contains("Content-Length"));
        var contentLength = response.Content.Headers.ContentLength;
        var bytes = await response.Content.ReadAsByteArrayAsync();
        Assert.Equal((long)bytes.Length, contentLength);

        int offset = 0;
        var (controlType, controlName, controlPayload) = ReadFrame();
        Assert.Equal(JsonFrame, controlType);
        Assert.True(controlName.IsEmpty);
        using var parsed = JsonDocument.Parse(controlPayload);
        Assert.Equal(JsonValueKind.Object, parsed.RootElement.ValueKind);

        var blobs = new List<Blob>();
        while (true)
        {
            var (type, name, payload) = ReadFrame();
            if (type == TerminatorFrame)
            {
                Assert.True(name.IsEmpty);
                Assert.True(payload.IsEmpty);
                Assert.Equal(bytes.Length, offset);
                return (parsed.RootElement.Clone(), blobs);
            }
            Assert.Equal(BlobFrame, type);
            using var blobName = JsonDocument.Parse(name);
            var reference = blobName.RootElement.GetProperty("BlobId").GetString();
            Assert.NotNull(reference);
            blobs.Add(new(reference, payload));
        }

        (uint Type, ReadOnlyMemory<byte> Name, ReadOnlyMemory<byte> Payload) ReadFrame()
        {
            Assert.True(bytes.Length - offset >= FrameHeaderBytes, "Missing or truncated frame header.");
            var header = bytes.AsSpan(offset, FrameHeaderBytes);
            var type = BinaryPrimitives.ReadUInt32BigEndian(header);
            var nameLength = BinaryPrimitives.ReadUInt32BigEndian(header[4..]);
            var payloadLength = BinaryPrimitives.ReadUInt64BigEndian(header[8..]);
            offset += FrameHeaderBytes;
            Assert.True(nameLength <= bytes.Length - offset, "Truncated frame name.");
            var name = bytes.AsMemory(offset, (int)nameLength);
            offset += name.Length;
            Assert.True(payloadLength <= (ulong)(bytes.Length - offset), "Truncated frame payload.");
            var payload = bytes.AsMemory(offset, (int)payloadLength);
            offset += payload.Length;
            return (type, name, payload);
        }
    }

    private static string ChangeToken(string token)
    {
        var chars = token.ToCharArray();
        int middle = chars.Length / 2;
        chars[middle] = chars[middle] == 'A' ? 'B' : 'A';
        return new(chars);
    }

    private static JsonElement GetWorkbookValue(JsonElement control)
    {
        var items = control.GetProperty("RevisionContent").GetProperty("Items");
        var workbook = Assert.Single(items.EnumerateArray(), item => item.GetProperty("Key").ValueEquals("main/" + WorkbookPart));
        return Assert.Single(workbook.GetProperty("Value").EnumerateArray());
    }

    private static void AssertWorkbookBlob(JsonElement control, List<Blob> blobs, ZipMember workbook)
    {
        var value = GetWorkbookValue(control);
        var reference = value.GetProperty("BlobReference").GetString();
        Assert.NotNull(reference);
        Assert.Equal(16, Convert.FromBase64String(reference).Length);
        Assert.Equal(workbook.Payload.Length, value.GetProperty("BlobSize").GetInt64());

        var attributes = value.GetProperty("Attributes").GetBytesFromBase64();
        Assert.Equal(16, attributes.Length);
        Assert.Equal((ushort)1, BinaryPrimitives.ReadUInt16LittleEndian(attributes));
        Assert.Equal(workbook.Method, BinaryPrimitives.ReadUInt16LittleEndian(attributes.AsSpan(2)));
        Assert.Equal(workbook.Crc32, BinaryPrimitives.ReadUInt32LittleEndian(attributes.AsSpan(4)));
        Assert.Equal(workbook.UncompressedLength, BinaryPrimitives.ReadUInt32LittleEndian(attributes.AsSpan(8)));
        Assert.Equal((uint)workbook.Payload.Length, BinaryPrimitives.ReadUInt32LittleEndian(attributes.AsSpan(12)));

        var blob = Assert.Single(blobs, blob => blob.Reference == reference);
        Assert.True(workbook.Payload.Span.SequenceEqual(blob.Payload.Span),
            "The type-2 blob must contain the original ZIP member payload.");
    }

    // The test fixtures are small ZIP32 archives without comments. Read their central-directory
    // metadata and locate the member bytes directly, without using the server's package reader.
    private static ZipMember ReadZipMember(byte[] package, string path)
    {
        var end = package.AsSpan(package.Length - 22);
        Assert.Equal(0x06054b50u, BinaryPrimitives.ReadUInt32LittleEndian(end));
        int directoryOffset = (int)BinaryPrimitives.ReadUInt32LittleEndian(end[16..]);
        int entryCount = BinaryPrimitives.ReadUInt16LittleEndian(end[10..]);
        for (int i = 0; i < entryCount; i++)
        {
            var entry = package.AsSpan(directoryOffset);
            Assert.Equal(0x02014b50u, BinaryPrimitives.ReadUInt32LittleEndian(entry));
            int nameLength = BinaryPrimitives.ReadUInt16LittleEndian(entry[28..]);
            int extraLength = BinaryPrimitives.ReadUInt16LittleEndian(entry[30..]);
            int commentLength = BinaryPrimitives.ReadUInt16LittleEndian(entry[32..]);
            directoryOffset += 46 + nameLength + extraLength + commentLength;
            if (Encoding.UTF8.GetString(entry.Slice(46, nameLength)) != path) continue;

            var method = BinaryPrimitives.ReadUInt16LittleEndian(entry[10..]);
            var crc32 = BinaryPrimitives.ReadUInt32LittleEndian(entry[16..]);
            int compressedLength = (int)BinaryPrimitives.ReadUInt32LittleEndian(entry[20..]);
            var uncompressedLength = BinaryPrimitives.ReadUInt32LittleEndian(entry[24..]);
            int localOffset = (int)BinaryPrimitives.ReadUInt32LittleEndian(entry[42..]);
            var local = package.AsSpan(localOffset);
            Assert.Equal(0x04034b50u, BinaryPrimitives.ReadUInt32LittleEndian(local));
            int localNameLength = BinaryPrimitives.ReadUInt16LittleEndian(local[26..]);
            int localExtraLength = BinaryPrimitives.ReadUInt16LittleEndian(local[28..]);
            int payloadOffset = localOffset + 30 + localNameLength + localExtraLength;
            return new(method, crc32, uncompressedLength, package.AsMemory(payloadOffset, compressedLength));
        }
        throw new InvalidDataException($"Missing ZIP member {path} in the test fixture.");
    }

    private static byte[] RewriteWorkbookPart(byte[] package, CompressionLevel compression, string? sheetName = null)
    {
        using var bytes = new MemoryStream();
        bytes.Write(package);
        bytes.Position = 0;
        using (var archive = new ZipArchive(bytes, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = archive.GetEntry(WorkbookPart)!;
            XDocument workbook;
            using (var original = entry.Open())
                workbook = XDocument.Load(original);
            XNamespace ns = workbook.Root!.Name.Namespace;
            if (sheetName is not null)
                workbook.Root.Element(ns + "sheets")!.Element(ns + "sheet")!.SetAttributeValue("name", sheetName);
            entry.Delete();
            using var replacement = archive.CreateEntry(WorkbookPart, compression).Open();
            workbook.Save(replacement);
        }
        return bytes.ToArray();
    }

    private sealed record Ticket(Uri Endpoint, string Source, string AccessToken, DateTimeOffset Expires);
    private sealed record Session(string ClientId, string SessionId, string ParticipantId, string Token);
    private sealed record Blob(string Reference, ReadOnlyMemory<byte> Payload);
    private sealed record ZipMember(ushort Method, uint Crc32, uint UncompressedLength, ReadOnlyMemory<byte> Payload);

    private sealed class TicketClock : TimeProvider
    {
        internal DateTimeOffset Now { get; set; } = DateTimeOffset.UtcNow;
        public override DateTimeOffset GetUtcNow() => Now;
    }

    private sealed record SharedDocument(StorageProvider Storage, IDataProtectionProvider Protection,
        DocumentHead Head, byte[] Workbook);

    private sealed class Fixture(WebApplication app, SharedDocument document) : IAsyncDisposable
    {
        private TestServer Server => app.GetTestServer();
        public CellBridgeDocumentService Documents => Services.GetRequiredService<CellBridgeDocumentService>();
        private SharedDocument Document { get; } = document;
        public DocumentHead Head => Document.Head;
        public IServiceProvider Services => app.Services;
        public byte[] Workbook => Document.Workbook;

        public static async Task<Fixture> StartAsync(bool? enabled = null, Action<CellBridgeOptions>? configure = null,
            bool storeWorkbookPart = false, Action<WebApplication>? configureApp = null, byte[]? originalWorkbook = null,
            TimeProvider? clock = null, string documentPath = WorkbookPath, Fixture? shared = null,
            ICollaborationRepository? rooms = null, int? roomBudgetBytes = null, StorageProvider? provider = null,
            ICellBridgeAuthorizationPolicy? policy = null)
        {
            var document = shared?.Document;
            var storage = document?.Storage ?? provider ?? TestStorage.Memory(clock: clock);
            var protection = document?.Protection ?? new EphemeralDataProtectionProvider();
            var builder = WebApplication.CreateBuilder();
            builder.WebHost.UseTestServer();
            TestActor.Register(builder.Services);
            if (policy is not null) builder.Services.AddSingleton(policy);
            if (clock is not null) builder.Services.AddSingleton(clock);
            builder.Services.AddCellBridge(storage, requireDurability: false, configure: options =>
            {
                options.PublicOrigin = Origin;
                if (enabled.HasValue) options.EnableOfficeCollaboration = enabled.Value;
                configure?.Invoke(options);
            });
            builder.Services.AddSingleton(protection);
            if (rooms is not null) builder.Services.AddSingleton(rooms);
            if (roomBudgetBytes is { } capacity)
                builder.Services.AddSingleton(sp => new OcsBlobBudget(sp.GetRequiredService<OcsRoomRegistry>(), capacity));

            var app = builder.Build();
            try
            {
                configureApp?.Invoke(app);
                app.UseAuthentication();
                app.UseAuthorization();
                app.MapCellBridge();
                if (document is null)
                {
                    var workbook = originalWorkbook ?? MinimalXlsx.Create();
                    if (storeWorkbookPart) workbook = RewriteWorkbookPart(workbook, CompressionLevel.NoCompression);
                    var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
                    var head = await documents.CreateAsync(documentPath, workbook, TestActor.Value);
                    Assert.NotNull(head);
                    document = new(storage, protection, head, workbook);
                }
                await app.StartAsync();
                return new(app, document);
            }
            catch
            {
                await app.DisposeAsync();
                throw;
            }
        }

        public HttpClient Client(string? user = null, bool https = true)
        {
            var client = user is null ? Server.CreateClient() : TestActor.CreateClient(Server, user);
            client.BaseAddress = new(https ? Origin : "http://office.example");
            return client;
        }

        public HttpRequestMessage DiscoveryRequest()
        {
            var properties = new FssHttpSubRequest
            {
                Type = SubRequestType.Properties,
                SubRequestToken = 1,
                SubRequestDataAttributes = { ["Properties"] = "PropertyGet" },
                SubRequestDataXml = new XElement("SubRequestData", new XElement("PropertyIds",
                    new[] { "vti_filesize", EndpointProperty, SourceProperty, TokenProperty, TtlProperty }
                        .Select(id => new XElement("PropertyId", new XAttribute("id", id))))).ToString(),
            };
            var discovery = new CellStorageRequest
            {
                CorrelationId = Guid.NewGuid(),
                Requests = [new()
                {
                    Url = Origin + Head.Path, RequestToken = 1,
                    ResourceId = Head.ResourceId.ToString("N"), UseResourceId = true,
                    SubRequests = [properties],
                }],
            };
            return new(HttpMethod.Post, "/_vti_bin/cellstorage.svc")
            {
                Content = new StringContent(CellStorageRequestSerializer.Serialize(discovery, null), Encoding.UTF8, "text/xml"),
            };
        }

        public async Task<Dictionary<string, string>> DiscoverAsync(HttpClient client)
        {
            using var request = DiscoveryRequest();
            using var response = await client.SendAsync(request);
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);
            var soap = CellStorageResponseParser.Parse(await response.Content.ReadAsStringAsync());
            var properties = Assert.Single(Assert.Single(soap.Responses).SubResponses);
            Assert.Equal("Success", properties.ErrorCode);
            return XElement.Parse(properties.SubResponseDataXml!).Elements().ToDictionary(
                element => (string)element.Attribute("id")!, element => (string)element.Attribute("value")!);
        }

        public async Task<Ticket> GetTicketAsync(HttpClient client)
        {
            var properties = await DiscoverAsync(client);
            Assert.NotEmpty(properties[TokenProperty]);
            return new(new Uri(properties[EndpointProperty]), properties[SourceProperty], properties[TokenProperty],
                DateTimeOffset.FromUnixTimeMilliseconds(long.Parse(properties[TtlProperty], CultureInfo.InvariantCulture)));
        }

        public Task SetEditorAccessAsync(DocumentAccess access) =>
            SetAccessAsync([new("tests:editor", access)]);

        public async Task SetAccessAsync(IEnumerable<KeyValuePair<string, DocumentAccess>> grants)
        {
            var current = await Documents.Provider.Documents.ReadControlAsync(Head.ResourceId);
            Assert.NotNull(current);
            await TestStorage.SetPermissionsAsync(Documents.Provider, Head.ResourceId, current.Head.Security with
            {
                Grants = current.Head.Security.Grants.SetItems(grants),
            });
        }

        public async Task<ulong> FileKnowledgeAsync()
        {
            var current = await Documents.Provider.Documents.ReadControlAsync(Head.ResourceId);
            Assert.NotNull(current);
            return Assert.Single(current.Partitions, partition => partition.Kind == 0).Knowledge;
        }

        public async Task PublishAsync(byte[] bytes)
        {
            const string token = "test-host-save";
            var locks = new SharedDocumentLocks(Documents);
            var @lock = await locks.ApplyAsync(Head.ResourceId, HostLockOperation.Acquire, token, TestActor.Value);
            Assert.True(@lock.Success);
            using var content = new MemoryStream(bytes);
            await Documents.SaveWholeFileAsync(Head.ResourceId, content, "publish-test-workbook", TestActor.Value, token);
            Assert.True((await locks.ApplyAsync(Head.ResourceId, HostLockOperation.Release, token, TestActor.Value)).Success);
            var current = await Documents.Provider.Documents.ReadControlAsync(Head.ResourceId);
            Assert.NotNull(current);
            Assert.Equal(Head.LifecycleGeneration, current.Head.LifecycleGeneration);
            Assert.True(current.Head.ContentVersion > Head.ContentVersion);
        }

        public ValueTask DisposeAsync() => app.DisposeAsync();
    }
}
