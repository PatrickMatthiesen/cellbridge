using System.Buffers.Binary;
using System.Data.Common;
using System.IO.Hashing;
using System.Net;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.Client.Excel;
using CellBridge.FssHttp;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;
using CellBridge.TestFixtures;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.TestHost;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Npgsql;

namespace CellBridge.Storage.Tests;

public sealed class OfficeCollaborationMultipleHostTests(OfficeRealTimeMultipleHostTests.SharedBackendFixture backend)
    : IClassFixture<OfficeRealTimeMultipleHostTests.SharedBackendFixture>
{
    private const string Origin = "https://ocs.integration.test";
    private const string EndpointProperty = "OfficeCollaborationServiceEndpointUrl";
    private const string SourceProperty = "WopiSrc";
    private const string TokenProperty = "WopiAccessToken";
    private const string SessionHeader = "MOCSI-SessionID";
    private const string ParticipantHeader = "MOCSI-ClientSessionID";
    private const string SessionTokenHeader = "MOCSI-SessionToken";
    private const string MediaType = "ocs/framejson";
    private const int FrameHeaderLength = 16;
    private const uint TerminatorFrame = 1, BlobFrame = 2, JsonFrame = 3;

    [Theory]
    [InlineData("GET_REVISION")]
    [InlineData("GET_BLOBS")]
    public async Task A_poll_cannot_pair_an_earlier_grant_with_an_edit_made_after_revocation(string operation)
    {
        var keys = Directory.CreateTempSubdirectory("cellbridge-ocs-grants-");
        try
        {
            string name = "ocs-grants-" + Guid.NewGuid().ToString("N");
            var pause = new PausePoll();
            await using var first = await StartHostAsync(keys, name);
            await using var second = await StartHostAsync(keys, name, pause: pause);
            using var owner = ActorClient(first, "writer");
            using var editor = ActorClient(second, "editor");
            using var writerHost = OcsClient(first);
            using var readerHost = OcsClient(second);
            var documents = first.Services.GetRequiredService<CellBridgeDocumentService>();
            var head = Assert.IsType<DocumentHead>(await documents.CreateAsync(
                $"/shared/{name}/revocation.xlsx", MinimalXlsx.Create(), TestActor.Value));
            await TestStorage.SetPermissionsAsync(documents.Provider, head.ResourceId, head.Security with
            {
                Grants = head.Security.Grants.SetItem("tests:editor", DocumentAccess.Read)
            });
            string client = await JoinNativeAsync(owner, head);
            var writer = await JoinAsync(writerHost, await DiscoverAsync(owner, head), client, 1);
            var reader = await JoinAsync(readerHost, await DiscoverAsync(editor, head), Guid.NewGuid().ToString("B"), 2);
            var baseline = Revision((await SendAsync(readerHost, reader, "GET_REVISION", "{}")).Control);
            var change = new Proposal(42, "ipRlDgdDLm4ih//KG/y6qA==", "YHJm8XkTgHvc6GGdW7epVg==").RevisionPart;
            var control = operation == "GET_REVISION" ? Poll(baseline) :
                JsonSerializer.Serialize(new { Blobs = new[] { change.BlobReference } });

            using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
            pause.Arm();
            using var prior = Request(reader, operation, control);
            var waiting = readerHost.SendAsync(prior, timeout.Token);
            try
            {
                await pause.Selected.Task.WaitAsync(timeout.Token);
                await TestStorage.SetPermissionsAsync(documents.Provider, head.ResourceId, head.Security);
                var update = await SendAsync(writerHost, writer, "UPDATE", Update(baseline, change), change);
                var next = AssertNextRevision(baseline, update.Control);
                var refreshed = await SendAsync(readerHost, writer, "GET_REVISION", Poll(baseline)).WaitAsync(timeout.Token);
                AssertOverlay(refreshed, next, change);
                if (operation == "GET_BLOBS")
                {
                    var download = await SendAsync(readerHost, writer, operation, control).WaitAsync(timeout.Token);
                    Assert.Equal(change.Payload, download.Blobs[change.BlobReference]);
                }
            }
            finally { pause.Release.TrySetResult(); }

            using var response = await waiting;
            Assert.Equal(HttpStatusCode.Forbidden, response.StatusCode);
            Assert.Empty(await response.Content.ReadAsByteArrayAsync(timeout.Token));
        }
        finally { keys.Delete(recursive: true); }
    }

    [Fact]
    public async Task Competing_writers_acknowledge_one_edit_and_recover_it_after_both_hosts_restart()
    {
        var keys = Directory.CreateTempSubdirectory("cellbridge-ocs-hosts-");
        try { await RunClusterScenarioAsync(keys); }
        finally { keys.Delete(recursive: true); }
    }

    private async Task RunClusterScenarioAsync(DirectoryInfo keys)
    {
        string roomNamespace = "ocs-tests-" + Guid.NewGuid().ToString("N");
        var race = new CompetingWrites();
        var workbook = MinimalXlsx.Create();
        var proposals = new[]
        {
            new Proposal(42, "ipRlDgdDLm4ih//KG/y6qA==", "YHJm8XkTgHvc6GGdW7epVg=="),
            new Proposal(73, "eGnzmI1VB5WqUYrnCKhcZw==", "GXF8sV0mUo+MW5D6suFkWQ=="),
        };
        DocumentHead head;
        Member[] members;
        JsonElement baseline, accepted;
        string[] updates;
        int winner;
        CollaborationCursor committedCursor;

        await using (var first = await StartHostAsync(keys, roomNamespace, race))
        await using (var second = await StartHostAsync(keys, roomNamespace, race))
        {
            Assert.NotSame(first.Services.GetRequiredService<OcsRoomRegistry>(), second.Services.GetRequiredService<OcsRoomRegistry>());
            Assert.NotSame(first.Services.GetRequiredService<IDataProtectionProvider>(), second.Services.GetRequiredService<IDataProtectionProvider>());
            Assert.NotSame(first.Services.GetRequiredService<IOfficeRealTimeBackplane>(), second.Services.GetRequiredService<IOfficeRealTimeBackplane>());
            using var writer = ActorClient(first, "writer");
            using var editor = ActorClient(second, "editor");
            using var firstOcs = OcsClient(first);
            using var secondOcs = OcsClient(second);

            var documents = first.Services.GetRequiredService<CellBridgeDocumentService>();
            head = Assert.IsType<DocumentHead>(
                await documents.CreateAsync($"/shared/{roomNamespace}/overlap.xlsx", workbook, TestActor.Value));
            await TestStorage.SetPermissionsAsync(documents.Provider, head.ResourceId, head.Security with
            {
                Grants = head.Security.Grants.SetItem("tests:editor", DocumentAccess.Read | DocumentAccess.Write)
            });
            string writerId = await JoinNativeAsync(writer, head);
            string editorId = await JoinNativeAsync(editor, head);
            var writerTicket = await DiscoverAsync(writer, head);
            var editorTicket = await DiscoverAsync(editor, head);

            // Each host consumes the discovery ticket that the other host issued.
            members =
            [
                await JoinAsync(secondOcs, writerTicket, writerId, expectedCount: 1),
                await JoinAsync(firstOcs, editorTicket, editorId, expectedCount: 2),
            ];
            Assert.Equal(members[0].SessionId, members[1].SessionId);
            Assert.NotEqual(members[0].ParticipantId, members[1].ParticipantId);

            var snapshot = await SendAsync(firstOcs, members[0], "GET_REVISION", "{}");
            baseline = Revision(snapshot.Control);
            var peerSnapshot = await SendAsync(secondOcs, members[1], "GET_REVISION", Poll(baseline));
            Assert.True(JsonElement.DeepEquals(baseline, Revision(peerSnapshot.Control)));

            var editParts = proposals.Select(proposal => proposal.RevisionPart).ToArray();
            await StageAsync(secondOcs, members[0], editParts[0]);
            await StageAsync(firstOcs, members[1], editParts[1]);
            updates = editParts.Select(part => Update(baseline, part)).ToArray();
            race.Arm();
            var replies = await Task.WhenAll(
                SendAsync(firstOcs, members[0], "UPDATE", updates[0]),
                SendAsync(secondOcs, members[1], "UPDATE", updates[1]));
            winner = Assert.Single(Enumerable.Range(0, replies.Length), i => ChangeAccepted(replies[i].Control));
            int loser = 1 - winner;
            accepted = AssertNextRevision(baseline, replies[winner].Control);
            Assert.True(JsonElement.DeepEquals(accepted, Revision(replies[loser].Control)));
            Assert.False(replies[winner].Control.GetProperty("UpdateSkippedDueToReplay").GetBoolean());
            Assert.Equal(1, race.WritesAccepted);
            Assert.Equal(1, race.WritesRejected);

            var services = second.Services;
            var pending = await RoomStateAsync(services, head);
            Assert.True(pending.Pending);
            Assert.Equal(head.ContentVersion, pending.ContentVersion);
            Assert.Equal(race.BaseCursor!.Value.Version + 1, pending.Cursor.Version);
            committedCursor = pending.Cursor;
            Assert.Equal(workbook, await editor.GetByteArrayAsync(head.Path));
        }

        await using var restarted = await StartHostAsync(keys, roomNamespace);
        await using var restartedPeer = await StartHostAsync(keys, roomNamespace);
        using var recovery = OcsClient(restarted);
        using var peer = OcsClient(restartedPeer);
        using var download = ActorClient(restartedPeer, "editor");
        var pendingRoom = await RoomStateAsync(restarted.Services, head);
        Assert.Equal(committedCursor, pendingRoom.Cursor);
        Assert.True(pendingRoom.Pending);

        var overlay = await SendAsync(peer, members[1 - winner], "GET_REVISION", Poll(baseline));
        AssertOverlay(overlay, accepted, proposals[winner].RevisionPart);
        Assert.True(JsonElement.DeepEquals(baseline, SavedRevision(overlay.Control)));
        var replay = await SendAsync(recovery, members[winner], "UPDATE", updates[winner]);
        Assert.True(ChangeAccepted(replay.Control));
        Assert.True(replay.Control.GetProperty("UpdateSkippedDueToReplay").GetBoolean());
        Assert.True(JsonElement.DeepEquals(accepted, Revision(replay.Control)));
        Assert.Equal(pendingRoom, await RoomStateAsync(restarted.Services, head));

        var revisionIndex = Part.Stored("alt/xl/revisionEx/revIndex.xml", "R+ClBX0XGQx9gfKo6ok7dw==",
            """<revHdrs xmlns="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" minRev="1" maxRev="1" savedRev="1"/>""");
        var workbookPart = Part.Stored("main/xl/workbook.xml", "BISK8J2ZDc4ptjfmJz290w==",
            """<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xr:revisionPtr xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" revIDLastSave="1"/><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>""");
        Part[] checkpointParts = [proposals[winner].WorksheetPart, revisionIndex, workbookPart];
        var checkpoint = await SendAsync(recovery, members[winner], "UPDATE", Update(accepted, checkpointParts), checkpointParts);
        Assert.True(ChangeAccepted(checkpoint.Control));
        var saved = AssertNextRevision(accepted, checkpoint.Control);
        var checkpointState = Assert.Single(checkpoint.Control.GetProperty("LastKnownHostState").EnumerateArray());
        Assert.True(JsonElement.DeepEquals(saved, checkpointState.GetProperty("OCSRevisionId")));

        var peerCheckpoint = await SendAsync(peer, members[1 - winner], "GET_REVISION", Poll(accepted));
        AssertOverlay(peerCheckpoint, saved, checkpointParts);
        Assert.True(JsonElement.DeepEquals(saved, SavedRevision(peerCheckpoint.Control)));
        var published = await RoomStateAsync(restartedPeer.Services, head);
        Assert.False(published.Pending);
        var provider = restartedPeer.Services.GetRequiredService<StorageProvider>();
        var document = await provider.Documents.ReadControlAsync(head.ResourceId);
        Assert.NotNull(document);
        Assert.Equal(head.ContentVersion + 1, document.Head.ContentVersion);
        Assert.Equal(document.Head.ContentVersion, published.ContentVersion);
        var cell = Assert.Single(ExcelWorkbook.ReadRange(await download.GetByteArrayAsync(head.Path), 1, "B2"));
        Assert.Equal(ExcelCellValue.Number(proposals[winner].Value), cell.Value);
    }

    private async Task<WebApplication> StartHostAsync(DirectoryInfo keys, string roomNamespace, CompetingWrites? race = null,
        PausePoll? pause = null)
    {
        var builder = WebApplication.CreateBuilder();
        builder.WebHost.UseTestServer();
        builder.Logging.ClearProviders();
        TestActor.Register(builder.Services);
        builder.Services.AddDataProtection().PersistKeysToFileSystem(keys).SetApplicationName(roomNamespace);
        var limits = new StorageLimits();

        // Each host creates its own data source, storage provider, and service singletons.
        // Resolve the data source through the container so the host disposes its own pool.
        var dataSource = NpgsqlDataSource.Create(backend.PostgresConnection);
        builder.Services.AddSingleton(_ => dataSource);
        var content = new PostgreSqlContentStore(dataSource, limits.MaxObjectBytes);
        var repository = pause is null ? new PostgreSqlStateStore(dataSource, limits, content) :
            new PostgreSqlStateStore(new DbContextOptionsBuilder<CellBridgeDbContext>()
                .UseNpgsql(dataSource).AddInterceptors(pause).Options, limits, content);
        builder.Services.AddCellBridge(new StorageProvider(repository, content, limits), multipleInstances: true, configure: options =>
        {
            options.PublicOrigin = Origin;
            options.OfficeRealTimeRedisConnectionString = backend.RedisConnection;
            options.OfficeRealTimeRedisNamespace = roomNamespace;
        });
        if (race is not null)
            builder.Services.AddSingleton<ICollaborationRepository>(new SynchronizedRepository(repository, race));

        var app = builder.Build();
        try
        {
            _ = app.Services.GetRequiredService<NpgsqlDataSource>();
            app.UseAuthentication();
            app.UseAuthorization();
            app.MapCellBridge();
            await app.StartAsync();
            return app;
        }
        catch
        {
            await app.DisposeAsync();
            throw;
        }
    }

    private static async Task<CollaborationState> RoomStateAsync(IServiceProvider services, DocumentHead head)
    {
        var repository = services.GetRequiredService<ICollaborationRepository>();
        var room = await repository.ReadCollaborationAsync(head.ResourceId, after: null);
        return Assert.IsType<CollaborationState>(room.State);
    }

    private static HttpClient OcsClient(WebApplication host)
    {
        var client = host.GetTestServer().CreateClient();
        client.BaseAddress = new(Origin);
        client.Timeout = TimeSpan.FromSeconds(30);
        return client;
    }

    private static HttpClient ActorClient(WebApplication host, string actor)
    {
        var client = TestActor.CreateClient(host.GetTestServer(), actor);
        client.BaseAddress = new(Origin);
        return client;
    }

    private static async Task<string> JoinNativeAsync(HttpClient client, DocumentHead head)
    {
        string id = Guid.NewGuid().ToString("B");
        await SoapAsync(client, head, new FssHttpSubRequest
        {
            Type = SubRequestType.Coauth,
            SubRequestDataAttributes =
            {
                ["CoauthRequestType"] = "JoinCoauthoring",
                ["ClientID"] = id,
                ["SchemaLockID"] = CellBridgeDocumentSession.ExcelSchemaLockId,
                ["Timeout"] = "3600",
            },
        });
        return id;
    }

    private static async Task<Ticket> DiscoverAsync(HttpClient client, DocumentHead head)
    {
        var reply = await SoapAsync(client, head, new FssHttpSubRequest
        {
            Type = SubRequestType.Properties,
            SubRequestDataAttributes = { ["Properties"] = "PropertyGet" },
            SubRequestDataXml = new XElement("SubRequestData", new XElement("PropertyIds",
                new[] { EndpointProperty, SourceProperty, TokenProperty }
                    .Select(id => new XElement("PropertyId", new XAttribute("id", id))))).ToString(),
        });
        var properties = XElement.Parse(reply.SubResponseDataXml!).Elements().ToDictionary(
            element => (string)element.Attribute("id")!, element => (string)element.Attribute("value")!);
        return new(new Uri(properties[EndpointProperty]), properties[SourceProperty], properties[TokenProperty]);
    }

    private static async Task<FssHttpSubResponse> SoapAsync(HttpClient client, DocumentHead head, FssHttpSubRequest operation)
    {
        operation.SubRequestToken = 1;
        var request = new CellStorageRequest
        {
            CorrelationId = Guid.NewGuid(),
            Requests = [new()
            {
                Url = Origin + head.Path, RequestToken = 1,
                ResourceId = head.ResourceId.ToString("N"), UseResourceId = true,
                SubRequests = [operation],
            }],
        };
        using var content = new StringContent(CellStorageRequestSerializer.Serialize(request, null), Encoding.UTF8, "text/xml");
        using var response = await client.PostAsync("/_vti_bin/cellstorage.svc", content);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var soap = CellStorageResponseParser.Parse(await response.Content.ReadAsStringAsync());
        var reply = Assert.Single(Assert.Single(soap.Responses).SubResponses);
        Assert.Equal("Success", reply.ErrorCode);
        return reply;
    }

    private static async Task<Member> JoinAsync(HttpClient client, Ticket ticket, string id, int expectedCount)
    {
        var reply = await SendAsync(client, new Member(ticket, id), "JOIN_SESSION", """{"SupportedFormats":["revStream"]}""");
        Assert.Equal(expectedCount, reply.Control.GetProperty("ConnectedClientCount").GetInt32());
        return new(ticket, id, reply.SessionId, reply.ParticipantId, reply.SessionToken);
    }

    private static async Task StageAsync(HttpClient client, Member member, Part part)
    {
        var reply = await SendAsync(client, member, "PUT_BLOBS", JsonSerializer.Serialize(new { Blobs = new[] { part.BlobReference } }), part);
        Assert.True(reply.Control.GetProperty("BlobTtl").GetInt32() > 0);
    }

    private static string Poll(JsonElement revision) => JsonSerializer.Serialize(new { BaseRevisionId = new[] { revision } });

    private static string Update(JsonElement revision, params Part[] parts) => JsonSerializer.Serialize(new
    {
        RequestId = Guid.NewGuid().ToString("N"),
        BaseRevisionId = new[] { revision },
        UpdateDictionaryFormat = 1,
        UpdateDictionary = new
        {
            Items = parts.Select(part => new
            {
                part.Key,
                Value = new[] { new { part.BlobReference, BlobSize = part.Payload.Length, part.Attributes } },
            }),
        },
    });

    private static bool ChangeAccepted(JsonElement control) => control.GetProperty("ChangeAccepted").GetBoolean();
    private static JsonElement Revision(JsonElement control) => control.GetProperty("NewRevisionId");
    private static JsonElement SavedRevision(JsonElement control) =>
        control.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId");

    private static JsonElement AssertNextRevision(JsonElement previous, JsonElement control)
    {
        var next = Revision(control);
        Assert.Equal(previous.GetProperty("OCSSessionId").GetString(), next.GetProperty("OCSSessionId").GetString());
        Assert.Equal(previous.GetProperty("SequenceNumber").GetInt64() + 1, next.GetProperty("SequenceNumber").GetInt64());
        return next;
    }

    private static void AssertOverlay(Reply overlay, JsonElement expected, params Part[] parts)
    {
        Assert.True(JsonElement.DeepEquals(expected, Revision(overlay.Control)));
        Assert.Equal(1, overlay.Control.GetProperty("RevisionContentFormat").GetInt32());
        var items = overlay.Control.GetProperty("RevisionContent").GetProperty("Items");
        Assert.Equal(parts.Length, items.GetArrayLength());
        Assert.Equal(parts.Length, overlay.Blobs.Count);
        foreach (var part in parts)
        {
            var item = Assert.Single(items.EnumerateArray(), entry => entry.GetProperty("Key").GetString() == part.Key);
            var value = Assert.Single(item.GetProperty("Value").EnumerateArray());
            Assert.Equal(part.BlobReference, value.GetProperty("BlobReference").GetString());
            Assert.True(overlay.Blobs.TryGetValue(part.BlobReference, out var payload));
            Assert.Equal(part.Payload, payload);
        }
    }

    private static HttpRequestMessage Request(Member member, string operation, string control, params Part[] parts)
    {
        using var bytes = new MemoryStream();
        WriteFrame(bytes, JsonFrame, [], Encoding.UTF8.GetBytes(control));
        foreach (var part in parts)
            WriteFrame(bytes, BlobFrame, Encoding.UTF8.GetBytes($$"""{"BlobId":"{{part.BlobReference}}"}"""), part.Payload);
        WriteFrame(bytes, TerminatorFrame, [], []);
        var request = new HttpRequestMessage(HttpMethod.Post, member.Ticket.Endpoint) { Content = new ByteArrayContent(bytes.ToArray()) };
        request.Content.Headers.ContentType = new(MediaType);
        request.Headers.Add("MOCSI-Override", operation);
        request.Headers.Add("MOCSI-ClientID", member.ClientId);
        request.Headers.Add("MOCSI-WopiSrc", member.Ticket.Source);
        request.Headers.Add("MOCSI-AccessToken", member.Ticket.AccessToken);
        if (member.SessionId is not null)
        {
            request.Headers.Add(SessionHeader, member.SessionId);
            request.Headers.Add(ParticipantHeader, member.ParticipantId);
            request.Headers.Add(SessionTokenHeader, member.SessionToken);
        }

        return request;
    }

    private static async Task<Reply> SendAsync(HttpClient client, Member member, string operation, string control, params Part[] parts)
    {
        using var request = Request(member, operation, control, parts);
        using var response = await client.SendAsync(request);
        string? Header(string name) => response.Headers.TryGetValues(name, out var values) ? Assert.Single(values) : null;
        Assert.True(response.StatusCode == HttpStatusCode.OK,
            $"OCS {operation} returned {(int)response.StatusCode} ({Header("MOCSI-BadRequestFailureReason")}).");
        Assert.Equal(MediaType, response.Content.Headers.ContentType?.MediaType);
        var body = await response.Content.ReadAsByteArrayAsync();
        return ReadReply(body, Header(SessionHeader), Header(ParticipantHeader), Header(SessionTokenHeader));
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

    private static Reply ReadReply(byte[] body, string? session, string? participant, string? token)
    {
        int offset = 0;
        var controlFrame = ReadFrame();
        Assert.Equal(JsonFrame, controlFrame.Type);
        using var control = JsonDocument.Parse(controlFrame.Payload);
        var blobs = new Dictionary<string, byte[]>();
        var frame = ReadFrame();
        while (frame.Type == BlobFrame)
        {
            using var name = JsonDocument.Parse(frame.Name);
            blobs.Add(name.RootElement.GetProperty("BlobId").GetString()!, frame.Payload.ToArray());
            frame = ReadFrame();
        }
        Assert.Equal(TerminatorFrame, frame.Type);
        Assert.Equal(body.Length, offset);
        return new(control.RootElement.Clone(), blobs, session, participant, token);

        (uint Type, ReadOnlyMemory<byte> Name, ReadOnlyMemory<byte> Payload) ReadFrame()
        {
            var header = body.AsSpan(offset, FrameHeaderLength);
            var type = BinaryPrimitives.ReadUInt32BigEndian(header);
            int nameLength = checked((int)BinaryPrimitives.ReadUInt32BigEndian(header[4..]));
            int payloadLength = checked((int)BinaryPrimitives.ReadUInt64BigEndian(header[8..]));
            offset += FrameHeaderLength;
            var name = body.AsMemory(offset, nameLength);
            var payload = body.AsMemory(offset + nameLength, payloadLength);
            offset += nameLength + payloadLength;
            return (type, name, payload);
        }
    }

    private sealed record Ticket(Uri Endpoint, string Source, string AccessToken);
    private sealed record Member(Ticket Ticket, string ClientId, string? SessionId = null, string? ParticipantId = null,
        string? SessionToken = null);
    private sealed record Reply(JsonElement Control, Dictionary<string, byte[]> Blobs, string? SessionId,
        string? ParticipantId, string? SessionToken);

    private sealed record Proposal(int Value, string RevisionBlobId, string WorkbookBlobId)
    {
        // Fixed wire IDs are the SpookyHash V2 checksums of the stored UTF-8 members below.
        public Part RevisionPart => Part.Stored("alt/xl/revisionEx/revStream1.xml", RevisionBlobId,
            $$"""<revStream xmlns="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"><xrr rev="1" uid="{11111111-1111-1111-1111-111111111111}" sh="{00000000-0000-0000-0000-000000000000}" genVer="47" genBld="16.0.0.0" author="Example" time="2026-01-02T03:04:05"><c r="B2"><c><v>{{Value}}</v></c></c></xrr></revStream>""");

        public Part WorksheetPart => Part.Stored("main/xl/worksheets/sheet1.xml", WorkbookBlobId,
            $"""<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="2"><c r="B2"><v>{Value}</v></c></row></sheetData></worksheet>""");
    }

    private sealed record Part(string Key, string BlobReference, string Attributes, byte[] Payload)
    {
        public static Part Stored(string key, string reference, string xml)
        {
            var payload = Encoding.UTF8.GetBytes(xml);
            Span<byte> attributes = stackalloc byte[16];
            BinaryPrimitives.WriteUInt16LittleEndian(attributes, 1);
            BinaryPrimitives.WriteUInt16LittleEndian(attributes[2..], 0);
            BinaryPrimitives.WriteUInt32LittleEndian(attributes[4..], Crc32.HashToUInt32(payload));
            BinaryPrimitives.WriteUInt32LittleEndian(attributes[8..], (uint)payload.Length);
            BinaryPrimitives.WriteUInt32LittleEndian(attributes[12..], (uint)payload.Length);
            return new(key, reference, Convert.ToBase64String(attributes), payload);
        }
    }

    // Pause after PostgreSQL selected the grant and cursor, before the host
    // can choose a local view. The next poll uses a different connection.
    private sealed class PausePoll : DbCommandInterceptor
    {
        public readonly TaskCompletionSource Selected = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public readonly TaskCompletionSource Release = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private int armed;
        public void Arm() => Volatile.Write(ref armed, 1);

        public override async ValueTask<DbDataReader> ReaderExecutedAsync(DbCommand command,
            CommandExecutedEventData eventData, DbDataReader result, CancellationToken cancellationToken = default)
        {
            if (command.CommandText.Contains("repository_heads", StringComparison.Ordinal) &&
                command.CommandText.Contains("repository_collaboration", StringComparison.Ordinal) &&
                Interlocked.Exchange(ref armed, 0) != 0)
            {
                Selected.SetResult();
                try { await Release.Task.WaitAsync(cancellationToken); }
                catch { await result.DisposeAsync(); throw; }
            }
            return result;
        }
    }

    private sealed class CompetingWrites
    {
        private readonly TaskCompletionSource<CollaborationCursor?> first = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource both = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private int remaining;
        private int accepted;
        private int rejected;

        public CollaborationCursor? BaseCursor => first.Task.GetAwaiter().GetResult();
        public int WritesAccepted => accepted;
        public int WritesRejected => rejected;
        public void Arm() => Volatile.Write(ref remaining, 2);

        public async ValueTask<bool> ApplyAsync(ICollaborationRepository inner, Guid resourceId, long stateVersion,
            CollaborationChange change, CancellationToken ct)
        {
            // Hold both writes until both hosts have prepared a change from the same cursor.
            int slot = Interlocked.Decrement(ref remaining);
            if (slot < 0) return await inner.TryApplyCollaborationAsync(resourceId, stateVersion, change, ct);
            if (slot == 1) first.SetResult(change.Expected);
            else
            {
                Assert.Equal(await first.Task.WaitAsync(ct), change.Expected);
                both.SetResult();
            }
            await both.Task.WaitAsync(TimeSpan.FromSeconds(15), ct);
            bool result = await inner.TryApplyCollaborationAsync(resourceId, stateVersion, change, ct);
            if (result) Interlocked.Increment(ref accepted);
            else Interlocked.Increment(ref rejected);
            return result;
        }
    }

    private sealed class SynchronizedRepository(ICollaborationRepository inner, CompetingWrites race) : ICollaborationRepository
    {
        public ValueTask<PendingCollaborationRead?> ReadPendingCollaborationAsync(Guid resourceId, CancellationToken ct) =>
            inner.ReadPendingCollaborationAsync(resourceId, ct);

        public ValueTask<CollaborationRead> ReadCollaborationAsync(Guid resourceId, CollaborationCursor? after, CancellationToken ct) =>
            inner.ReadCollaborationAsync(resourceId, after, ct);

        public ValueTask<bool> TryApplyCollaborationAsync(Guid resourceId, long expectedStateVersion, CollaborationChange change,
            CancellationToken ct) => race.ApplyAsync(inner, resourceId, expectedStateVersion, change, ct);

        public ValueTask<int> ExpireCollaborationAsync(DateTime utcNow, int limit, CancellationToken ct) =>
            inner.ExpireCollaborationAsync(utcNow, limit, ct);
    }
}
