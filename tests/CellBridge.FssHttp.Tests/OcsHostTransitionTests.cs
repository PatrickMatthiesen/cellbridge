using System.Globalization;
using System.Net;
using System.Net.Http.Headers;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.TestFixtures;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    [Theory]
    [InlineData(true, false, WorkbookPath, 14, true)]
    [InlineData(false, false, WorkbookPath, 14, false)]
    [InlineData(true, true, "/shared/document.docx", 14, true)]
    [InlineData(true, false, "/shared/document.docx", 14, false)]
    [InlineData(false, true, "/shared/document.docx", 14, false)]
    [InlineData(true, false, WorkbookPath, 12, false)]
    public async Task Returning_to_the_host_requires_an_enabled_file_profile_and_protocol_14(
        bool enabled, bool wordEnabled, string path, ushort version, bool supported)
    {
        await using var fixture = await Fixture.StartAsync(enabled, documentPath: path,
            configure: options => options.EnableWordCollaboration = wordEnabled,
            originalWorkbook: path == WorkbookPath ? MinimalXlsx.Create() : MinimalDocx.Create());
        using var owner = fixture.Client("writer");
        var parts = await ReadHostTransitionAsync(owner, path, version);
        Assert.Equal(3, parts.Count);
        var file = FsshttpbResponse.FromBytes(parts[1].ContentMemory);
        var query = Assert.Single(file.SubResponses);
        var clock = Assert.Single(FsshttpbResponse.FromBytes(parts[2].ContentMemory).SubResponses);
        Assert.Equal(RequestTypes.QueryChanges, query.RequestType);
        Assert.Equal(RequestTypes.GetCollabVectorClock, clock.RequestType);
        if (supported)
        {
            Assert.False(query.Status);
            Assert.NotEmpty(file.DataElementPackage!.DataElements);
            Assert.False(clock.Status);
            Assert.IsType<GetCollabVectorClockResponseData>(clock.Data);
        }
        else
        {
            Assert.True(query.Status);
            Assert.True(clock.Status);
            Assert.Empty(file.DataElementPackage?.DataElements ?? []);
        }
    }

    [Fact]
    public async Task Host_transition_with_current_knowledge_returns_the_same_file_index()
    {
        const string path = WordPath;
        await using var fixture = await StartWordAsync();
        using var owner = fixture.Client("writer");
        var firstParts = await ReadHostTransitionAsync(owner, path, 14);
        var first = FsshttpbResponse.FromBytes(firstParts[1].ContentMemory);
        var initial = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(first.SubResponses).Data);
        Assert.False(initial.StorageIndexExtendedGuid.IsNull);
        var index = Assert.Single(first.DataElementPackage!.DataElements,
            element => element.DataElementExtendedGuid.Equals(initial.StorageIndexExtendedGuid));
        Assert.False(index.SerialNumber.IsNull);
        var knowledge = ClientKnowledge.Deserialize(new(initial.KnowledgeBytes!));
        Assert.False(knowledge.RequiresFullResponse);
        Assert.True(knowledge.Contains(index.SerialNumber));

        var parts = await ReadHostTransitionAsync(owner, path, 14, knowledge);
        Assert.Equal(3, parts.Count);
        var cached = FsshttpbResponse.FromBytes(parts[1].ContentMemory);
        var query = Assert.Single(cached.SubResponses);
        Assert.False(query.Status);
        var known = Assert.IsType<QueryChangesSubResponseData>(query.Data);
        Assert.False(known.PartialResult);
        Assert.Equal(initial.StorageIndexExtendedGuid, known.StorageIndexExtendedGuid);
        Assert.Equal(initial.KnowledgeBytes, known.KnowledgeBytes);
        var knownIndex = Assert.Single(cached.DataElementPackage!.DataElements);
        Assert.Equal(DataElementType.StorageIndexDataElementData, knownIndex.DataElementType);
        Assert.Equal(index.DataElementExtendedGuid, knownIndex.DataElementExtendedGuid);
        Assert.Equal(index.SerialNumber, knownIndex.SerialNumber);
        Assert.Equal(index.Data, knownIndex.Data);
        var clock = Assert.Single(FsshttpbResponse.FromBytes(parts[2].ContentMemory).SubResponses);
        Assert.False(clock.Status);
        Assert.IsType<GetCollabVectorClockResponseData>(clock.Data);
    }

    [Fact]
    public async Task Host_transition_requires_read_access_for_both_queries()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var client = fixture.Client("editor");
        var parts = await ReadHostTransitionAsync(client, WorkbookPath, 14);
        Assert.Equal(3, parts.Count);
        foreach (var part in parts.Skip(1))
        {
            var binary = FsshttpbResponse.FromBytes(part.ContentMemory);
            var operation = Assert.Single(binary.SubResponses);
            Assert.True(operation.Status);
            Assert.Equal(CellBridgeAuthorization.AccessDeniedHResult, operation.Error!.ErrorCode);
            Assert.Empty(binary.DataElementPackage?.DataElements ?? []);
        }
    }

    private static async Task<IReadOnlyList<MtomPart>> ReadHostTransitionAsync(HttpClient client, string path, ushort version,
        ClientKnowledge? knowledge = null)
    {
        var request = new CellStorageRequest
        {
            Requests = [new()
            {
                Url = Origin + path, RequestToken = 1,
                SubRequests =
                [
                    Cell(1, RequestTypes.QueryChanges, new QueryChangesSubRequestData
                    {
                        IncludeStorageManifest = true, IncludeCellChanges = true,
                        CollaborationSessionId = Guid.NewGuid(), Version = new(null, null, [0, 0, 0]),
                        Knowledge = knowledge,
                    }),
                    Cell(2, RequestTypes.GetCollabVectorClock, new GetCollabVectorClockRequestData()),
                ],
            }],
        };
        var (type, body) = request.ToMtomMessage();
        using var content = new ByteArrayContent(body);
        content.Headers.ContentType = MediaTypeHeaderValue.Parse(type);
        using var response = await client.PostAsync("/_vti_bin/cellstorage.svc", content);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        return MtomMessageParser.ParseViews(await response.Content.ReadAsByteArrayAsync(),
            response.Content.Headers.ContentType!.ToString());

        FssHttpSubRequest Cell(ulong token, RequestTypes type, ISubRequestData data)
        {
            var bytes = new FsshttpbCellRequest
            {
                ProtocolVersion = version,
                SubRequests = [new(type) { RequestId = 1, Data = data }],
                DataElementPackage = new(),
            }.ToByteArray();
            return new()
            {
                Type = SubRequestType.Cell,
                SubRequestToken = token,
                SubRequestDataBinary = bytes,
                SubRequestDataAttributes =
                {
                    ["BinaryDataSize"] = bytes.Length.ToString(CultureInfo.InvariantCulture),
                    ["GetFileProps"] = "true",
                },
            };
        }
    }
}
