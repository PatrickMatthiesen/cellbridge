using CellBridge.AspNetCore;
using CellBridge.Client.Excel;
using CellBridge.Client.PowerPoint;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using static CellBridge.Client.Tests.DocumentSessionScenarioTests;

namespace CellBridge.Client.Tests;

public sealed class PowerPointQueryDiagnosticTests
{
    private const string DocumentPath = "/shared/private-test-deck.pptx";
    private static readonly CellBridgeDocumentSessionOptions Reader = new()
    {
        EnableRealTime = false,
        AutomaticallyRenewParticipation = false,
    };

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task OpenReportsTheSecondFilePageWhetherTheTransportDecodesItOrNot(bool decodeInTransport)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: false, documentPath: DocumentPath);
        await host.CreateAsync(OfficeDocumentTemplates.CreatePowerPointPresentation());
        const int headerOffset = sizeof(ushort) * 2 + sizeof(ulong);
        int bufferLength = 0;
        var transport = new RewriteQueryResponse(host.Transport, Guid.Empty, (outer, binary, page) =>
        {
            if (page == 0)
            {
                var query = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(binary.SubResponses).Data);
                query.PartialResult = true;
                outer.SetBinaryResponse(binary);
                return;
            }

            var bytes = binary.ToByteArray();
            bytes[headerOffset] |= 3;
            bufferLength = bytes.Length;
            outer.SubResponseDataBase64 = bytes;
        }, decodeInTransport);

        var failure = await Assert.ThrowsAsync<CellBridgeQueryException>(() =>
            CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Reader));

        AssertContext(failure, "FSSHTTPB response parsing", "file", 1, bufferLength, headerOffset,
            "FsshttpbResponse.Deserialize");
        string expectedCaller = decodeInTransport ? "CellStorageResponseParser.ParseSubResponse" : "ReadCell";
        Assert.Contains(expectedCaller, failure.InnerException!.StackTrace);
        Assert.Equal(2, transport.PageCount);
    }

    [Fact]
    public async Task OpenReportsTheMetadataKnowledgeReaderInsteadOfTheContainingResponse()
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: false, documentPath: DocumentPath);
        await host.CreateAsync(OfficeDocumentTemplates.CreatePowerPointPresentation());
        byte[] knowledge = [0x03, 0xFE, 0xED];
        var transport = new RewriteQueryResponse(host.Transport, StoredDocument.MetadataPartitionId, (outer, binary, _) =>
        {
            var query = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(binary.SubResponses).Data);
            query.KnowledgeBytes = knowledge;
            outer.SetBinaryResponse(binary);
        });

        var failure = await Assert.ThrowsAsync<CellBridgeQueryException>(() =>
            CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Reader));

        AssertContext(failure, "client knowledge parsing", "metadata", 0, knowledge.Length, 0,
            "ClientKnowledge.Deserialize");
        Assert.Equal(1, transport.PageCount);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ListAfterSuccessfulOpenReportsSafeQueryContext(bool excel)
    {
        var path = excel ? "/shared/private-test-book.xlsx" : DocumentPath;
        await using var host = await ScenarioHost.StartAsync(overHttp: false, documentPath: path);
        await host.CreateAsync(excel ? OfficeDocumentTemplates.CreateExcelWorkbook()
            : OfficeDocumentTemplates.CreatePowerPointPresentation());
        var transport = new RewriteQueryResponse(host.Transport, StoredDocument.MetadataPartitionId, (outer, binary, page) =>
        {
            if (page == 0) return;
            var query = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(binary.SubResponses).Data);
            query.KnowledgeBytes = [0x03, 0xFE, 0xED];
            outer.SetBinaryResponse(binary);
        });
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Reader);

        string? message;
        if (excel)
        {
            var result = await new ExcelWorkbookSession(document).ExecuteAsync(new(ExcelDocumentOperation.ListSheets));
            Assert.Equal(ExcelDocumentStatus.RequestFailed, result.Status);
            message = result.Message;
        }
        else
        {
            var result = await new PowerPointPresentationSession(document).ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
            Assert.Equal(PowerPointDocumentStatus.RequestFailed, result.Status);
            message = result.Message;
        }

        Assert.Equal(2, transport.PageCount);
        Assert.Equal("QueryChanges failed in client knowledge parsing (metadata partition, page index 0). " +
            "Stream object header start reader buffer length 3, position 0.", message);
    }

    [Theory]
    [InlineData(DataElementType.StorageManifestDataElementData, "PartitionGraphSnapshot.ParseStorageManifest")]
    [InlineData(DataElementType.ObjectGroupDataElementData, "ObjectGroupDataElement.ParseObjects")]
    public async Task OpenReportsTheFailingReaderWhenResolvingTheCompletedFileGraph(DataElementType type, string parser)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: false, documentPath: DocumentPath);
        await host.CreateAsync(OfficeDocumentTemplates.CreatePowerPointPresentation());
        byte[] malformed = [0x03, 0xFE, 0xED, 0xBA, 0xBE];
        var transport = new RewriteQueryResponse(host.Transport, Guid.Empty, (outer, binary, _) =>
        {
            var element = binary.DataElementPackage!.DataElements.First(item => item.DataElementType == type);
            element.Data = malformed;
            outer.SetBinaryResponse(binary);
        });

        var failure = await Assert.ThrowsAsync<CellBridgeQueryException>(() =>
            CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Reader));

        AssertContext(failure, "partition graph resolution after the final response", "file", 0, malformed.Length, 0, parser);
        Assert.Equal(1, transport.PageCount);
    }

    private static void AssertContext(CellBridgeQueryException failure, string stage, string partition, int page,
        int bufferLength, int position, string parser)
    {
        Assert.Contains($"QueryChanges failed in {stage} ({partition} partition, page index {page}).", failure.Context);
        Assert.Contains($"reader buffer length {bufferLength}, position {position}.", failure.Context);
        Assert.Contains("Invalid stream object header start type 3", failure.Message);
        var cause = Assert.IsType<InvalidDataException>(failure.InnerException);
        Assert.Contains("Invalid stream object header start type 3", cause.Message);
        Assert.Contains(parser, cause.StackTrace);
        var detail = failure.ToString();
        Assert.DoesNotContain(DocumentPath, detail);
        Assert.DoesNotContain("scenario-owner", detail);
        Assert.DoesNotContain("FEED", detail);
    }

    private sealed class RewriteQueryResponse(ICellBridgeClientTransport inner, Guid targetPartition,
        Action<FssHttpSubResponse, FsshttpbResponse, int> rewrite, bool decodeInTransport = false) : ICellBridgeClientTransport
    {
        public int PageCount { get; private set; }

        public async Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request,
            CancellationToken cancellationToken = default)
        {
            var execution = await inner.ExecuteAsync(request, cancellationToken);
            var operation = Assert.Single(request.Requests).SubRequests.SingleOrDefault(sub => sub.Type == SubRequestType.Cell);
            if (operation is null || Guid.Parse(operation.SubRequestDataAttributes["PartitionID"]) != targetPartition)
                return execution;
            var binaryRequest = FsshttpbCellRequest.Deserialize(new BinaryReaderEx(operation.SubRequestDataBinary!));
            if (Assert.Single(binaryRequest.SubRequests).RequestType != RequestTypes.QueryChanges)
                return execution;

            var outer = Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
            var binary = outer.BinaryResponse ?? FsshttpbResponse.FromBytes(outer.SubResponseDataBase64!);
            rewrite(outer, binary, PageCount++);
            return decodeInTransport
                ? execution with { Response = CellStorageResponseParser.Parse(execution.Response.ToSoapEnvelope(), request) }
                : execution;
        }

        public Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
            CancellationToken cancellationToken = default) => inner.TryConnectRealTimeAsync(target, cancellationToken);
    }
}
