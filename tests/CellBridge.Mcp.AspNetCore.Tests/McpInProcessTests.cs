using System.Net;
using System.Text;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;

namespace CellBridge.Mcp.AspNetCore.Tests;

public sealed class McpInProcessTests
{
    [Theory]
    [InlineData(CellStorageRequest.Soap11Namespace, false)]
    [InlineData(CellStorageRequest.Soap12Namespace, false)]
    [InlineData(CellStorageRequest.Soap11Namespace, true)]
    [InlineData(CellStorageRequest.Soap12Namespace, true)]
    public async Task QueryNormalizesBinarySizeAndValidatesXmlWithAndWithoutCapture(string soap, bool capture)
    {
        var path = Path.Combine(Path.GetTempPath(), "cellbridge-mcp-" + Guid.NewGuid().ToString("N"));
        try
        {
            await using var host = await McpTestHost.StartAsync(configureProtocol: options =>
                options.CaptureDirectory = capture ? path : null);
            var document = await host.CreateWorkbookAsync();
            var request = Query(soap);
            var file = request.Requests.Single();
            file.ResourceId = document.ResourceId.ToString();
            var data = file.SubRequests.Single();
            var result = await host.InProcess.ExecuteAsync(request, McpTestHost.Owner, host.Origin.AbsoluteUri);
            var response = Assert.Single(Assert.Single(result.Response.Responses).SubResponses);
            Assert.Equal("Success", response.ErrorCode);
            Assert.NotEmpty(response.SubResponseDataBase64!);
            Assert.Equal("1", data.SubRequestDataAttributes["BinaryDataSize"]);
            Assert.Null(data.SubRequestDataXml);

            file.RequestAttributes["Build"] = "invalid\0value";
            var invalid = await Assert.ThrowsAsync<HttpRequestException>(() =>
                host.InProcess.ExecuteAsync(request, McpTestHost.Owner, host.Origin.AbsoluteUri));
            Assert.Equal(HttpStatusCode.BadRequest, invalid.StatusCode);
            if (capture)
            {
                var body = await File.ReadAllBytesAsync(Assert.Single(Directory.GetFiles(path, "*.request.bin")));
                var type = await File.ReadAllTextAsync(Assert.Single(Directory.GetFiles(path, "*.request.content-type.txt")));
                var parts = MtomMessageParser.ParseViews(body, type);
                Assert.Equal(data.SubRequestDataBinary, parts[1].Content);
                var decoded = CellStorageRequestParser.Parse(Encoding.UTF8.GetString(parts[0].Content));
                Assert.Equal(soap, decoded.SoapNamespace);
                Assert.Equal(data.SubRequestDataBinary!.Length.ToString(),
                    decoded.Requests.Single().SubRequests.Single().SubRequestDataAttributes["BinaryDataSize"]);
                Assert.Single(Directory.GetFiles(path, "*.response.bin"));
                Assert.Single(Directory.GetFiles(path, "*.summary.json"));
            }
            else Assert.False(Directory.Exists(path));
        }
        finally
        {
            if (Directory.Exists(path)) Directory.Delete(path, true);
        }
    }

    [Theory]
    [InlineData(0, 0, 0, null)]
    [InlineData(1, 0, 0, HttpStatusCode.RequestEntityTooLarge)]
    [InlineData(0, 1, 0, HttpStatusCode.BadRequest)]
    [InlineData(0, 0, 1, HttpStatusCode.BadRequest)]
    public async Task ExactMtomLimitsApplyWithoutCapture(int body, int parts, int header, HttpStatusCode? rejection)
    {
        var request = Query(CellStorageRequest.Soap12Namespace);
        var message = request.PrepareMtomMessage();
        await using var host = await McpTestHost.StartAsync(configureProtocol: options =>
        {
            options.MaxRequestBytes = message.ContentLength - body;
            options.MaxMtomParts = message.PartCount - parts;
            options.MaxMtomHeaderBytes = message.MaxPartHeaderBytes - header;
        });
        var document = await host.CreateWorkbookAsync();
        request.Requests.Single().ResourceId = document.ResourceId.ToString();
        var run = host.InProcess.ExecuteAsync(request, McpTestHost.Owner, host.Origin.AbsoluteUri);
        if (rejection is null)
            Assert.Equal("Success", Assert.Single(Assert.Single((await run).Response.Responses).SubResponses).ErrorCode);
        else
            Assert.Equal(rejection, (await Assert.ThrowsAsync<HttpRequestException>(() => run)).StatusCode);
    }

    private static CellStorageRequest Query(string soap) => new()
    {
        SoapNamespace = soap,
        MinorVersion = 2,
        Requests =
        {
            new()
            {
                Url = "https://example.test/plan.xlsx",
                RequestToken = 1,
                UseResourceId = true,
                ResourceId = Guid.Empty.ToString(),
                RequestAttributes = { ["Build"] = "A & B\t\n\"€" },
                SubRequests =
                {
                    new()
                    {
                        Type = SubRequestType.Cell,
                        SubRequestToken = 1,
                        SubRequestDataAttributes = { ["BinaryDataSize"] = "1" },
                        SubRequestDataBinary = new FsshttpbCellRequest
                        {
                            SubRequests = { new(RequestTypes.QueryAccess) { RequestId = 7 } },
                        }.ToByteArray(),
                    },
                },
            },
        },
    };
}
