using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;
using Xunit.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed class SubRequestDataExecutionTests(ITestOutputHelper output)
{
    private const string Origin = "http://localhost";
    private const string FilePath = "/shared/data.docx";
    private static readonly XNamespace Xop = CellStorageRequestParser.XopIncludeNs;

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task WirePutChangesPublishesTheFile(bool mtom)
    {
        var workload = new IncrementalOfficeWorkload(64);
        await using var host = await Host.StartAsync(workload.CreateContent());
        var query = new FsshttpbCellRequest { SubRequests = { new(RequestTypes.QueryChanges) { RequestId = 1,
            Data = new QueryChangesSubRequestData { IncludeStorageManifest = true, IncludeCellChanges = true } } } };
        var server = await host.Service.ExecuteAsync(host.Head.ResourceId, DocumentPartitionKind.FileContents, query,
            new Dictionary<string, string>(), TestActor.Value);
        var graph = PartitionGraphSnapshot.Create(server.Response.DataElementPackage!.DataElements,
            Assert.IsType<QueryChangesSubResponseData>(Assert.Single(server.Response.SubResponses).Data).StorageIndexExtendedGuid);
        var save = workload.CreateSave(graph, revision: 1);
        var bytes = save.Request.ToByteArray();
        var request = new CellStorageRequest { CorrelationId = Guid.NewGuid(), MinorVersion = 2,
            Requests = { File(new FssHttpSubRequest { Type = SubRequestType.Cell, SubRequestToken = 1, SubRequestDataBinary = bytes }) } };

        CellStorageResponse response;
        if (mtom)
        {
            var message = request.ToMtomMessage();
            response = await host.SendAsync(new ByteArrayContent(message.Body), message.ContentType, request);
        }
        else
        {
            // A comment and CDATA split the inline text without changing its base64 value.
            var base64 = Convert.ToBase64String(bytes);
            var soap = request.ToSoapEnvelope().Replace(base64, $"  {base64[..16]}\n<!--split--><![CDATA[{base64[16..]}]]>  ",
                StringComparison.Ordinal);
            response = await host.SendAsync(new StringContent(soap, Encoding.UTF8), request.SoapContentType, request);
        }

        var sub = Assert.Single(Assert.Single(response.Responses).SubResponses);
        Assert.Equal("Success", sub.ErrorCode);
        Assert.False(Assert.Single(sub.BinaryResponse!.SubResponses).Status);
        var published = (await host.Provider.Documents.FindAsync(new DocumentIdentity.Resource(host.Head.ResourceId)))!;
        Assert.Equal(host.Head.LatestRevisionNumber + 1, published.LatestRevisionNumber);
        Assert.Equal(save.Content, await TestStorage.ReadPackageAsync(host.Provider, published.Package));
    }

    [Fact]
    public async Task WireMtomPreservesInlineFallbackAndRejectsBadSizesAndMissingAttachments()
    {
        await using var host = await Host.StartAsync(MinimalDocx.Create());
        var query = new FsshttpbCellRequest { SubRequests = { new(RequestTypes.QueryAccess) { RequestId = 1 } } };
        byte[] binary = query.ToByteArray();
        string text = Convert.ToBase64String(binary);
        string present = "cid:" + MtomResponseMessage.ContentId(1);
        var envelope = Envelope(
            Cell(1, binary.Length, Include(present)),
            Cell(2, binary.Length, Include(present), text),
            Cell(3, binary.Length, Include("cid:missing"), text),
            Cell(4, binary.Length, Include("cid:missing")),
            Cell(5, binary.Length + 1, Include(present), text),
            Cell(6, binary.Length, "invalid base64!"),
            Cell(7, long.MaxValue, text),
            Cell(8, binary.Length, new XElement("Include", new XAttribute("href", present))));
        var mtom = MtomResponseMessage.Create(envelope, CellStorageRequest.Soap11Namespace, [new byte[binary.Length]]);
        var response = await host.SendAsync(new ByteArrayContent(mtom.ToArray()), mtom.ContentType);

        var subs = Assert.Single(response.Responses).SubResponses;
        Assert.Equal(["CellRequestFail", "Success", "Success", "CellRequestFail", "InvalidArgument",
            "CellRequestFail", "CellRequestFail", "CellRequestFail"], subs.Select(sub => sub.ErrorCode));
        foreach (int i in new[] { 0, 3, 5, 6, 7 })
        {
            var failure = FsshttpbResponse.FromBytes(subs[i].SubResponseDataBase64!);
            Assert.Equal((ulong)CellErrorCode.RequestStreamSchemaError, failure.Error!.ErrorCode);
        }
    }

    [Fact]
    public async Task WirePropertiesAndMetadataPreserveNamespacesAndValidateChildren()
    {
        await using var host = await Host.StartAsync(MinimalDocx.Create());
        XNamespace foreign = "urn:properties";
        var result = await host.SendAsync(new StringContent(Envelope(
            new XElement("SubRequest", new XAttribute("Type", "GetDocMetaInfo"), new XAttribute("SubRequestToken", 1)),
            Sub("Properties", 2, new XAttribute("Properties", "PropertyEnumerate")),
            Sub("Properties", 3, new XAttribute("Properties", "PropertyGet"),
                new XElement(foreign + "PropertyIds",
                    PropertyId("vti_filesize"), PropertyId("unknown"), PropertyId("vti_author"), PropertyId("vti_filesize"))),
            Sub("Properties", 4, new XAttribute("Properties", "PropertyGet"),
                new XElement("PropertyIds"), new XElement(foreign + "PropertyIds")),
            Sub("Properties", 5, new XAttribute("Properties", "PropertyGet"),
                new XElement("PropertyIds", new XElement("Unknown", new XAttribute("id", "vti_filesize")))),
            Sub("Properties", 6, new XAttribute("Properties", "PropertyGet"),
                new XElement("PropertyIds", new XElement("PropertyId", new XAttribute(foreign + "id", "vti_filesize")))),
            Sub("Properties", 7, new XAttribute("Properties", "PropertyGet"),
                new XElement("PropertyIds", Enumerable.Repeat(PropertyId("vti_author"), 257))),
            Sub("FileOperation", 8, new XAttribute("FileOperation", "Rename"), new XAttribute("NewFileName", "new & name.docx"))),
            Encoding.UTF8), "text/xml");

        var subs = Assert.Single(result.Responses).SubResponses;
        Assert.Equal(["Success", "Success", "Success", "InvalidArgument", "InvalidArgument", "InvalidArgument",
            "InvalidArgument", "Success"], subs.Select(sub => sub.ErrorCode));
        var metadata = XElement.Parse(subs[0].SubResponseDataXml!).Elements()
            .ToDictionary(e => (string)e.Attribute("Key")!, e => (string)e.Attribute("Value")!);
        var enumeratedIds = XElement.Parse(subs[1].SubResponseDataXml!).Elements().Select(e => (string)e.Attribute("id")!);
        Assert.Equal(metadata.Keys, enumeratedIds.Where(metadata.ContainsKey));
        string[] requested = ["vti_filesize", "vti_author", "vti_filesize"];
        var returned = XElement.Parse(subs[2].SubResponseDataXml!).Elements().ToArray();
        Assert.Equal(requested, returned.Select(e => (string)e.Attribute("id")!));
        Assert.Equal(requested.Select(key => metadata[key]), returned.Select(e => (string)e.Attribute("value")!));
        var renamed = await host.Provider.Documents.FindAsync(new DocumentIdentity.Resource(host.Head.ResourceId));
        Assert.Equal("/shared/new & name.docx", renamed!.Path);

        XElement PropertyId(string id) => new(foreign + "PropertyId", new XAttribute("id", id));
    }

    [Fact]
    public async Task WireEditorMetadataPreservesEmptyTextAndRejectsOversizeValues()
    {
        await using var host = await Host.StartAsync(MinimalDocx.Create());
        var clientId = Guid.NewGuid();
        var response = await host.SendAsync(new StringContent(Envelope(
            Sub("EditorsTable", 1, new XAttribute("EditorsTableRequestType", "JoinEditingSession"),
                new XAttribute("ClientID", clientId), new XAttribute("Timeout", 60), new XAttribute("AsEditor", false)),
            Update(2, "Encoded", new XCData(" V2luMzI= ")),
            Update(3, "Empty", string.Empty),
            Update(4, "Oversize", Convert.ToBase64String(new byte[1025]))), Encoding.UTF8), "text/xml");

        Assert.Equal(["Success", "Success", "Success", "InvalidArgument"],
            Assert.Single(response.Responses).SubResponses.Select(sub => sub.ErrorCode));
        var current = await host.Provider.Documents.ReadControlAsync(host.Head.ResourceId);
        var metadata = Assert.Single(current!.Editors).Metadata;
        Assert.Equal("Win32"u8.ToArray(), metadata["Encoded"].ToArray());
        Assert.Empty(metadata["Empty"]);
        Assert.False(metadata.ContainsKey("Oversize"));

        XElement Update(int token, string key, object value) =>
            Sub("EditorsTable", token, new XAttribute("EditorsTableRequestType", "UpdateEditorMetadata"),
                new XAttribute("ClientID", clientId), new XAttribute("Key", key), value);
    }

    [Fact]
    public async Task ProcessorStillAcceptsCallerSuppliedXmlAndRejectsMalformedReplacement()
    {
        var service = new CellBridgeDocumentService(TestStorage.Memory());
        await service.CreateAsync(FilePath, MinimalDocx.Create(), TestActor.Value);
        var processor = new CellBridgeRequestProcessor(service);
        var query = new FsshttpbCellRequest { SubRequests = { new(RequestTypes.QueryAccess) { RequestId = 1 } } };
        byte[] binary = query.ToByteArray();
        var cell = new FssHttpSubRequest { Type = SubRequestType.Cell, SubRequestToken = 1,
            SubRequestDataAttributes = { ["BinaryDataSize"] = binary.Length.ToString() },
            SubRequestDataXml = $"<!--leading--><SubRequestData>{Convert.ToBase64String(binary)}</SubRequestData><!--trailing-->" };
        var properties = new FssHttpSubRequest { Type = SubRequestType.Properties, SubRequestToken = 2,
            SubRequestDataAttributes = { ["Properties"] = "PropertyGet" },
            SubRequestDataXml = """<SubRequestData><PropertyIds><PropertyId id="vti_filesize"/></PropertyIds></SubRequestData>""" };
        var request = new CellStorageRequest { Requests = { File(cell, properties) } };

        var response = await processor.ExecuteAsync(request, Origin, TestActor.Value);
        Assert.All(Assert.Single(response.Response.Responses).SubResponses, sub => Assert.Equal("Success", sub.ErrorCode));

        cell.SubRequestDataXml = properties.SubRequestDataXml = "<SubRequestData>";
        response = await processor.ExecuteAsync(request, Origin, TestActor.Value);
        Assert.Equal(["CellRequestFail", "InvalidArgument"],
            Assert.Single(response.Response.Responses).SubResponses.Select(sub => sub.ErrorCode));
    }

    [Fact]
    public void ExecutionParseAvoidsAllocatingACopyOfInlineXml()
    {
        var text = new string('A', 2 * 1024 * 1024);
        string soap = Envelope(Cell(1, text.Length / 4 * 3, text), Cell(2, 1, Include("cid:test")));
        _ = CellStorageRequestParser.Parse(soap);
        _ = CellStorageRequestParser.ParseForExecution(soap);

        long baseline = GC.GetAllocatedBytesForCurrentThread();
        var publicRequest = CellStorageRequestParser.Parse(soap);
        long publicBytes = GC.GetAllocatedBytesForCurrentThread() - baseline;
        baseline = GC.GetAllocatedBytesForCurrentThread();
        var execution = CellStorageRequestParser.ParseForExecution(soap);
        long executionBytes = GC.GetAllocatedBytesForCurrentThread() - baseline;

        output.WriteLine($"Allocated bytes for 2 MiB of inline base64. Public parser {publicBytes:N0}. Execution parser {executionBytes:N0}.");
        Assert.True(publicBytes - executionBytes >= text.Length * sizeof(char));
        Assert.All(Assert.Single(publicRequest.Requests).SubRequests, sub => Assert.NotNull(sub.SubRequestDataXml));
        var subs = Assert.Single(execution.Requests).SubRequests;
        Assert.All(subs, sub => Assert.Null(sub.SubRequestDataXml));
        Assert.Equal(text, subs[0].ReadSubRequestDataText());
        Assert.Null(subs[1].ReadSubRequestDataText());
        Assert.Equal("cid:test", subs[1].SubRequestDataAttributes["IncludeHref"]);
    }

    private static FssHttpRequest File(params FssHttpSubRequest[] subs) =>
        new() { RequestToken = 1, Url = Origin + FilePath, SubRequests = [.. subs] };

    private static XElement Cell(int token, long size, params object[] data) =>
        Sub("Cell", token, new XAttribute("BinaryDataSize", size), data);

    private static XElement Include(string href) => new(Xop + "Include", new XAttribute("href", href));

    private static XElement Sub(string type, int token, params object[] data) =>
        new("SubRequest", new XAttribute("SubRequestToken", token), new XAttribute("Type", type), new XElement("SubRequestData", data));

    private static string Envelope(params XElement[] subs)
    {
        XNamespace soap = CellStorageRequest.Soap11Namespace;
        XNamespace protocol = CellStorageRequest.Namespace;
        return new XElement(soap + "Envelope", new XElement(soap + "Body",
            new XElement(protocol + "RequestVersion", new XAttribute("Version", 2), new XAttribute("MinorVersion", 2)),
            new XElement(protocol + "RequestCollection", new XAttribute("CorrelationId", Guid.NewGuid()),
                new XElement(protocol + "Request", new XAttribute("RequestToken", 1), new XAttribute("Url", Origin + FilePath), subs))))
            .ToString(SaveOptions.DisableFormatting);
    }

    private sealed class Host(WebApplication app, HttpClient client, StorageProvider provider, DocumentHead head)
        : IAsyncDisposable
    {
        public StorageProvider Provider => provider;
        public DocumentHead Head => head;
        public CellBridgeDocumentService Service => app.Services.GetRequiredService<CellBridgeDocumentService>();

        public static async Task<Host> StartAsync(byte[] content)
        {
            var provider = TestStorage.Memory();
            var builder = WebApplication.CreateBuilder();
            builder.WebHost.UseTestServer();
            TestActor.Register(builder.Services);
            builder.Services.AddCellBridge(provider, requireDurability: false);
            var app = builder.Build();
            app.UseAuthentication();
            app.UseAuthorization();
            app.MapCellBridge();
            var service = app.Services.GetRequiredService<CellBridgeDocumentService>();
            var head = (await service.CreateAsync(FilePath, content, TestActor.Value))!;
            await app.StartAsync();
            return new(app, TestActor.CreateClient(app.GetTestServer(), "writer"), provider, head);
        }

        public async Task<CellStorageResponse> SendAsync(HttpContent content, string contentType, CellStorageRequest? request = null)
        {
            using (content)
            {
                content.Headers.ContentType = MediaTypeHeaderValue.Parse(contentType);
                using var response = await client.PostAsync("/_vti_bin/cellstorage.svc", content);
                Assert.Equal(HttpStatusCode.OK, response.StatusCode);
                return CellStorageResponseParser.Parse(await response.Content.ReadAsByteArrayAsync(),
                    response.Content.Headers.ContentType!.ToString(), request);
            }
        }

        public async ValueTask DisposeAsync()
        {
            client.Dispose();
            await app.DisposeAsync();
        }
    }
}
