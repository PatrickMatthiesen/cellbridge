using System.Net;
using System.Text;
using System.Xml.Linq;
using CellBridge.Client.Word;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;

namespace CellBridge.Client.Tests;

public sealed class HttpTransportTests
{
    private static readonly Uri Origin = new("https://client.test/");

    [Fact]
    public async Task PasswordLoginUsesTheApplicationMount()
    {
        var paths = new List<string>();
        using var http = new HttpClient(new Respond(request =>
        {
            var path = request.RequestUri!.AbsolutePath;
            paths.Add(path);
            var response = path switch
            {
                "/demo/auth/login" when request.Method == HttpMethod.Get => new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = new StringContent("""<input name="__RequestVerificationToken" value="token">"""),
                },
                "/demo/auth/login" => new HttpResponseMessage(HttpStatusCode.Found),
                "/demo/auth/complete" => new HttpResponseMessage(HttpStatusCode.OK),
                _ => new HttpResponseMessage(HttpStatusCode.NotFound),
            };
            if (response.StatusCode == HttpStatusCode.Found)
                response.Headers.Location = new Uri("/demo/auth/complete", UriKind.Relative);
            response.RequestMessage = request;
            return response;
        }));

        await WebDemoLogin.SignInAsync(http, Origin, "reader", "test", applicationPathBase: "/demo");

        Assert.Equal(["/demo/auth/login", "/demo/auth/login", "/demo/auth/complete"], paths);
    }

    [Theory]
    [InlineData("http://localhost:5000")]
    [InlineData("http://127.0.0.1")]
    [InlineData("http://[::1]:8080/")]
    public void DevelopmentLoopbackOriginsAreAccepted(string value)
    {
        var origin = new Uri(value);
        using var native = new NativeDocumentClient(origin);
        using var review = new NativeWordReviewClient(origin);
        using var http = new HttpClient();
        _ = new HttpCellBridgeTransport(http, origin);
    }

    [Theory]
    [InlineData("http://client.test/")]
    [InlineData("http://localhost.example/")]
    [InlineData("http://127.0.0.1@client.test/")]
    [InlineData("http://localhost/../")]
    [InlineData("https://client.test/site/")]
    [InlineData("https://client.test/?account=reader")]
    public async Task UnsafeAuthenticationOriginsFailBeforeAnyRequest(string value)
    {
        var origin = new Uri(value);
        using var http = new HttpClient(new Respond(_ => throw new InvalidOperationException("Unexpected HTTP request.")));
        Assert.Throws<ArgumentException>(() => new NativeDocumentClient(origin));
        Assert.Throws<ArgumentException>(() => new NativeWordReviewClient(origin));
        Assert.Throws<ArgumentException>(() => new HttpCellBridgeTransport(http, origin));
        Assert.Throws<ArgumentException>(() => HttpCellBridgeTransport.ForSharePoint(http, origin));
        await Assert.ThrowsAsync<ArgumentException>(() => WebDemoLogin.SignInAsync(http, origin, "reader", "password"));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task BearerProviderRunsPerRequestWithoutChangingClientDefaults(bool sharePoint)
    {
        int calls = 0;
        var tokens = new List<string?>();
        using var http = new HttpClient(new Respond(request =>
        {
            tokens.Add(request.Headers.Authorization?.ToString());
            return SoapResponse(Origin.AbsoluteUri);
        }));
        ValueTask<string> Token(CancellationToken ct)
        {
            Assert.True(ct.CanBeCanceled);
            return ValueTask.FromResult($"token-{++calls}");
        }
        var transport = sharePoint
            ? HttpCellBridgeTransport.ForSharePoint(http, Origin, bearerTokenProvider: Token)
            : new HttpCellBridgeTransport(http, Origin, bearerTokenProvider: Token);
        await transport.ExecuteAsync(WhoAmI());
        await transport.ExecuteAsync(WhoAmI());
        Assert.Equal(["Bearer token-1", "Bearer token-2"], tokens);
        Assert.Null(http.DefaultRequestHeaders.Authorization);
    }

    [Fact]
    public async Task FailedTokenProviderDoesNotExposeCredentialsOrSendTheRequest()
    {
        using var http = new HttpClient(new Respond(_ => throw new InvalidOperationException("Unexpected HTTP request.")));
        var transport = new HttpCellBridgeTransport(http, Origin,
            bearerTokenProvider: _ => throw new InvalidOperationException("sensitive-token"));
        var error = await Assert.ThrowsAsync<HttpRequestException>(() => transport.ExecuteAsync(WhoAmI()));
        Assert.Contains("token provider", error.Message);
        Assert.DoesNotContain("sensitive-token", error.ToString());
    }

    [Fact]
    public async Task DenialCannotEstablishOrTransferConditionalReviewCapability()
    {
        bool advertise = false, redirect = false;
        using var http = new HttpClient(new Respond(request =>
        {
            if (redirect)
                request.RequestUri = new Uri(Origin, "/other/_vti_bin/cellstorage.svc");
            var response = advertise ? SoapResponse(Origin.AbsoluteUri) : new HttpResponseMessage(HttpStatusCode.Forbidden);
            response.RequestMessage = request;
            response.Headers.Add("X-CellBridge-Review", "conditional-v1");
            return response;
        }));
        var transport = new HttpCellBridgeTransport(http, Origin);
        await Assert.ThrowsAsync<HttpRequestException>(() => transport.ExecuteAsync(WhoAmI()));
        Assert.False(transport.SupportsConditionalReview);
        Assert.False(transport.CanRetryConditionalReview);

        advertise = true;
        await transport.ExecuteAsync(WhoAmI());
        Assert.True(transport.SupportsConditionalReview);
        redirect = true;
        advertise = false;
        await Assert.ThrowsAsync<HttpRequestException>(() => transport.ExecuteAsync(WhoAmI()));
        Assert.False(transport.SupportsConditionalReview);
        Assert.False(transport.CanRetryConditionalReview);
    }

    [Fact]
    public async Task UntrustedHttpReasonPhraseIsOmittedFromDiagnostics()
    {
        using var http = new HttpClient(new Respond(_ => new(HttpStatusCode.Forbidden) { ReasonPhrase = "sensitive-detail" }));
        var error = await Assert.ThrowsAsync<HttpRequestException>(() =>
            new HttpCellBridgeTransport(http, Origin).ExecuteAsync(WhoAmI()));
        Assert.Equal(HttpStatusCode.Forbidden, error.StatusCode);
        Assert.Contains("permissions", error.Message);
        Assert.DoesNotContain("sensitive-detail", error.ToString());
    }

    [Fact]
    public async Task OversizedLoginPageDoesNotTriggerCredentialSubmission()
    {
        using var http = new HttpClient(new Respond(request =>
        {
            Assert.Equal(HttpMethod.Get, request.Method);
            return new(HttpStatusCode.OK) { Content = new StringContent(new string('x', 1024 * 1024 + 1)) };
        }));
        var error = await Assert.ThrowsAsync<HttpRequestException>(() => WebDemoLogin.SignInAsync(http, Origin, "reader", "password"));
        Assert.Equal(HttpRequestError.ConfigurationLimitExceeded, error.HttpRequestError);
    }

    [Fact]
    public async Task NonSuccessSoapFaultPreservesTheServerReason()
    {
        using var http = new HttpClient(new Respond(_ => new HttpResponseMessage(HttpStatusCode.InternalServerError)
        {
            Content = new StringContent("""
                <s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/">
                  <s:Body><s:Fault><faultcode>s:Server</faultcode><faultstring>Try again</faultstring></s:Fault></s:Body>
                </s:Envelope>
                """, Encoding.UTF8, "text/xml"),
        }));
        var execution = await new HttpCellBridgeTransport(http, Origin).ExecuteAsync(WhoAmI());

        var fault = Assert.IsType<CellStorageSoapFault>(execution.Response.Fault);
        Assert.Equal("s:Server", fault.Code);
        Assert.Equal("Try again", fault.Reason);
    }

    [Fact]
    public async Task TransportBoundsResponseBuffering()
    {
        using var http = new HttpClient(new Respond(_ => new HttpResponseMessage(HttpStatusCode.OK)
        {
            Content = new StringContent(new string('x', 129), Encoding.UTF8, "text/xml"),
        }));
        var transport = new HttpCellBridgeTransport(http, Origin, maxResponseBytes: 128);

        await Assert.ThrowsAsync<HttpRequestException>(() => transport.ExecuteAsync(WhoAmI()));
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(1)]
    public async Task OfficeResponseMustMatchItsDeclaredSize(int difference)
    {
        using var http = new HttpClient(new Respond(_ =>
        {
            var response = SoapResponse(Origin.AbsoluteUri);
            response.Content.Headers.ContentLength += difference;
            return response;
        }));
        var transport = new HttpCellBridgeTransport(http, Origin);
        var error = await Assert.ThrowsAsync<HttpRequestException>(() => transport.ExecuteAsync(WhoAmI()));
        Assert.Contains("declared length", error.Message);
    }

    [Fact]
    public async Task OfficeResponsesWithoutContentLengthRemainBounded()
    {
        using var http = new HttpClient(new Respond(_ =>
        {
            var response = SoapResponse(Origin.AbsoluteUri);
            response.Content.Headers.ContentLength = null;
            return response;
        }));
        var transport = new HttpCellBridgeTransport(http, Origin, maxResponseBytes: 32);
        await Assert.ThrowsAsync<HttpRequestException>(() => transport.ExecuteAsync(WhoAmI()));
        await new HttpCellBridgeTransport(http, Origin).ExecuteAsync(WhoAmI());
    }

    [Fact]
    public async Task RealTimeTicketStaysOnTheConfiguredOrigin()
    {
        using var http = new HttpClient(new Respond(_ => throw new InvalidOperationException("Unexpected RTC request.")));
        var transport = new HttpCellBridgeTransport(http, Origin);
        var target = new RealTimeConnectionTarget(new Uri("https://other.test/_cellbridge/rtc/"), "ticket", null,
            Guid.NewGuid().ToString("B"));

        Assert.Null(await transport.TryConnectRealTimeAsync(target));
    }

    [Theory]
    [InlineData(null, "/shared/document.xlsx/_vti_bin/cellstorage.svc", "")]
    [InlineData("/custom/_vti_bin/cellstorage.svc/CellStorageService",
        "/custom/_vti_bin/cellstorage.svc/CellStorageService", "/CellStorageService")]
    public async Task SharePointSendsRootOnlyMtomAndUsesCanonicalWebUrl(string? initialPath,
        string expectedInitialPath, string expectedSuffix)
    {
        var paths = new List<string>();
        var canonicalDocument = new Uri(Origin, "sites/Team%20A/documents/document.xlsx");
        using var http = new HttpClient(new Respond(async (request, ct) =>
        {
            paths.Add(request.RequestUri!.AbsolutePath);
            var parts = await ReadSoap11MtomAsync(request, ct);
            var envelope = Assert.Single(parts);
            var parsed = CellStorageRequestParser.Parse(Encoding.UTF8.GetString(envelope.ContentMemory.Span));
            Assert.Equal(CellStorageRequest.Soap11Namespace, parsed.SoapNamespace);
            Assert.Equal(SubRequestType.WhoAmI, Assert.Single(Assert.Single(parsed.Requests).SubRequests).Type);
            return SoapResponse("https://client.test/sites/Team A/", canonicalDocument.AbsoluteUri, urlIsEncoded: true);
        }));
        var transport = HttpCellBridgeTransport.ForSharePoint(http, Origin,
            initialPath is null ? null : new Uri(Origin, initialPath));
        var control = WhoAmI();
        control.SoapNamespace = CellStorageRequest.Soap12Namespace;

        await transport.ExecuteAsync(control);
        control.Requests[0].Url = canonicalDocument.AbsoluteUri;
        await transport.ExecuteAsync(control);

        Assert.Equal(CellStorageRequest.Soap12Namespace, control.SoapNamespace);
        Assert.Equal([expectedInitialPath, "/sites/Team%20A/_vti_bin/cellstorage.svc" + expectedSuffix], paths);
    }

    [Fact]
    public async Task OneDriveDefaultsToCellStorageServiceSuffixAndToleratesOmittedWebUrl()
    {
        var oneDriveOrigin = new Uri("https://d.docs.live.net/");
        var docUrl = "https://d.docs.live.net/0123456789abcdef/Documents/example.docx";
        var paths = new List<string>();
        using var http = new HttpClient(new Respond(request =>
        {
            paths.Add(request.RequestUri!.AbsolutePath);
            return SoapResponse(string.Empty, docUrl, urlIsEncoded: true);
        }));

        var defaultTransport = HttpCellBridgeTransport.ForSharePoint(http, oneDriveOrigin);
        var request = WhoAmI(docUrl);
        await defaultTransport.ExecuteAsync(request);
        await defaultTransport.ExecuteAsync(request);

        var overrideEndpoint = new Uri(oneDriveOrigin, "/custom/_vti_bin/cellstorage.svc");
        var overrideTransport = HttpCellBridgeTransport.ForSharePoint(http, oneDriveOrigin, overrideEndpoint);
        await overrideTransport.ExecuteAsync(request);

        Assert.Equal(
        [
            "/0123456789abcdef/Documents/example.docx/_vti_bin/cellstorage.svc/CellStorageService",
            "/0123456789abcdef/Documents/example.docx/_vti_bin/cellstorage.svc/CellStorageService",
            "/custom/_vti_bin/cellstorage.svc",
        ], paths);
    }

    [Fact]
    public async Task SharePointEncodesUnencodedWebUrlAndCanonicalUrlWithHashAndPercent()
    {
        var paths = new List<string>();
        var encodedDocument = new Uri(Origin, "/sites/Team%20%231%2050%25/Docs/Q%231%2050%25.docx");
        using var http = new HttpClient(new Respond(request =>
        {
            paths.Add(request.RequestUri!.AbsolutePath);
            return SoapResponse("https://client.test/sites/Team #1 50%/",
                "https://client.test/sites/Team #1 50%/Docs/Q#1 50%.docx",
                webUrlIsEncoded: false, urlIsEncoded: false);
        }));
        var transport = HttpCellBridgeTransport.ForSharePoint(http, Origin);
        var request = WhoAmI();

        await transport.ExecuteAsync(request);
        request.Requests[0].Url = encodedDocument.AbsoluteUri;
        await transport.ExecuteAsync(request);

        Assert.Equal(
        [
            "/shared/document.xlsx/_vti_bin/cellstorage.svc",
            "/sites/Team%20%231%2050%25/_vti_bin/cellstorage.svc",
        ], paths);
    }

    [Fact]
    public async Task SharePointUsesXopOnlyForPutChangesPayloads()
    {
        var query = new FsshttpbCellRequest
        {
            SubRequests = { new(RequestTypes.QueryChanges) { Data = new QueryChangesSubRequestData() } },
        }.ToByteArray();
        var upload = new FsshttpbCellRequest
        {
            SubRequests =
            {
                new(RequestTypes.QueryAccess),
                new(RequestTypes.PutChanges) { RequestId = 1, Data = new PutChangesSubRequestData() },
            },
        }.ToByteArray();
        var request = WhoAmI();
        request.Requests[0].SubRequests.AddRange([
            new() { Type = SubRequestType.Cell, SubRequestToken = 2,
                SubRequestDataXml = $"<SubRequestData>{Convert.ToBase64String(query)}</SubRequestData>",
                SubRequestDataAttributes = { ["CoauthVersioning"] = "true" } },
            new() { Type = SubRequestType.Cell, SubRequestToken = 3, SubRequestDataBinary = upload },
        ]);
        using var http = new HttpClient(new Respond(async (message, ct) =>
        {
            var parts = await ReadSoap11MtomAsync(message, ct);
            Assert.Equal(2, parts.Count);
            Assert.Equal(upload, parts[1].Content);
            var parsed = CellStorageRequestParser.Parse(Encoding.UTF8.GetString(parts[0].ContentMemory.Span));
            var subRequests = Assert.Single(parsed.Requests).SubRequests;
            Assert.Equal(query, Convert.FromBase64String(XElement.Parse(subRequests[1].SubRequestDataXml!).Value));
            Assert.Equal("cid:" + parts[1].ContentId, subRequests[2].SubRequestDataAttributes["IncludeHref"]);
            return SoapResponse(Origin.AbsoluteUri);
        }));

        await HttpCellBridgeTransport.ForSharePoint(http, Origin).ExecuteAsync(request);
    }

    [Theory]
    [InlineData("https://other.test/site")]
    [InlineData("http://client.test/site")]
    [InlineData("https://client.test:444/site")]
    [InlineData("https://account@client.test/site")]
    [InlineData("https://client.test/site?redirect=1")]
    [InlineData("https://client.test/site#fragment")]
    [InlineData("/site")]
    public async Task SharePointRejectsUnsafeUrls(string url)
    {
        var paths = new List<string>();
        using var http = new HttpClient(new Respond(request =>
        {
            paths.Add(request.RequestUri!.AbsolutePath);
            return SoapResponse(paths.Count == 1 ? url : Origin.AbsoluteUri, webUrlIsEncoded: true);
        }));

        Assert.Throws<ArgumentException>(() =>
            HttpCellBridgeTransport.ForSharePoint(http, Origin, new Uri(url, UriKind.RelativeOrAbsolute)));
        var transport = HttpCellBridgeTransport.ForSharePoint(http, Origin);
        var unsafeDocument = WhoAmI();
        unsafeDocument.Requests[0].Url = url;
        await Assert.ThrowsAsync<InvalidDataException>(() => transport.ExecuteAsync(unsafeDocument));
        Assert.Empty(paths);

        await Assert.ThrowsAsync<InvalidDataException>(() => transport.ExecuteAsync(WhoAmI()));
        await transport.ExecuteAsync(WhoAmI());
        Assert.Equal(2, paths.Count);
        Assert.All(paths, path => Assert.Equal("/shared/document.xlsx/_vti_bin/cellstorage.svc", path));
    }

    [Fact]
    public async Task SharePointRejectsRedirects()
    {
        using var http = new HttpClient(new Respond(_ => new HttpResponseMessage(HttpStatusCode.TemporaryRedirect)
        {
            Headers = { Location = new Uri("https://other.test/_vti_bin/cellstorage.svc") },
        }));
        var transport = HttpCellBridgeTransport.ForSharePoint(http, Origin);

        var error = await Assert.ThrowsAsync<HttpRequestException>(() => transport.ExecuteAsync(WhoAmI()));

        Assert.Equal(HttpStatusCode.TemporaryRedirect, error.StatusCode);
    }

    [Fact]
    public async Task CellBridgeKeepsTheFixedEndpointAndExistingEncoding()
    {
        var mediaTypes = new List<string?>();
        using var http = new HttpClient(new Respond(request =>
        {
            Assert.Equal("/demo/_vti_bin/cellstorage.svc", request.RequestUri!.AbsolutePath);
            mediaTypes.Add(request.Content!.Headers.ContentType?.MediaType);
            return SoapResponse("https://other.test/site");
        }));
        var request = WhoAmI();
        var transport = new HttpCellBridgeTransport(http, Origin, "/demo");

        await transport.ExecuteAsync(request);
        request.Requests[0].SubRequests.Add(new()
        {
            Type = SubRequestType.Cell, SubRequestToken = 2, SubRequestDataBinary = [1, 2, 3],
        });
        await transport.ExecuteAsync(request);

        Assert.Equal(["text/xml", "multipart/related"], mediaTypes);
    }

    private static async Task<IReadOnlyList<MtomPart>> ReadSoap11MtomAsync(HttpRequestMessage request, CancellationToken ct)
    {
        Assert.Equal(HttpMethod.Post, request.Method);
        Assert.Equal($"\"{CellStorageRequest.ExecuteAction}\"", Assert.Single(request.Headers.GetValues("SOAPAction")));
        var contentType = request.Content!.Headers.ContentType!;
        Assert.Equal("multipart/related", contentType.MediaType);
        Assert.Equal("\"text/xml\"", contentType.Parameters.Single(parameter => parameter.Name == "start-info").Value);
        return MtomMessageParser.ParseViews(await request.Content.ReadAsByteArrayAsync(ct), contentType.ToString());
    }

    private static HttpResponseMessage SoapResponse(string webUrl, string? documentUrl = null,
        bool webUrlIsEncoded = false, bool urlIsEncoded = false)
    {
        var response = new CellStorageResponse { WebUrl = webUrl, WebUrlIsEncoded = webUrlIsEncoded };
        if (documentUrl is not null)
            response.Responses.Add(new() { Url = documentUrl, UrlIsEncoded = urlIsEncoded, RequestToken = 1 });
        return new(HttpStatusCode.OK) { Content = new StringContent(response.ToSoapEnvelope(), Encoding.UTF8, "text/xml") };
    }

    private static CellStorageRequest WhoAmI(string? documentUrl = null) => new()
    {
        CorrelationId = Guid.NewGuid(),
        Requests =
        [
            new FssHttpRequest
            {
                Url = documentUrl ?? new Uri(Origin, "/shared/document.xlsx").AbsoluteUri,
                RequestToken = 1,
                SubRequests = [new() { Type = SubRequestType.WhoAmI, SubRequestToken = 1 }],
            },
        ],
    };

    private sealed class Respond(Func<HttpRequestMessage, CancellationToken, Task<HttpResponseMessage>> response)
        : HttpMessageHandler
    {
        public Respond(Func<HttpRequestMessage, HttpResponseMessage> response)
            : this((request, _) => Task.FromResult(response(request))) { }

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) =>
            response(request, cancellationToken);
    }
}
