using System.Net;
using System.Text;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.TestFixtures;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;

namespace CellBridge.FssHttp.Tests;

public sealed class OfficeDocumentDiscoveryTests
{
    private static readonly XNamespace Dav = "DAV:";
    private const string AllProperties = "<D:propfind xmlns:D='DAV:'><D:allprop/></D:propfind>";

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task DownloadsAuthorizedStandaloneOneNoteFilesWithConsistentHeadRangesAndHistory(bool toc)
    {
        await using var fixture = await Fixture.Start(notebooks: true);
        var name = toc ? "Open Notebook.onetoc2" : "Team.one";
        var graph = toc ? OneNoteOnlineFactory.CreateTableOfContents(name) : OneNoteOnlineFactory.CreateSection(name);
        var path = "/shared/Notebook/" + Uri.EscapeDataString(name);
        var created = (await fixture.Service.CreateOneNoteFileAsync(path, graph, TestActor.Value))!;
        using var client = fixture.Client("writer");
        using var denied = fixture.Client("other");
        using var response = await client.GetAsync(path);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var bytes = await response.Content.ReadAsByteArrayAsync();
        Assert.Equal("attachment", response.Content.Headers.ContentDisposition?.DispositionType);
        Assert.Equal("application/octet-stream", response.Content.Headers.ContentType?.MediaType);
        Assert.NotEqual(created.Package.Length, bytes.Length);
        var original = OneNoteOnlineStore.Read(graph);
        var imported = OneNoteOnlineStore.Read(OneNoteStandaloneReader.Read(bytes, name), OneNoteOnlineReadProfile.OneDrive);
        Assert.Equal(original.Header.FileId, imported.Header.FileId);
        Assert.Equal(original.ContentRoot, imported.ContentRoot);
        using var head = await client.SendAsync(new(HttpMethod.Head, path));
        Assert.Equal(bytes.Length, head.Content.Headers.ContentLength);
        Assert.Equal(response.Headers.ETag, head.Headers.ETag);
        Assert.Empty(await head.Content.ReadAsByteArrayAsync());
        using var range = await client.SendAsync(new(HttpMethod.Get, path) { Headers = { Range = new(0, 1023) } });
        Assert.Equal(HttpStatusCode.PartialContent, range.StatusCode);
        Assert.Equal(bytes[..1024], await range.Content.ReadAsByteArrayAsync());
        Assert.Equal(bytes.Length, range.Content.Headers.ContentRange?.Length);
        using var cached = await client.SendAsync(new(HttpMethod.Get, path) { Headers = { IfNoneMatch = { response.Headers.ETag! } } });
        Assert.Equal(HttpStatusCode.NotModified, cached.StatusCode);
        var history = $"/_cellbridge/history/{created.ResourceId:D}/{created.LifecycleGeneration}/{created.LatestRevisionNumber}";
        Assert.Equal(bytes, await client.GetByteArrayAsync(history));
        using var inaccessible = await denied.GetAsync(path);
        Assert.True(inaccessible.StatusCode is HttpStatusCode.Forbidden or HttpStatusCode.NotFound);
        using var hidden = await denied.GetAsync(history);
        Assert.Equal(HttpStatusCode.NotFound, hidden.StatusCode);
        var copy = await fixture.Service.ImportOneNoteFileAsync("/shared/Imported/" + Uri.EscapeDataString(name),
            bytes, TestActor.Value);
        Assert.True(copy!.Package.IsOneNoteOnline);
        var reopened = await fixture.Service.ReadOneNoteFileAsync(new DocumentIdentity.Resource(copy.ResourceId),
            null, TestActor.Value);
        Assert.Equal(original.Header, reopened.Header);
    }

    [Theory]
    [InlineData(true, false, true)]
    [InlineData(false, true, true)]
    [InlineData(true, true, false)]
    [InlineData(false, false, false)]
    public async Task NotebookDiscoveryReturnsOnlyAuthorizedImmediateSections(bool mounted, bool rtc, bool trailingSlash)
    {
        await using var fixture = await Fixture.Start(rtc, mounted, notebooks: true);
        const string prefix = "/shared/Team notes/";
        var service = fixture.Service;
        var other = new CellBridgeActor(new("tests:other", "other", "Other"), CanCreate: true);
        await service.CreateAsync(prefix + "Open Notebook.onetoc2", OneNoteFixture.Create(".onetoc2"), TestActor.Value);
        await service.CreateAsync(prefix + "Minutes #1.one", OneNoteFixture.Create(".one"), TestActor.Value);
        await service.CreateAsync(prefix + "Private.one", OneNoteFixture.Create(".one"), other);
        await service.CreateAsync(prefix + "Nested/Inside.one", OneNoteFixture.Create(".one"), TestActor.Value);
        await service.CreateAsync(prefix + "Other.onetoc2", OneNoteFixture.Create(".onetoc2"), TestActor.Value);
        await service.CreateAsync(prefix + "Extra.txt", "else"u8.ToArray(), TestActor.Value);
        await service.CreateAsync("/shared/Team notes 2/Sibling.one", OneNoteFixture.Create(".one"), TestActor.Value);
        using var client = fixture.Client("writer");
        var target = trailingSlash ? prefix : prefix.TrimEnd('/');
        var path = (mounted ? "/mounted" : "") + target.ToLowerInvariant();
        using var head = await client.SendAsync(new(HttpMethod.Head, path));
        Assert.Equal(HttpStatusCode.OK, head.StatusCode);
        Assert.True(head.Headers.CacheControl?.NoStore);
        using var response = await fixture.PropFind(client, target.ToLowerInvariant(), AllProperties, "1");
        Assert.Equal(HttpStatusCode.MultiStatus, response.StatusCode);
        var xml = XDocument.Parse(await response.Content.ReadAsStringAsync());
        var address = "https://office.example" + (mounted ? "/mounted" : "") + "/shared/Team%20notes/";
        Assert.Equal(new[] { address, address + "Minutes%20%231.one", address + "Open%20Notebook.onetoc2" },
            xml.Descendants(Dav + "href").Select(element => element.Value));
        Assert.Single(xml.Descendants(Dav + "collection"));
        Assert.Equal("Team notes", xml.Descendants(Dav + "displayname").First().Value);
        using var shallow = await fixture.PropFind(client, target, AllProperties);
        Assert.Single(XDocument.Parse(await shallow.Content.ReadAsStringAsync()).Descendants(Dav + "href"));
        using var deep = await fixture.PropFind(client, target, AllProperties, "infinity");
        Assert.Equal(HttpStatusCode.BadRequest, deep.StatusCode);
        using var file = await fixture.PropFind(client, prefix + "Minutes%20%231.one", AllProperties);
        Assert.Equal(HttpStatusCode.MultiStatus, file.StatusCode);
        using var ordinary = await fixture.PropFind(client, fixture.Head.Path, AllProperties);
        Assert.Equal(rtc ? HttpStatusCode.MultiStatus : HttpStatusCode.MethodNotAllowed, ordinary.StatusCode);
        using var denied = fixture.Client("other");
        using var deniedHead = await denied.SendAsync(new(HttpMethod.Head, path));
        Assert.Equal(HttpStatusCode.NotFound, deniedHead.StatusCode);
        using var deniedMetadata = await fixture.PropFind(denied, target, AllProperties, "1");
        Assert.Equal(HttpStatusCode.NotFound, deniedMetadata.StatusCode);
    }

    [Fact]
    public async Task ExactFileTakesPrecedenceOverAnImplicitNotebookAndRejectsEnumeration()
    {
        await using var fixture = await Fixture.Start(notebooks: true);
        var path = fixture.Head.Path;
        await fixture.Service.CreateAsync(path + "/Open Notebook.onetoc2", OneNoteFixture.Create(".onetoc2"), TestActor.Value);
        using var client = fixture.Client("writer");
        using var head = await client.SendAsync(new(HttpMethod.Head, path));
        Assert.Equal(HttpStatusCode.OK, head.StatusCode);
        Assert.Equal(3, head.Content.Headers.ContentLength);
        using var file = await fixture.PropFind(client, path, AllProperties);
        Assert.Equal(HttpStatusCode.MultiStatus, file.StatusCode);
        Assert.Empty(XDocument.Parse(await file.Content.ReadAsStringAsync()).Descendants(Dav + "collection"));
        using var deep = await fixture.PropFind(client, path, AllProperties, "1");
        Assert.Equal(HttpStatusCode.BadRequest, deep.StatusCode);
        using var folder = await fixture.PropFind(client, path + "/", AllProperties);
        Assert.Single(XDocument.Parse(await folder.Content.ReadAsStringAsync()).Descendants(Dav + "collection"));
    }

    [Theory]
    [InlineData(false, true)]
    [InlineData(true, false)]
    public async Task NotebookFolderRequiresOptInAndIndex(bool notebooks, bool indexed)
    {
        await using var fixture = await Fixture.Start(rtc: false, notebooks: notebooks);
        const string prefix = "/shared/Notes/";
        await fixture.Service.CreateAsync(prefix + "Notes.one", OneNoteFixture.Create(".one"), TestActor.Value);
        if (indexed)
            await fixture.Service.CreateAsync(prefix + "Open Notebook.onetoc2", OneNoteFixture.Create(".onetoc2"), TestActor.Value);
        using var client = fixture.Client("writer");
        using var head = await client.SendAsync(new(HttpMethod.Head, prefix));
        Assert.Equal(HttpStatusCode.NotFound, head.StatusCode);
        using var response = await fixture.PropFind(client, prefix, AllProperties, "1");
        Assert.Equal(notebooks ? HttpStatusCode.NotFound : HttpStatusCode.MethodNotAllowed, response.StatusCode);
    }

    [Theory]
    [InlineData(false, true, false)]
    [InlineData(true, true, false)]
    [InlineData(false, false, true)]
    [InlineData(true, false, true)]
    [InlineData(false, true, true)]
    public async Task AllpropReturnsAuthorizedPersistedFileMetadataWithCanonicalHref(bool mounted, bool rtc, bool ocs)
    {
        await using var fixture = await Fixture.Start(rtc, mounted, ocs: ocs);
        var head = (await fixture.Service.CreateAsync("/shared/annual report.docx", [1, 2, 3, 4, 5], TestActor.Value))!;
        using var client = fixture.Client("writer");
        using var response = await fixture.PropFind(client, head.Path, "<D:propfind xmlns:D='DAV:'><D:allprop/></D:propfind>");

        Assert.Equal((HttpStatusCode)207, response.StatusCode);
        Assert.Equal("application/xml", response.Content.Headers.ContentType?.MediaType);
        Assert.Contains("private", response.Headers.CacheControl?.ToString());
        Assert.Contains("no-store", response.Headers.CacheControl?.ToString());
        var xml = XDocument.Parse(await response.Content.ReadAsStringAsync());
        var multistatus = Assert.IsType<XElement>(xml.Root);
        Assert.Equal(Dav + "multistatus", multistatus.Name);
        var resourceResponse = Assert.Single(multistatus.Elements(Dav + "response"));
        var href = Assert.Single(resourceResponse.Elements(Dav + "href")).Value;
        Assert.Equal("https://office.example" + (mounted ? "/mounted" : "") + "/shared/annual%20report.docx", href);

        var propstat = Assert.Single(resourceResponse.Elements(Dav + "propstat"));
        Assert.Equal("HTTP/1.1 200 OK", Assert.Single(propstat.Elements(Dav + "status")).Value);
        var properties = Assert.Single(propstat.Elements(Dav + "prop")).Elements().ToArray();
        Assert.Equal(new[] { "displayname", "getcontentlength", "getetag", "getlastmodified", "creationdate", "resourcetype", "ResourceId", "resourceId", "repl-uid", "resourcetag", "getcontenttype" },
            properties.Select(property => property.Name.LocalName));
        Assert.All(properties.Take(7), property => Assert.Equal(Dav, property.Name.Namespace));
        Assert.Equal("annual report.docx", properties[0].Value);
        Assert.Equal(head.Package.Length.ToString(), properties[1].Value);
        Assert.Equal(head.Etag, properties[2].Value);
        Assert.Equal(head.ModifiedUtc.ToUniversalTime().ToString("R"), properties[3].Value);
        Assert.Equal(head.CreatedUtc.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'",
            System.Globalization.CultureInfo.InvariantCulture), properties[4].Value);
        Assert.Empty(properties[5].Elements());
        Assert.Equal($"{{{head.ResourceId:D}}}", properties[6].Value);
        Assert.Equal(XName.Get("resourceId", "http://schemas.microsoft.com/clouddocuments"), properties[7].Name);
        Assert.Equal(properties[6].Value, properties[7].Value);
        Assert.Equal(XName.Get("repl-uid", "http://schemas.microsoft.com/repl/"), properties[8].Name);
        Assert.Equal($"rid:{{{head.ResourceId:D}}}", properties[8].Value);
        Assert.Equal($"rt:{head.ResourceId:D}@{head.ContentVersion:D11}", properties[9].Value);
        Assert.Equal("application/vnd.openxmlformats-officedocument.wordprocessingml.document", properties[10].Value);
    }

    [Fact]
    public async Task ExplicitPropertySelectionGroupsUnknownPropertiesInNotFoundPropstat()
    {
        await using var fixture = await Fixture.Start();
        using var client = fixture.Client("writer");
        using var response = await fixture.PropFind(client, fixture.Head.Path,
            "<D:propfind xmlns:D='DAV:' xmlns:X='urn:test'><D:prop><D:getetag/><X:unsupported/></D:prop></D:propfind>");

        Assert.Equal((HttpStatusCode)207, response.StatusCode);
        var xml = XDocument.Parse(await response.Content.ReadAsStringAsync());
        var propstats = xml.Descendants(Dav + "propstat").ToArray();
        Assert.Equal(2, propstats.Length);
        Assert.Equal("HTTP/1.1 200 OK", propstats[0].Element(Dav + "status")?.Value);
        Assert.Equal(Dav + "getetag", Assert.Single(propstats[0].Element(Dav + "prop")!.Elements()).Name);
        Assert.Equal("HTTP/1.1 404 Not Found", propstats[1].Element(Dav + "status")?.Value);
        Assert.Equal(XName.Get("unsupported", "urn:test"), Assert.Single(propstats[1].Element(Dav + "prop")!.Elements()).Name);
    }

    [Fact]
    public async Task AnonymousAndDeniedFileMetadataAreNotRevealed()
    {
        await using var fixture = await Fixture.Start();
        using var anonymous = new HttpClient(fixture.Server.CreateHandler()) { BaseAddress = fixture.Server.BaseAddress };
        using (var response = await fixture.PropFind(anonymous, fixture.Head.Path, "<D:propfind xmlns:D='DAV:'><D:allprop/></D:propfind>"))
            Assert.Equal(HttpStatusCode.Unauthorized, response.StatusCode);
        using var denied = fixture.Client("other");
        using (var response = await fixture.PropFind(denied, fixture.Head.Path, "<D:propfind xmlns:D='DAV:'><D:allprop/></D:propfind>"))
            Assert.Equal(HttpStatusCode.NotFound, response.StatusCode);
        using (var response = await fixture.PropFind(denied, "/shared/missing.docx", "<D:propfind xmlns:D='DAV:'><D:allprop/></D:propfind>"))
            Assert.Equal(HttpStatusCode.NotFound, response.StatusCode);
    }

    [Theory]
    [InlineData("<D:propfind xmlns:D='DAV:'><D:prop>")]
    [InlineData("<!DOCTYPE x [<!ENTITY e SYSTEM 'file:///secret'>]><D:propfind xmlns:D='DAV:'><D:allprop/></D:propfind>")]
    [InlineData("<D:propfind xmlns:D='DAV:'><D:allprop/><D:allprop/></D:propfind>")]
    [InlineData("<D:propfind xmlns:D='DAV:'><D:allprop><D:x/></D:allprop></D:propfind>")]
    public async Task MalformedAndUnsupportedXmlIsRejected(string body)
    {
        await using var fixture = await Fixture.Start();
        using var client = fixture.Client("writer");
        using var response = await fixture.PropFind(client, fixture.Head.Path, body);
        Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
    }

    [Fact]
    public async Task ExcessiveBodyAndDepthAreRejected()
    {
        await using var fixture = await Fixture.Start();
        using var client = fixture.Client("writer");
        var oversized = "<D:propfind xmlns:D='DAV:'><D:allprop/></D:propfind>" + new string(' ', 16 * 1024);
        using (var body = await fixture.PropFind(client, fixture.Head.Path, oversized))
            Assert.Equal(HttpStatusCode.BadRequest, body.StatusCode);

        const string requestBody = "<D:propfind xmlns:D='DAV:'><D:allprop/></D:propfind>";
        foreach (var depth in new[] { null, "1", "infinity" })
        {
            using var response = await fixture.PropFind(client, fixture.Head.Path, requestBody, depth);
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        }
    }

    [Fact]
    public async Task StructureLimitCountsWhitespaceAndIgnoresComments()
    {
        await using var fixture = await Fixture.Start();
        using var client = fixture.Client("writer");
        const string start = "<D:propfind xmlns:D='DAV:'><D:prop>";
        const string end = "</D:prop></D:propfind>";
        var withinLimit = start + string.Concat(Enumerable.Repeat("<D:getetag/><!-- ignored -->", 64)) + end;
        using var accepted = await fixture.PropFind(client, fixture.Head.Path, withinLimit);
        Assert.Equal((HttpStatusCode)207, accepted.StatusCode);

        var beyondLimit = start + string.Concat(Enumerable.Repeat("<D:getetag/> ", 64)) + end;
        using var rejected = await fixture.PropFind(client, fixture.Head.Path, beyondLimit);
        Assert.Equal(HttpStatusCode.BadRequest, rejected.StatusCode);
    }

    [Fact]
    public async Task DisablingOfficeDiscoveryDoesNotMapPropfind()
    {
        await using var fixture = await Fixture.Start(rtc: false);
        using var client = fixture.Client("writer");
        using var response = await fixture.PropFind(client, fixture.Head.Path,
            "<D:propfind xmlns:D='DAV:'><D:allprop/></D:propfind>");
        Assert.Equal(HttpStatusCode.MethodNotAllowed, response.StatusCode);
        Assert.False(response.Headers.Contains("MS-Storage"));
        Assert.False(response.Headers.Contains("MS-Author-Via"));
    }

    private sealed class Fixture(WebApplication app, HttpClient client, DocumentHead head) : IAsyncDisposable
    {
        internal TestServer Server => app.GetTestServer();
        internal CellBridgeDocumentService Service => app.Services.GetRequiredService<CellBridgeDocumentService>();
        internal DocumentHead Head => head;
        internal HttpClient Client(string user) => TestActor.CreateClient(Server, user);

        internal Task<HttpResponseMessage> PropFind(HttpClient client, string path, string body, string? depth = "0")
        {
            var requestPath = path;
            if (!requestPath.StartsWith('/')) requestPath = "/" + requestPath;
            if (Mounted)
                requestPath = "/mounted" + requestPath;
            var request = new HttpRequestMessage(new HttpMethod("PROPFIND"), requestPath)
            {
                Content = new StringContent(body, Encoding.UTF8, "application/xml"),
            };
            if (depth is not null) request.Headers.TryAddWithoutValidation("Depth", depth);
            return client.SendAsync(request);
        }

        internal bool Mounted { get; init; }
        public async ValueTask DisposeAsync() { client.Dispose(); await app.DisposeAsync(); }

        internal static async Task<Fixture> Start(bool rtc = true, bool mounted = false, bool notebooks = false, bool ocs = false)
        {
            var content = new InMemoryContentStore();
            var provider = new StorageProvider(new InMemoryDocumentRepository(content), content);
            var builder = WebApplication.CreateBuilder();
            builder.WebHost.UseTestServer();
            builder.Logging.AddFilter("Microsoft.AspNetCore.Hosting.Diagnostics", LogLevel.Warning);
            TestActor.Register(builder.Services);
            builder.Services.AddCellBridge(provider, requireDurability: false, configure: options =>
            {
                options.EnableOfficeRealTime = rtc;
                options.EnableOfficeCollaboration = ocs;
                options.EnableOneNoteDiscovery = notebooks;
                options.PublicOrigin = "https://office.example";
            });
            var app = builder.Build();
            if (mounted) app.UsePathBase("/mounted");
            app.UseAuthentication();
            app.UseAuthorization();
            app.MapCellBridge();
            var service = app.Services.GetRequiredService<CellBridgeDocumentService>();
            var head = (await service.CreateAsync("/shared/discovery.docx", [1, 2, 3], TestActor.Value))!;
            await app.StartAsync();
            return new Fixture(app, app.GetTestClient(), head) { Mounted = mounted };
        }
    }
}
