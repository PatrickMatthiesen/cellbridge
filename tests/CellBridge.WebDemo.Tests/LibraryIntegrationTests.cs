using System.Net;
using System.Net.Http.Json;
using System.Security.Claims;
using System.Text.RegularExpressions;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage;
using CellBridge.Storage.InMemory;
using CellBridge.Storage.Tests;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authentication.Cookies;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;

namespace CellBridge.WebDemo.Tests;

public sealed partial class LibraryIntegrationTests
{
    [Fact]
    public async Task AnonymousLibraryRequiresSignInAndApiReturnsUnauthorized()
    {
        await using var fixture = await Fixture.Start();
        using var client = fixture.Client();
        using var page = await client.GetAsync("/library");
        Assert.Equal(HttpStatusCode.Redirect, page.StatusCode);
        Assert.EndsWith("/auth/login?ReturnUrl=%2Flibrary", page.Headers.Location!.AbsoluteUri);
        using var api = await client.GetAsync("/api/documents");
        Assert.Equal(HttpStatusCode.Unauthorized, api.StatusCode);
    }

    [Fact]
    public async Task RazorCreationUsesTheSignedInActorAndTheSameCatalogAsTheApi()
    {
        await using var fixture = await Fixture.Start();
        using var writer = fixture.Client();
        await fixture.SignIn(writer, "writer");
        var token = await fixture.PageToken(writer);
        using var created = await writer.PostAsync("/library?handler=Create", new FormUrlEncodedContent(new Dictionary<string, string>
        {
            ["__RequestVerificationToken"] = token,
            ["NewName"] = "Quarter #1",
            ["NewType"] = "xlsx",
        }));
        Assert.Equal(HttpStatusCode.Redirect, created.StatusCode);
        var state = Assert.Single(await fixture.Service.Provider.Documents.ListAsync(0, 100));
        Assert.Equal($"/library?document={state.ResourceId}", created.Headers.Location!.OriginalString);
        using var page = await writer.GetAsync(created.Headers.Location);
        var html = await page.Content.ReadAsStringAsync();
        Assert.Equal(HttpStatusCode.OK, page.StatusCode);
        Assert.Contains("Document created.", html);
        Assert.Contains("Quarter #1.xlsx", html);
        Assert.Contains("ms-excel:ofe|u|https://office.example/shared/Quarter%20%231.xlsx", html);
        Assert.Contains("/css/site.css", html);
        Assert.Contains("no-store", page.Headers.CacheControl!.ToString());
        var documents = await writer.GetFromJsonAsync<DocumentListing[]>("/api/documents");
        Assert.Equal("Quarter #1.xlsx", Assert.Single(documents!).Name);
        var persisted = await fixture.Service.Provider.Documents.FindAsync(new DocumentIdentity.Resource(state.ResourceId));
        Assert.Equal("writer", persisted!.Security.CreatedBy!.Subject);
    }

    [Fact]
    public async Task CreationShowsOnlyTheAuthorizedFileEvenWhenEarlierMatchesFillTheFirstPage()
    {
        await using var fixture = await Fixture.Start();
        using var client = fixture.Client();
        await fixture.SignIn(client, "writer");
        var actor = new CellBridgeActor(new("writer", "writer", "Writer"), CanCreate: true);
        const string name = "Q2 #10 & 100%25";
        var escapedName = Uri.EscapeDataString(name + ".docx");
        for (var i = 0; i < 25; i++)
            await fixture.Service.CreateAsync($"/shared/{i:D2}-{escapedName}", [1], actor);

        using var created = await client.PostAsync("/library?handler=Create", new FormUrlEncodedContent(new Dictionary<string, string>
        {
            ["__RequestVerificationToken"] = await fixture.PageToken(client),
            ["NewName"] = name,
            ["NewType"] = "docx",
        }));
        Assert.Equal(HttpStatusCode.Redirect, created.StatusCode);
        var head = Assert.Single(await fixture.Service.Provider.Documents.ListAsync(25, 1));
        var location = created.Headers.Location!;
        Assert.Equal($"/library?document={head.ResourceId}", location.OriginalString);
        var html = await client.GetStringAsync(location);
        Assert.Contains("Document created.", html);
        Assert.Single(Regex.Matches(html, "class=\"file-card\""));
        Assert.Contains("Q2 #10 &amp; 100%25.docx", html);
        Assert.Contains($"ms-word:ofe|u|https://office.example/shared/{escapedName}", html);
        Assert.Contains($"/word/{head.ResourceId}", html);
        Assert.Contains(">Clear</a>", html);
        using var other = fixture.Client();
        await fixture.SignIn(other, "other");
        using var denied = await other.GetAsync(location);
        Assert.Equal(HttpStatusCode.NotFound, denied.StatusCode);
        Assert.DoesNotContain("Q2 #10", await denied.Content.ReadAsStringAsync());
        using var malformed = await client.GetAsync("/library?document=invalid");
        Assert.Equal(HttpStatusCode.NotFound, malformed.StatusCode);
        Assert.DoesNotContain("Q2 #10", await malformed.Content.ReadAsStringAsync());
    }

    [Fact]
    public async Task BothMutationRoutesRequireAntiforgeryAndKeepTheStoreUnchangedWhenRejected()
    {
        await using var fixture = await Fixture.Start();
        using var client = fixture.Client();
        await fixture.SignIn(client, "writer");
        using var api = await client.PostAsJsonAsync("/api/documents", new { name = "unsafe", type = "docx" });
        Assert.Equal(HttpStatusCode.BadRequest, api.StatusCode);
        using var page = await client.PostAsync("/library?handler=Create", new FormUrlEncodedContent(new Dictionary<string, string>
        { ["NewName"] = "unsafe", ["NewType"] = "docx" }));
        Assert.Equal(HttpStatusCode.BadRequest, page.StatusCode);
        Assert.Empty(await fixture.Service.Provider.Documents.ListAsync(0, 100));
    }

    [Fact]
    public async Task ApiCreationRetainsValidationConflictAndAuthorizedCatalogBehavior()
    {
        await using var fixture = await Fixture.Start();
        using var writer = fixture.Client();
        await fixture.SignIn(writer, "writer");
        var token = await fixture.PageToken(writer);
        async Task<HttpResponseMessage> Create(string name, string type)
        {
            using var request = new HttpRequestMessage(HttpMethod.Post, "/api/documents")
            { Content = JsonContent.Create(new { name, type }) };
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, token);
            return await writer.SendAsync(request);
        }
        using var invalid = await Create("../bad", "docx");
        Assert.Equal(HttpStatusCode.BadRequest, invalid.StatusCode);
        using var created = await Create("Budget", "xlsx");
        Assert.Equal(HttpStatusCode.Created, created.StatusCode);
        Assert.Equal("/shared/Budget.xlsx", created.Headers.Location!.OriginalString);
        var listing = await created.Content.ReadFromJsonAsync<DocumentListing>();
        Assert.NotNull(listing);
        Assert.NotEqual(Guid.Empty, listing.ResourceId);
        Assert.True(listing.CanDelete);
        Assert.Equal(Assert.Single((await writer.GetFromJsonAsync<DocumentListing[]>("/api/documents"))!), listing);
        using var duplicate = await Create("Budget", "xlsx");
        Assert.Equal(HttpStatusCode.Conflict, duplicate.StatusCode);
        using var special = await Create("Q2 #10 & 100%25", "docx");
        Assert.Equal(HttpStatusCode.Created, special.StatusCode);
        Assert.Equal("/shared/Q2%20%2310%20%26%20100%2525.docx", special.Headers.Location!.OriginalString);
        var specialListing = await special.Content.ReadFromJsonAsync<DocumentListing>();
        Assert.Equal("/shared/Q2 #10 & 100%25.docx", specialListing!.Path);
        using var other = fixture.Client();
        await fixture.SignIn(other, "other");
        Assert.Empty((await other.GetFromJsonAsync<DocumentListing[]>("/api/documents"))!);
        var html = await other.GetStringAsync("/library");
        Assert.DoesNotContain("Budget.xlsx", html);
    }

    [Fact]
    public async Task ReaderCannotCreateThroughPageOrApi()
    {
        await using var fixture = await Fixture.Start();
        using var client = fixture.Client();
        await fixture.SignIn(client, "reader", canCreate: false);
        var token = await fixture.PageToken(client);
        var html = await client.GetStringAsync("/library");
        Assert.DoesNotContain("class=\"create-form\"", html);
        using var api = await client.PostAsJsonAsync("/api/documents", new { name = "denied", type = "docx" });
        Assert.Equal(HttpStatusCode.Forbidden, api.StatusCode);
        using var page = await client.PostAsync("/library?handler=Create", new FormUrlEncodedContent(new Dictionary<string, string>
        {
            ["__RequestVerificationToken"] = token, ["NewName"] = "denied", ["NewType"] = "docx",
        }));
        Assert.Equal(HttpStatusCode.Forbidden, page.StatusCode);
        Assert.Empty(await fixture.Service.Provider.Documents.ListAsync(0, 100));
    }

    [Fact]
    public async Task DeletePageRequiresOwnerConfirmationAndAntiforgeryAndRetainsTheTombstone()
    {
        await using var fixture = await Fixture.Start();
        using var owner = fixture.Client();
        await fixture.SignIn(owner, "writer");
        var token = await fixture.PageToken(owner);
        using (var create = new HttpRequestMessage(HttpMethod.Post, "/api/documents")
        { Content = JsonContent.Create(new { name = "Delete confirmation", type = "docx" }) })
        {
            create.Headers.Add(AuthenticationServices.AntiforgeryHeader, token);
            using var created = await owner.SendAsync(create);
            Assert.Equal(HttpStatusCode.Created, created.StatusCode);
        }
        var head = Assert.Single(await fixture.Service.Provider.Documents.ListAsync(0, 100));
        var actor = new CellBridgeActor(new("writer", "writer", "Writer"));
        await fixture.Service.SetRecipientGrantAsync(head.ResourceId, head.LifecycleGeneration,
            head.AuthorityGeneration, actor, new("editor", "editor", "Editor"),
            DocumentAccess.Read | DocumentAccess.Write);
        var path = $"/library/delete/{head.ResourceId:D}";
        using var editor = fixture.Client();
        await fixture.SignIn(editor, "editor");
        using var denied = await editor.GetAsync(path);
        Assert.Equal(HttpStatusCode.NotFound, denied.StatusCode);
        Assert.DoesNotContain(path, await editor.GetStringAsync("/library"));
        Assert.Contains(path, await owner.GetStringAsync("/library"));

        var html = await owner.GetStringAsync(path);
        string Field(string name) => WebUtility.HtmlDecode(Regex.Match(html,
            $"name=\"{name}\"[^>]*value=\"([^\"]+)\"").Groups[1].Value);
        var form = new Dictionary<string, string>
        {
            ["LifecycleGeneration"] = Field("LifecycleGeneration"),
            ["StateVersion"] = Field("StateVersion"),
            ["Confirmed"] = "true",
        };
        using var noToken = await owner.PostAsync(path, new FormUrlEncodedContent(form));
        Assert.Equal(HttpStatusCode.BadRequest, noToken.StatusCode);
        Assert.False((await fixture.Service.Provider.Documents.ReadControlAsync(head.ResourceId))!.Head.IsDeleted);
        form["__RequestVerificationToken"] = Field("__RequestVerificationToken");
        form["Confirmed"] = "false";
        using var unconfirmed = await owner.PostAsync(path, new FormUrlEncodedContent(form));
        Assert.Equal(HttpStatusCode.BadRequest, unconfirmed.StatusCode);
        form["Confirmed"] = "true";
        var previousVersion = form["StateVersion"];
        form["StateVersion"] = "999999";
        form["LifecycleGeneration"] = "999999";
        using var conflict = await owner.PostAsync(path, new FormUrlEncodedContent(form));
        Assert.Equal(HttpStatusCode.Conflict, conflict.StatusCode);
        html = await conflict.Content.ReadAsStringAsync();
        Assert.Equal(previousVersion, Field("StateVersion"));
        Assert.Equal(head.LifecycleGeneration.ToString(), Field("LifecycleGeneration"));
        Assert.DoesNotContain("checked=\"checked\"", html);
        form["StateVersion"] = Field("StateVersion");
        form["LifecycleGeneration"] = Field("LifecycleGeneration");
        using var deleted = await owner.PostAsync(path, new FormUrlEncodedContent(form));
        Assert.Equal(HttpStatusCode.Redirect, deleted.StatusCode);
        Assert.Empty((await owner.GetFromJsonAsync<DocumentListing[]>("/api/documents"))!);
        Assert.True((await fixture.Service.Provider.Documents.FindAsync(
            new DocumentIdentity.Resource(head.ResourceId, IncludeDeleted: true)))!.IsDeleted);
    }

    [Fact]
    public async Task LibraryContinuesAfterTheLastVisiblePathAcrossInsertionsAndDeletions()
    {
        await using var fixture = await Fixture.Start();
        using var client = fixture.Client();
        await fixture.SignIn(client, "writer");
        var actor = new CellBridgeActor(new("writer", "writer", "Writer"), CanCreate: true);
        var service = fixture.Service;
        var heads = new List<DocumentHead>();
        for (var i = 1; i <= 26; i++)
            heads.Add((await service.CreateAsync($"/shared/{i:D2}/Budget.docx", [1], actor))!);

        var first = await client.GetStringAsync("/library?search=budget");
        var next = WebUtility.HtmlDecode(Regex.Match(first, "href=\"([^\"]*cursor=[^\"]+)\"").Groups[1].Value);
        Assert.Contains("cursor=", next);
        await service.CreateAsync("/shared/00/Budget.docx", [1], actor);
        await AssertLastPage();
        foreach (var head in new[] { heads[0], heads[23] })
            Assert.Equal(DocumentDeletionStatus.Deleted, await service.DeleteDocumentAsync(
                head.ResourceId, head.LifecycleGeneration, head.StateVersion, actor));
        await AssertLastPage();

        async Task AssertLastPage()
        {
            var html = await client.GetStringAsync(next);
            Assert.Equal(2, Regex.Matches(html, "class=\"file-card\"").Count);
            Assert.Contains("/shared/25/Budget.docx", html);
            Assert.Contains("/shared/26/Budget.docx", html);
            Assert.DoesNotContain("Next page", html);
        }
    }

    [Fact]
    public async Task LibraryResumesAtTheNextVisibleRowAndRechecksAccessWithoutReplayingEarlierPages()
    {
        await using var fixture = await Fixture.Start();
        using var client = fixture.Client();
        await fixture.SignIn(client, "writer");
        var writer = new CellBridgeActor(new("writer", "writer", "Writer"), CanCreate: true);
        var other = new CellBridgeActor(new("other", "other", "Other"), CanCreate: true);
        var service = fixture.Service;
        for (var i = 0; i < 23; i++)
            await service.CreateAsync($"/shared/Report-{i:D2}.docx", [1], writer);
        var anchor = (await service.CreateAsync("/shared/Report-23.docx", [1], writer))!;
        var hiddenAtFirst = (await service.CreateAsync("/shared/Report-24-private.docx", [1], other))!;
        var shared = (await service.CreateAsync("/shared/Report-25.docx", [1], other))!;
        await service.SetRecipientGrantAsync(shared.ResourceId, shared.LifecycleGeneration,
            shared.AuthorityGeneration, other, writer.Identity, DocumentAccess.Read);
        await service.CreateAsync("/shared/Report-26.docx", [1], writer);
        await service.CreateAsync("/shared/Report-27-private.docx", [1], other);
        var repository = (CountingRepository)service.Provider.Documents;
        repository.Finds = 0;

        var first = await client.GetStringAsync("/library?search=report");
        Assert.Equal(24, Regex.Matches(first, "class=\"file-card\"").Count);
        Assert.DoesNotContain("private.docx", first);
        Assert.DoesNotContain("Report-25", first);
        Assert.Equal(0, repository.Finds);
        var next = WebUtility.HtmlDecode(Regex.Match(first, "href=\"([^\"]*cursor=[^\"]+)\"").Groups[1].Value);
        Assert.Contains("search=report", next);
        Assert.DoesNotContain("offset", next);
        Assert.DoesNotMatch("cursor=[0-9]+(&|$)", next);

        var snapshot = (await service.GetSharingAsync(shared.ResourceId, shared.LifecycleGeneration, other))!;
        await service.SetRecipientGrantAsync(shared.ResourceId, shared.LifecycleGeneration,
            snapshot.AuthorityGeneration, other, writer.Identity, DocumentAccess.None);
        repository.Pages.Clear();
        var last = await client.GetStringAsync(next);
        Assert.Equal((new DocumentCatalogKey(anchor.PathKey, anchor.ResourceId), 25), Assert.Single(repository.Pages));
        Assert.DoesNotContain("Report-25", last);
        Assert.Contains("Report-26", last);
        Assert.DoesNotContain("private.docx", last);
        Assert.DoesNotContain("Next page", last);
        Assert.Contains("First page", last);

        using var wrongSearch = await client.GetAsync(next.Replace("search=report", "search=private"));
        Assert.Equal(HttpStatusCode.BadRequest, wrongSearch.StatusCode);
        using var secondClient = fixture.Client();
        await fixture.SignIn(secondClient, "other");
        using var wrongActor = await secondClient.GetAsync(next);
        Assert.Equal(HttpStatusCode.BadRequest, wrongActor.StatusCode);
        using var malformed = await client.GetAsync("/library?cursor=unexpected");
        Assert.Equal(HttpStatusCode.BadRequest, malformed.StatusCode);

        var match = await client.GetStringAsync("/library?search=REPORT-26");
        Assert.Contains("Report-26.docx", match);
        Assert.DoesNotContain("Report-00", match);
        var hidden = await client.GetStringAsync("/library?search=private");
        Assert.Contains("No files match", hidden);
        Assert.DoesNotContain("private.docx", hidden);
        Assert.DoesNotContain("Next page", hidden);

        using var api = await client.GetAsync("/api/documents?limit=24");
        Assert.Equal("24", Assert.Single(api.Headers.GetValues("X-CellBridge-Next-Offset")));
        var remaining = await client.GetFromJsonAsync<DocumentListing[]>("/api/documents?offset=24");
        Assert.Equal("Report-26.docx", Assert.Single(remaining!).Name);

        await service.SetRecipientGrantAsync(hiddenAtFirst.ResourceId, hiddenAtFirst.LifecycleGeneration,
            hiddenAtFirst.AuthorityGeneration, other, writer.Identity, DocumentAccess.Read);
        Assert.Contains("Report-24-private.docx", await client.GetStringAsync(next));
    }

    [Fact]
    public async Task HttpsCompressionIsLimitedToStaticEditorAndLibraryAssets()
    {
        await using var fixture = await Fixture.Start();
        using var client = fixture.Client();
        await fixture.SignIn(client, "writer");
        client.DefaultRequestHeaders.AcceptEncoding.ParseAdd("gzip");
        using var library = await client.GetAsync("/library?search=untrusted");
        Assert.Empty(library.Content.Headers.ContentEncoding);
        using var api = await client.GetAsync("/api/documents");
        Assert.Empty(api.Content.Headers.ContentEncoding);
        using var editor = await client.GetAsync($"/word/{Guid.NewGuid()}?returnUrl=/library");
        Assert.Empty(editor.Content.Headers.ContentEncoding);
        var html = await editor.Content.ReadAsStringAsync();
        var script = Regex.Match(html, "/_cellbridge/editors/[^/]+/word[.]js").Value;
        Assert.NotEmpty(script);
        foreach (var url in new[] { script, "/css/site.css" })
        {
            using var response = await client.GetAsync(url);
            response.EnsureSuccessStatusCode();
            Assert.Contains("gzip", response.Content.Headers.ContentEncoding);
            Assert.Contains("Accept-Encoding", response.Headers.Vary);
            using var stream = new System.IO.Compression.GZipStream(await response.Content.ReadAsStreamAsync(),
                System.IO.Compression.CompressionMode.Decompress);
            using var reader = new StreamReader(stream);
            var asset = await reader.ReadToEndAsync();
            Assert.NotEmpty(asset);
            if (url == "/css/site.css")
            {
                Assert.DoesNotContain("@import", asset);
                Assert.Contains(":focus-visible", asset);
                Assert.Contains("forced-colors: active", asset);
            }
        }
    }

    private sealed class CountingRepository(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        public int Finds { get; set; }
        public List<(DocumentCatalogKey? After, int Limit)> Pages { get; } = [];

        public override ValueTask<DocumentHead?> FindAsync(DocumentIdentity identity, CancellationToken ct = default)
        {
            Finds++;
            return base.FindAsync(identity, ct);
        }

        public override ValueTask<IReadOnlyList<DocumentHead>> ListAfterAsync(DocumentCatalogKey? after, int limit, CancellationToken ct = default)
        {
            Pages.Add((after, limit));
            return base.ListAfterAsync(after, limit, ct);
        }
    }

    private sealed class Fixture(WebApplication app) : IAsyncDisposable
    {
        public CellBridgeDocumentService Service => app.Services.GetRequiredService<CellBridgeDocumentService>();
        public HttpClient Client()
        {
            var client = new HttpClient(new CookieHandler(app.GetTestServer().CreateHandler()));
            client.BaseAddress = new Uri("https://localhost");
            return client;
        }
        public async Task SignIn(HttpClient client, string subject, bool canCreate = true, string mount = "")
        {
            using var response = await client.GetAsync($"{mount}/test-sign-in/{subject}?create={canCreate.ToString().ToLowerInvariant()}");
            response.EnsureSuccessStatusCode();
        }
        public async Task<string> PageToken(HttpClient client, string mount = "")
        {
            var html = await client.GetStringAsync(mount + "/library");
            return WebUtility.HtmlDecode(Regex.Match(html,
                "name=\"__RequestVerificationToken\"[^>]*value=\"([^\"]+)\"").Groups[1].Value);
        }
        public static async Task<Fixture> Start(bool notebooks = false, string mount = "",
            Func<IDocumentRepository, IDocumentRepository>? decorate = null,
            Action<WebApplicationBuilder>? configure = null, StorageProvider? storage = null, bool mapProtocol = false)
        {
            var builder = WebApplication.CreateBuilder(new WebApplicationOptions
            { ApplicationName = typeof(WebDemoEndpoints).Assembly.GetName().Name, EnvironmentName = "Development" });
            builder.WebHost.UseTestServer().UseStaticWebAssets();
            builder.Logging.ClearProviders();
            var content = storage?.Content ?? new InMemoryContentStore();
            var repository = storage?.Documents ?? new InMemoryDocumentRepository(content);
            builder.Services.AddCellBridge(new(new CountingRepository(decorate?.Invoke(repository) ?? repository), content, storage?.Limits),
                requireDurability: false, configure: options => options.EnableOneNoteDiscovery = notebooks);
            builder.Services.AddSingleton(new AuthenticationOrigin("https://office.example"));
            builder.Services.AddAuthentication("test-cookie").AddCookie("test-cookie", options =>
            {
                options.LoginPath = "/auth/login";
                options.Events.OnRedirectToLogin = context =>
                {
                    if (context.Request.Path.StartsWithSegments("/api")) context.Response.StatusCode = 401;
                    else context.Response.Redirect(context.RedirectUri);
                    return Task.CompletedTask;
                };
                options.Events.OnRedirectToAccessDenied = context =>
                { context.Response.StatusCode = 403; return Task.CompletedTask; };
            });
            builder.Services.AddAuthorization();
            builder.Services.AddAntiforgery(options => options.HeaderName = AuthenticationServices.AntiforgeryHeader);
            builder.Services.AddWebDemo();
            configure?.Invoke(builder);
            var app = builder.Build();
            if (mount.Length != 0) app.UsePathBase(mount);
            app.UseWebDemoAssetCompression();
            app.UseStaticFiles();
            app.UseRouting();
            app.UseAuthentication();
            app.UseAuthorization();
            app.UseAntiforgery();
            app.MapWebDemo();
            if (notebooks || mapProtocol) app.MapCellBridge();
            app.MapGet("/test-sign-in/{subject}", async (HttpContext context, string subject, bool create) =>
            {
                var claims = new List<Claim> { new(CellBridgeActor.SubjectClaim, subject), new(ClaimTypes.Name, subject) };
                if (create) claims.Add(new(CellBridgeActor.CreateClaim, "true"));
                await context.SignInAsync("test-cookie", new ClaimsPrincipal(new ClaimsIdentity(claims, "test-cookie")));
                return Results.Ok();
            });
            await app.StartAsync();
            return new(app);
        }
        public ValueTask DisposeAsync() => app.DisposeAsync();
    }

    private sealed class CookieHandler(HttpMessageHandler inner) : DelegatingHandler(inner)
    {
        private readonly CookieContainer cookies = new();
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var cookie = cookies.GetCookieHeader(request.RequestUri!);
            if (cookie.Length > 0) request.Headers.TryAddWithoutValidation("Cookie", cookie);
            var response = await base.SendAsync(request, cancellationToken);
            if (response.Headers.TryGetValues("Set-Cookie", out var values))
                foreach (var value in values) cookies.SetCookies(request.RequestUri!, value);
            return response;
        }
    }
}
