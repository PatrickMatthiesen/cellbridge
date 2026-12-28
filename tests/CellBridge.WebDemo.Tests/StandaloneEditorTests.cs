using System.Net;
using System.Net.Http.Json;
using System.Security.Claims;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using CellBridge.AspNetCore;
using CellBridge.Editors.AspNetCore;
using CellBridge.Storage.InMemory;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;

namespace CellBridge.WebDemo.Tests;

public sealed partial class StandaloneEditorTests
{
    private const string EditorMount = "/editors";
    private const string EditorRoot = "/portal" + EditorMount;
    private const string AuthenticationScheme = "test-editor";
    private const string SubjectHeader = "X-Test-Subject";
    private const string Owner = "editor-owner";
    private const string CsrfHeader = "X-CellBridge-CSRF";
    private static readonly (string Route, string AssetName, string DocumentName, Func<byte[]> CreateDocument)[] Samples =
    [
        ("word", "word", "Notes.docx", OfficeDocumentTemplates.CreateWordDocument),
        ("workbooks", "workbook", "Budget.xlsx", OfficeDocumentTemplates.CreateExcelWorkbook),
        ("slides", "slides", "Review.pptx", OfficeDocumentTemplates.CreatePowerPointPresentation),
    ];

    [Theory]
    [InlineData(null)]
    [InlineData("word")]
    [InlineData("workbooks")]
    [InlineData("slides")]
    public async Task EditorPagesAndApisRequireAuthenticationAndFollowEnabledOptions(string? onlyEditor)
    {
        await using var app = await StartAsync(onlyEditor);
        using var anonymous = CreateClient(app);
        using var owner = CreateClient(app, Owner);
        var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
        foreach (var sample in Samples)
        {
            var id = await SeedAsync(documents, sample.DocumentName, sample.CreateDocument());
            var pagePath = $"{EditorRoot}/{sample.Route}/{id:D}";
            var apiPath = $"{EditorRoot}/api/{sample.Route}/{id:D}";
            var enabled = onlyEditor is null || onlyEditor == sample.Route;
            var anonymousStatus = enabled ? HttpStatusCode.Unauthorized : HttpStatusCode.NotFound;
            var ownerStatus = enabled ? HttpStatusCode.OK : HttpStatusCode.NotFound;

            await AssertStatusAsync(anonymous, pagePath, anonymousStatus);
            await AssertStatusAsync(anonymous, apiPath, anonymousStatus);
            await AssertStatusAsync(anonymous, apiPath + "/download", anonymousStatus);
            await AssertStatusAsync(owner, pagePath, ownerStatus);
            await AssertStatusAsync(owner, apiPath, ownerStatus);
            using var anonymousSave = await anonymous.PostAsJsonAsync(apiPath, new { version = "1:1" });
            Assert.Equal(anonymousStatus, anonymousSave.StatusCode);

            if (!enabled)
            {
                await AssertStatusAsync(owner, apiPath + "/download", HttpStatusCode.NotFound);
                using var disabledSave = await owner.PostAsJsonAsync(apiPath, new { version = "1:1" });
                Assert.Equal(HttpStatusCode.NotFound, disabledSave.StatusCode);
            }
        }
    }

    [Theory]
    [InlineData("word")]
    [InlineData("workbooks")]
    [InlineData("slides")]
    public async Task EditorPagesLinkToEmbeddedAssetsAndHostRoutes(string route)
    {
        await using var app = await StartAsync();
        using var owner = CreateClient(app, Owner);
        var sample = Samples.Single(sample => sample.Route == route);
        var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var original = sample.CreateDocument();
        var id = await SeedAsync(documents, sample.DocumentName, original);
        using var page = await owner.GetAsync($"{EditorRoot}/{route}/{id:D}");
        page.EnsureSuccessStatusCode();
        Assert.Equal("text/html", page.Content.Headers.ContentType?.MediaType);
        Assert.True(page.Headers.CacheControl is { Private: true, NoStore: true });
        var html = await page.Content.ReadAsStringAsync();
        Assert.Equal(System.Text.Encoding.UTF8.GetByteCount(html), page.Content.Headers.ContentLength);
        Assert.DoesNotContain("{{", html);
        Assert.Contains($"data-document-id=\"{id:D}\"", html);
        Assert.Contains($"data-editor-app=\"{sample.AssetName}\"", html);
        Assert.Contains($"data-api-url=\"{EditorRoot}/api/{route}/{id:D}\"", html);
        Assert.Contains("href=\"/portal/files\"", html);
        await AssertStatusAsync(owner, "/portal/files", HttpStatusCode.OK);

        var api = $"{EditorRoot}/api/{route}/{id:D}";
        var editor = $"{EditorRoot}/{route}/{id:D}";
        var preview = await owner.GetStringAsync($"{editor}?revision=1&returnUrl=%2Fportal%2Ffiles");
        Assert.Contains($"data-api-url=\"{api}/versions/1\"", preview);
        await AssertStatusAsync(owner, $"{editor}?revision=1&revision=2", HttpStatusCode.BadRequest);
        await AssertStatusAsync(owner, $"{editor}?revision=0", HttpStatusCode.BadRequest);
        var version = (await owner.GetFromJsonAsync<JsonElement>(api)).GetProperty("version").GetString();
        using var download = await owner.GetAsync($"{api}/download?version={version}");
        download.EnsureSuccessStatusCode();
        Assert.True(download.Headers.CacheControl?.NoStore);
        Assert.Equal("attachment", download.Content.Headers.ContentDisposition?.DispositionType);
        Assert.Equal(sample.DocumentName, download.Content.Headers.ContentDisposition?.FileNameStar);
        Assert.Equal(original, await download.Content.ReadAsByteArrayAsync());

        var scriptUrl = AssetUrl(owner, html, $"{sample.AssetName}.js");
        var cssUrl = AssetUrl(owner, html, $"{sample.AssetName}.css");
        var iconUrl = AssetUrl(owner, html, "cellbridge-icon.png");
        await AssertAssetAsync(owner, cssUrl, "text/css");
        await AssertAssetAsync(owner, iconUrl, "image/png");
        var script = await ReadJavaScriptAsync(owner, scriptUrl);

        await AssertAssetAsync(owner, AssetUrl(owner, html, "editor.js"), "text/javascript");
        await AssertAssetAsync(owner, AssetUrl(owner, html, "editor.css"), "text/css");
        await AssertStatusAsync(owner, new Uri(scriptUrl, $"../stale/{sample.AssetName}.js").PathAndQuery, HttpStatusCode.NotFound);
        if (route == "word")
        {
            var imports = Regex.Matches(script, """\bfrom\s*['"]([^'"]+\.js)['"]""")
                .Select(match => match.Groups[1].Value).Distinct();
            var engine = Assert.Single(imports);
            Assert.Equal("./word-engine.js", engine);
            var preload = AssetUrl(owner, html, "word-engine.js");
            Assert.Equal(new Uri(scriptUrl, engine), preload);
            Assert.Contains($"<link rel=\"modulepreload\" href=\"{preload.PathAndQuery}\">", html);
            var engineScript = await ReadJavaScriptAsync(owner, preload);
            Assert.Contains("export", engineScript);
        }
        else if (route == "workbooks")
        {
            await AssertAssetAsync(owner, AssetUrl(owner, html, "workbook-client.js"), "text/javascript");
        }

        await AssertStatusAsync(owner, new Uri(scriptUrl, "unknown-editor-asset.js").PathAndQuery, HttpStatusCode.NotFound);
    }

    [Fact]
    public async Task EditorEncodesTheReturnUrlWithoutExposingTheSignedInIdentity()
    {
        const string subject = "signed-in<user>&\"";
        await using var app = await StartAsync();
        using var owner = CreateClient(app, subject);
        var path = $"{EditorRoot}/word/{Guid.NewGuid():D}";
        var html = await owner.GetStringAsync(path + "?returnUrl=%2Ffiles%3Fa%3D%22test%22%26b%3D2");
        Assert.Contains("href=\"/files?a=&quot;test&quot;&amp;b=2\"", html);
        Assert.DoesNotContain("signed-in", html);
        Assert.DoesNotContain("test-editor-account", html);

        const string returnUrl = "/files?q=<item>&label=\"{{assets}}\"&name=blå";
        foreach (var sample in Samples)
        {
            var url = $"{EditorRoot}/{sample.Route}/{Guid.NewGuid():D}?returnUrl={Uri.EscapeDataString(returnUrl)}";
            var page = await owner.GetStringAsync(url);
            Assert.Contains($"href=\"{HtmlEncoder.Default.Encode(returnUrl)}\"", page);
            Assert.DoesNotContain("<item>", page);
            if (sample.Route != "word") Assert.DoesNotContain("word-engine.js", page);
        }

        var key = Regex.Match(html, "data-editor-user=\"[a-f0-9]+\"").Value;
        Assert.NotEmpty(key);
        Assert.Contains(key, await owner.GetStringAsync($"{EditorRoot}/slides/{Guid.NewGuid():D}"));
        using var other = CreateClient(app, "another-user");
        Assert.DoesNotContain(key, await other.GetStringAsync(path));
    }

    [Fact]
    public async Task StandaloneWordApiRejectsInvalidAntiforgeryAndPersistsAnAuthorizedEdit()
    {
        await using var app = await StartAsync("word");
        using var owner = CreateClient(app, Owner);
        using var otherUser = CreateClient(app, "another-user");
        const string documentName = "Standalone.docx";
        const string savedText = "Saved without the demo host";
        var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var id = await SeedAsync(documents, documentName, OfficeDocumentTemplates.CreateWordDocument());
        var apiPath = $"{EditorRoot}/api/word/{id:D}";

        using var read = await owner.GetAsync(apiPath);
        read.EnsureSuccessStatusCode();
        var initial = Assert.IsType<WordView>(await read.Content.ReadFromJsonAsync<WordView>());
        Assert.Equal(documentName, initial.Name);
        Assert.True(initial.CanEdit);
        Assert.False(string.IsNullOrWhiteSpace(initial.CsrfToken));
        var cookie = Assert.Single(read.Headers.GetValues("Set-Cookie")).Split(';', 2)[0];
        var paragraph = Assert.Single(initial.Paragraphs);
        Assert.All(paragraph.Runs, run => Assert.Empty(run.Text));
        var edit = new { initial.Version, Paragraphs = new[] { paragraph with { Runs = [new(savedText)] } } };

        await AssertStatusAsync(otherUser, apiPath, HttpStatusCode.Forbidden);
        await AssertStatusAsync(otherUser, $"{apiPath}/download?version={initial.Version}", HttpStatusCode.Forbidden);
        using var missingToken = await SaveAsync(owner, apiPath, edit, cookie);
        Assert.Equal(HttpStatusCode.BadRequest, missingToken.StatusCode);
        using var invalidToken = await SaveAsync(owner, apiPath, edit, cookie, "invalid-token");
        Assert.Equal(HttpStatusCode.BadRequest, invalidToken.StatusCode);
        using var missingCookie = await SaveAsync(owner, apiPath, edit, csrfToken: initial.CsrfToken);
        Assert.Equal(HttpStatusCode.BadRequest, missingCookie.StatusCode);

        using var save = await SaveAsync(owner, apiPath, edit, cookie, initial.CsrfToken);
        save.EnsureSuccessStatusCode();
        var saved = Assert.IsType<WordView>(await save.Content.ReadFromJsonAsync<WordView>());
        Assert.NotEqual(initial.Version, saved.Version);
        await AssertStatusAsync(owner, $"{apiPath}/download?version={initial.Version}", HttpStatusCode.Conflict);

        var reopened = Assert.IsType<WordView>(await owner.GetFromJsonAsync<WordView>(apiPath));
        Assert.Equal(saved.Version, reopened.Version);
        Assert.Equal(savedText, Assert.Single(Assert.Single(reopened.Paragraphs).Runs).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task BrowserJsonRetainsDefaultsAndCamelCaseWithCustomHostOptions(bool renameProperties)
    {
        await using var app = await StartAsync(configureJson: options =>
        {
            options.DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingDefault;
            if (renameProperties) options.PropertyNamingPolicy = JsonNamingPolicy.SnakeCaseUpper;
        });
        using var owner = CreateClient(app, Owner);
        var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var wordId = await SeedAsync(documents, "Notes.docx", OfficeDocumentTemplates.CreateWordDocument());
        var workbookId = await SeedAsync(documents, "Budget.xlsx", OfficeDocumentTemplates.CreateExcelWorkbook());
        var slidesId = await SeedAsync(documents, "Review.pptx", OfficeDocumentTemplates.CreatePowerPointPresentation());
        var wordPath = $"{EditorRoot}/api/word/{wordId:D}";

        var word = await owner.GetFromJsonAsync<JsonElement>(wordPath);
        Assert.False(word.GetProperty("trackChanges").GetBoolean());
        var paragraph = Assert.Single(word.GetProperty("paragraphs").EnumerateArray());
        Assert.Equal(JsonValueKind.Null, paragraph.GetProperty("readOnlyReason").ValueKind);

        var workbook = await owner.GetFromJsonAsync<JsonElement>($"{EditorRoot}/api/workbooks/{workbookId:D}");
        var sheet = Assert.Single(workbook.GetProperty("sheets").EnumerateArray());
        Assert.False(sheet.GetProperty("readOnly").GetBoolean());

        var slides = await owner.GetFromJsonAsync<JsonElement>($"{EditorRoot}/api/slides/{slidesId:D}");
        var deck = slides.GetProperty("deck");
        Assert.False(deck.GetProperty("readOnly").GetBoolean());

        var revisions = await owner.GetFromJsonAsync<JsonElement>(wordPath + "/revisions");
        Assert.Equal(word.GetProperty("version").GetString(), revisions.GetProperty("version").GetString());
        Assert.True(revisions.GetProperty("canReview").GetBoolean());

        using var invalid = await owner.PostAsync(wordPath, content: null);
        Assert.Equal(HttpStatusCode.UnsupportedMediaType, invalid.StatusCode);
        var error = await invalid.Content.ReadFromJsonAsync<JsonElement>();
        Assert.Equal("Send document changes as JSON.", error.GetProperty("error").GetString());
    }

    private static async Task<WebApplication> StartAsync(string? onlyEditor = null,
        Action<JsonSerializerOptions>? configureJson = null, Action<WebApplicationBuilder>? configureHost = null,
        Func<CellBridge.Storage.Abstractions.IDocumentRepository, CellBridge.Storage.Abstractions.IDocumentRepository>? decorateRepository = null)
    {
        var builder = WebApplication.CreateBuilder(new WebApplicationOptions
        {
            ApplicationName = typeof(StandaloneEditorTests).Assembly.GetName().Name,
        });
        builder.WebHost.UseTestServer();
        builder.Logging.ClearProviders();
        var content = new InMemoryContentStore();
        CellBridge.Storage.Abstractions.IDocumentRepository repository = new InMemoryDocumentRepository(content);
        if (decorateRepository is not null) repository = decorateRepository(repository);
        builder.Services.AddCellBridge(new(repository, content), requireDurability: false);
        builder.Services.AddAuthentication(AuthenticationScheme)
            .AddScheme<AuthenticationSchemeOptions, TestAuthenticationHandler>(AuthenticationScheme, _ => { });
        builder.Services.AddCellBridgeEditors();
        if (configureJson is not null)
            builder.Services.ConfigureHttpJsonOptions(options => configureJson(options.SerializerOptions));
        configureHost?.Invoke(builder);

        var app = builder.Build();
        app.UsePathBase("/portal");
        app.UseRouting();
        app.UseAuthentication();
        app.UseAuthorization();
        app.MapGet("/files", () => Results.Ok());
        app.MapGroup(EditorMount).MapCellBridgeEditors(options =>
        {
            options.LibraryPath = "/files";
            if (onlyEditor is null) return;
            options.EnableWord = onlyEditor == "word";
            options.EnableWorkbook = onlyEditor == "workbooks";
            options.EnableSlides = onlyEditor == "slides";
        });
        await app.StartAsync();
        return app;
    }

    private static HttpClient CreateClient(WebApplication app, string? subject = null)
    {
        var client = app.GetTestClient();
        client.BaseAddress = new("https://localhost");
        if (subject is not null) client.DefaultRequestHeaders.Add(SubjectHeader, subject);
        return client;
    }

    private static async Task<Guid> SeedAsync(CellBridgeDocumentService documents, string name, byte[] bytes)
    {
        var owner = new CellBridgeActor(new(Owner, Owner, Owner), CanCreate: true);
        var created = await documents.CreateAsync($"/shared/{name}", bytes, owner);
        Assert.NotNull(created);
        return created.ResourceId;
    }

    private static async Task AssertStatusAsync(HttpClient client, string path, HttpStatusCode expected)
    {
        using var response = await client.GetAsync(path);
        Assert.Equal(expected, response.StatusCode);
    }

    private static Uri AssetUrl(HttpClient client, string html, string fileName)
    {
        var pattern = """\b(?:src|href)="([^"]*/""" + Regex.Escape(fileName) + """(?:\?[^\"]*)?)["]""";
        var match = Regex.Match(html, pattern);
        Assert.True(match.Success, $"The page does not reference {fileName}.");
        var path = WebUtility.HtmlDecode(match.Groups[1].Value);
        Assert.StartsWith($"{EditorRoot}/", path);
        return new Uri(client.BaseAddress!, path);
    }

    private static async Task AssertAssetAsync(HttpClient client, Uri url, string mediaType)
    {
        using var response = await client.GetAsync(url);
        response.EnsureSuccessStatusCode();
        Assert.Equal(mediaType, response.Content.Headers.ContentType?.MediaType);
        Assert.Equal("public, max-age=31536000, immutable", Assert.Single(response.Headers.GetValues("Cache-Control")));
        Assert.NotEmpty(await response.Content.ReadAsByteArrayAsync());
    }

    private static async Task<string> ReadJavaScriptAsync(HttpClient client, Uri url)
    {
        using var response = await client.GetAsync(url);
        response.EnsureSuccessStatusCode();
        Assert.Equal("text/javascript", response.Content.Headers.ContentType?.MediaType);
        var script = await response.Content.ReadAsStringAsync();
        Assert.NotEmpty(script);
        return script;
    }

    private static async Task<HttpResponseMessage> SaveAsync(HttpClient client, string path, object edit,
        string? cookie = null, string? csrfToken = null)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(edit) };
        if (cookie is not null) request.Headers.Add("Cookie", cookie);
        if (csrfToken is not null) request.Headers.Add(CsrfHeader, csrfToken);
        return await client.SendAsync(request);
    }

    private sealed record WordView(string Name, string Version, bool CanEdit, string CsrfToken, WordParagraph[] Paragraphs);
    private sealed record WordParagraph(int? Source, string Style, string Align, WordRun[] Runs);
    private sealed record WordRun(string Text);

    private sealed class TestAuthenticationHandler(IOptionsMonitor<AuthenticationSchemeOptions> options,
        ILoggerFactory logger, UrlEncoder encoder) : AuthenticationHandler<AuthenticationSchemeOptions>(options, logger, encoder)
    {
        protected override Task<AuthenticateResult> HandleAuthenticateAsync()
        {
            if (!Request.Headers.TryGetValue(SubjectHeader, out var subject))
                return Task.FromResult(AuthenticateResult.NoResult());

            var identity = new ClaimsIdentity([new Claim(ClaimTypes.Name, "test-editor-account")], Scheme.Name);
            identity.AddClaim(new Claim(ClaimTypes.NameIdentifier, subject.ToString()));
            identity.AddClaim(new Claim(CellBridgeActor.SubjectClaim, subject.ToString(), ClaimValueTypes.String,
                ClaimsIdentity.DefaultIssuer));
            return Task.FromResult(AuthenticateResult.Success(new AuthenticationTicket(new ClaimsPrincipal(identity), Scheme.Name)));
        }
    }
}
