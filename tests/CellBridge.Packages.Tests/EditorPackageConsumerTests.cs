using System.Net;
using System.Text.Json;
using System.Text.RegularExpressions;
using CellBridge.AspNetCore;
using CellBridge.Editors.AspNetCore;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.Packages.Tests;

public sealed class EditorPackageConsumerTests
{
    [Theory]
    [InlineData("word", "word", "Notes.docx")]
    [InlineData("workbooks", "workbook", "Budget.xlsx")]
    [InlineData("slides", "slides", "Review.pptx")]
    public async Task PackagedEditorServesAuthenticatedPageAssetsAndDocumentApi(
        string route, string assetName, string documentName)
    {
        var builder = WebApplication.CreateBuilder();
        builder.WebHost.UseTestServer();
        TestActor.Register(builder.Services);
        builder.Services.AddCellBridge(TestStorage.Memory(), requireDurability: false,
            configure: options => options.EnableOfficeRealTime = false);
        builder.Services.AddCellBridgeEditors();

        await using var app = builder.Build();
        app.UseAuthentication();
        app.UseAuthorization();
        app.MapGroup("/edit").MapCellBridgeEditors();
        await app.StartAsync();

        var package = route switch
        {
            "word" => OfficeDocumentTemplates.CreateWordDocument(),
            "workbooks" => OfficeDocumentTemplates.CreateExcelWorkbook(),
            "slides" => OfficeDocumentTemplates.CreatePowerPointPresentation(),
            _ => throw new ArgumentOutOfRangeException(nameof(route)),
        };
        var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var document = await documents.CreateAsync($"/shared/{documentName}", package, TestActor.Value);
        Assert.NotNull(document);

        var pagePath = $"/edit/{route}/{document.ResourceId:D}";
        using var anonymous = app.GetTestClient();
        using var deniedPage = await anonymous.GetAsync(pagePath);
        Assert.Equal(HttpStatusCode.Unauthorized, deniedPage.StatusCode);

        using var client = TestActor.CreateClient(app.GetTestServer(), "writer");
        using var page = await client.GetAsync(pagePath);
        Assert.Equal(HttpStatusCode.OK, page.StatusCode);
        Assert.Equal("text/html", page.Content.Headers.ContentType?.MediaType);
        var html = await page.Content.ReadAsStringAsync();

        var apiPath = ReadAttribute(html, "data-api-url", "[^\"]+");
        Assert.Equal($"/edit/api/{route}/{document.ResourceId:D}", apiPath);
        using var deniedApi = await anonymous.GetAsync(apiPath);
        Assert.Equal(HttpStatusCode.Unauthorized, deniedApi.StatusCode);
        using var api = await client.GetAsync(apiPath);
        Assert.Equal(HttpStatusCode.OK, api.StatusCode);
        Assert.Equal("application/json", api.Content.Headers.ContentType?.MediaType);
        using var view = JsonDocument.Parse(await api.Content.ReadAsStringAsync());
        Assert.Equal(documentName, view.RootElement.GetProperty("name").GetString());

        var scriptPath = await CheckPageAssetAsync($"{assetName}.js", "src", "text/javascript");
        await CheckPageAssetAsync($"{assetName}.css", "href", "text/css");
        await CheckPageAssetAsync("cellbridge-icon.png", "href", "image/png");
        await CheckPageAssetAsync("editor-session.js", "src", "text/javascript");

        switch (route)
        {
            case "word":
                Assert.Contains("id=\"review-mode\"", html);
                Assert.True(view.RootElement.GetProperty("canReview").GetBoolean());
                Assert.Equal(JsonValueKind.Array, view.RootElement.GetProperty("revisions").ValueKind);
                Assert.Equal(JsonValueKind.Array, view.RootElement.GetProperty("comments").ValueKind);
                await CheckPageAssetAsync("word-workspace.js", "src", "text/javascript");
                var scriptUrl = new Uri(client.BaseAddress!, scriptPath);
                await CheckAssetAsync(client, new Uri(scriptUrl, "word-engine.js").PathAndQuery, "text/javascript");
                break;
            case "workbooks":
                await CheckPageAssetAsync("workbook-client.js", "src", "text/javascript");
                await CheckPageAssetAsync("workbook-summary.js", "src", "text/javascript");
                break;
        }

        async Task<string> CheckPageAssetAsync(string file, string attribute, string mediaType)
        {
            var path = ReadAttribute(html, attribute, $"[^\"]*/{Regex.Escape(file)}(?:\\?[^\"]*)?");
            Assert.StartsWith("/edit/", path);
            await CheckAssetAsync(client, path, mediaType);
            return path;
        }
    }

    private static string ReadAttribute(string html, string attribute, string valuePattern)
    {
        var match = Regex.Match(html, $"\\b{attribute}=\"({valuePattern})\"");
        Assert.True(match.Success, $"The page does not have a {attribute} attribute matching {valuePattern}.");
        return WebUtility.HtmlDecode(match.Groups[1].Value);
    }

    private static async Task CheckAssetAsync(HttpClient client, string path, string mediaType)
    {
        using var asset = await client.GetAsync(path);
        Assert.Equal(HttpStatusCode.OK, asset.StatusCode);
        Assert.Equal(mediaType, asset.Content.Headers.ContentType?.MediaType);
        Assert.NotEmpty(await asset.Content.ReadAsByteArrayAsync());
    }
}
