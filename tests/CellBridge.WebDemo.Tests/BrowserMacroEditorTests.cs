using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Editors.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserMacroEditorTests
{
    [Theory]
    [InlineData(".docm", "word")]
    [InlineData(".pptm", "slides")]
    public async Task SignedMacroFilesStayReadOnlyForTheOwner(string extension, string editor)
    {
        const string name = "macro-owner";
        var actor = new CellBridgeActor(new(name, name, name), CanCreate: true);
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(name);
        var original = InertMacroOfficePackage.Create(extension, signed: true);
        var head = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync("/shared/Signed" + extension, original, actor));
        var path = $"/api/{editor}/{head.ResourceId:D}";
        var view = Assert.IsType<EditorView>(await owner.GetFromJsonAsync<EditorView>(path));
        Assert.False(view.CanEdit);

        var edit = ContentEdit(view, editor == "word", "Blocked");
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(edit) };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, view.CsrfToken);
        using var save = await owner.SendAsync(request);
        Assert.Equal(HttpStatusCode.UnprocessableEntity, save.StatusCode);
        Assert.Equal(view.Version, (await owner.GetFromJsonAsync<EditorView>(path))!.Version);
        Assert.Equal(original, await owner.GetByteArrayAsync(path + "/download?version=" + view.Version));
    }

    [Theory]
    [InlineData(".docm", "word", "slides", "word/document.xml", "application/vnd.ms-word.document.macroEnabled.12")]
    [InlineData(".pptm", "slides", "word", "ppt/slides/slide1.xml", "application/vnd.ms-powerpoint.presentation.macroEnabled.12")]
    public async Task BrowserEditsPreserveMacroPartsAndDownloadTheOriginalFormat(string extension, string editor,
        string otherEditor, string editedPart, string mediaType)
    {
        const string ownerName = "macro-owner";
        const string editedText = "Edited in the browser";
        var actor = new CellBridgeActor(new(ownerName, ownerName, ownerName), CanCreate: true);
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(ownerName);
        using var other = await fixture.SignInAsync("macro-other", canCreate: false);
        var name = "Report" + extension.ToUpperInvariant();
        var original = InertMacroOfficePackage.Create(extension);
        var head = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync($"/shared/{name}", original, actor));
        var page = $"/{editor}/{head.ResourceId:D}";
        var path = "/api" + page;
        var word = editor == "word";

        Assert.Contains($"href=\"{page}\">Edit in browser</a>", await owner.GetStringAsync("/library"));
        Assert.Contains($"data-api-url=\"{path}\"", await owner.GetStringAsync(page));
        using var wrongEditor = await owner.GetAsync($"/api/{otherEditor}/{head.ResourceId:D}");
        Assert.Equal(HttpStatusCode.UnsupportedMediaType, wrongEditor.StatusCode);
        var versions = await owner.GetFromJsonAsync<JsonElement>(path + "/versions");
        var originalVersion = Assert.IsType<string>(versions.GetProperty("version").GetString());
        var historicalPath = path + "/versions/1";
        Assert.Equal(original, await DownloadAsync(path, originalVersion));
        Assert.Equal(original, await DownloadAsync(historicalPath, originalVersion));
        using var denied = await other.GetAsync(path + "/download?version=" + originalVersion);
        Assert.Equal(HttpStatusCode.Forbidden, denied.StatusCode);
        var token = await BrowserEditorFixture.ReadLibraryCsrfTokenAsync(owner);
        using var create = await SendAsync("/api/documents", new { name = "Blank" + extension, type = extension[1..] }, token);
        Assert.Equal(HttpStatusCode.BadRequest, create.StatusCode);

        var initial = Assert.IsType<EditorView>(await owner.GetFromJsonAsync<EditorView>(path));
        Assert.Equal(name, initial.Name);
        Assert.Equal(originalVersion, initial.Version);
        Assert.True(initial.CanEdit);
        AssertOriginal(initial);
        object location = word ? new { anchor = 0, head = 0 } : new { slide = 0 };
        using var presence = await SendAsync(path + "/presence", new { initial.PresenceScope, initial.Version, location },
            initial.CsrfToken);
        presence.EnsureSuccessStatusCode();

        var edit = ContentEdit(initial, word, editedText);
        using var save = await SendAsync(path, edit, initial.CsrfToken);
        Assert.True(save.IsSuccessStatusCode, await save.Content.ReadAsStringAsync());
        var saved = Assert.IsType<EditorView>(await save.Content.ReadFromJsonAsync<EditorView>());
        Assert.NotEqual(initial.Version, saved.Version);
        var current = Assert.IsType<EditorView>(await owner.GetFromJsonAsync<EditorView>(path));
        Assert.Equal(saved.Version, current.Version);
        var text = word
            ? Assert.Single(Assert.Single(current.Paragraphs!).Runs).Text
            : Assert.Single(Assert.Single(Assert.Single(current.Deck!.Slides).Shapes, shape => shape.Id > 0).Paragraphs).Text;
        Assert.Equal(editedText, text);

        using var staleSave = await SendAsync(path, edit, initial.CsrfToken);
        Assert.Equal(HttpStatusCode.Conflict, staleSave.StatusCode);

        var historical = Assert.IsType<EditorView>(await owner.GetFromJsonAsync<EditorView>(historicalPath));
        Assert.False(historical.CanEdit);
        Assert.Equal(initial.Version, historical.Version);
        AssertOriginal(historical);
        Assert.Equal(original, await DownloadAsync(historicalPath, initial.Version));

        var before = InertMacroOfficePackage.ReadParts(original);
        var after = InertMacroOfficePackage.ReadParts(await DownloadAsync(path, saved.Version));
        Assert.Equal(before.Keys.Order(), after.Keys.Order());
        foreach (var (part, bytes) in before)
            if (part != editedPart) Assert.Equal(bytes, after[part]);
        using var edited = new MemoryStream(after[editedPart]);
        var xml = XDocument.Load(edited);
        Assert.Contains(xml.Descendants(), element => element.Name.LocalName == "t" && element.Value == editedText);

        void AssertOriginal(EditorView view)
        {
            if (word)
                Assert.Equal("Hello from CellBridge!", Assert.Single(Assert.Single(view.Paragraphs!).Runs).Text.TrimEnd(' '));
            else
                Assert.DoesNotContain(Assert.Single(view.Deck!.Slides).Shapes.SelectMany(shape => shape.Paragraphs),
                    paragraph => paragraph.Text.Length > 0);
        }

        async Task<HttpResponseMessage> SendAsync(string route, object body, string csrfToken)
        {
            using var request = new HttpRequestMessage(HttpMethod.Post, route) { Content = JsonContent.Create(body) };
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, csrfToken);
            return await owner.SendAsync(request);
        }

        async Task<byte[]> DownloadAsync(string route, string version)
        {
            using var download = await owner.GetAsync(route + "/download?version=" + version);
            download.EnsureSuccessStatusCode();
            Assert.Equal(mediaType, download.Content.Headers.ContentType?.MediaType);
            Assert.Equal("attachment", download.Content.Headers.ContentDisposition?.DispositionType);
            Assert.Equal(name, download.Content.Headers.ContentDisposition?.FileNameStar);
            Assert.Equal("nosniff", Assert.Single(download.Headers.GetValues("X-Content-Type-Options")));
            return await download.Content.ReadAsByteArrayAsync();
        }
    }

    private static object ContentEdit(EditorView view, bool word, string text)
    {
        if (!word) return new SlidesSave(view.Version, new("insertShape", 0, Type: "textBox", Text: text));
        var paragraph = Assert.Single(view.Paragraphs!);
        var run = Assert.Single(paragraph.Runs);
        return new WordSave(view.Version, [paragraph with { Runs = [run with { Text = text }] }]);
    }

    private sealed record EditorView(string Name, string Version, string CsrfToken, bool CanEdit, string? PresenceScope,
        BrowserParagraph[]? Paragraphs, BrowserDeck? Deck);

    private sealed record WordSave(string Version, BrowserParagraph[] Paragraphs);

    private sealed record SlidesSave(string Version, BrowserSlideEdit Edit);
}
