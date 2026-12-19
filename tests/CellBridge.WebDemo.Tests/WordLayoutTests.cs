using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace CellBridge.WebDemo.Tests;

public sealed class WordLayoutTests
{
    [Fact]
    public async Task WordReadViewProjectsPageLayoutAndUnchangedSavePreservesThePackage()
    {
        const string owner = "layout-owner";
        const string path = "/shared/Layout.docx";
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var client = await fixture.SignInAsync(owner);
        var original = CreateDocument();
        var actor = new CellBridgeActor(new(owner, owner, owner)) { CanCreate = true };
        var document = await fixture.Service.CreateAsync(path, original, actor);
        Assert.NotNull(document);
        var api = $"/api/word/{document.ResourceId:D}";

        var view = await client.GetFromJsonAsync<JsonElement>(api);
        var layout = view.GetProperty("layout");
        var page = layout.GetProperty("page");
        Assert.Equal(595.3, page.GetProperty("width").GetDouble());
        Assert.Equal(841.9, page.GetProperty("height").GetDouble());
        Assert.Equal(54, page.GetProperty("top").GetDouble());
        Assert.Equal(63, page.GetProperty("right").GetDouble());
        Assert.Equal(72, page.GetProperty("bottom").GetDouble());
        Assert.Equal(81, page.GetProperty("left").GetDouble());
        Assert.Equal(24, page.GetProperty("headerDistance").GetDouble());
        Assert.Equal(30, page.GetProperty("footerDistance").GetDouble());
        Assert.Equal("Project notes", Assert.Single(page.GetProperty("header").EnumerateArray()).GetProperty("text").GetString());
        Assert.Equal("Internal draft", Assert.Single(page.GetProperty("footer").EnumerateArray()).GetProperty("text").GetString());
        Assert.Collection(layout.GetProperty("blocks").EnumerateArray(),
            first => Assert.False(first.GetProperty("paragraph").GetProperty("breakBefore").GetBoolean()),
            second => Assert.True(second.GetProperty("paragraph").GetProperty("breakBefore").GetBoolean()));

        using var save = new HttpRequestMessage(HttpMethod.Post, api)
        {
            Content = JsonContent.Create(new
            {
                version = view.GetProperty("version"),
                paragraphs = view.GetProperty("paragraphs"),
            }),
        };
        save.Headers.Add(AuthenticationServices.AntiforgeryHeader, view.GetProperty("csrfToken").GetString());
        using var response = await client.SendAsync(save);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);

        Assert.Equal(original, await client.GetByteArrayAsync($"{path}?download=true"));
    }

    private static byte[] CreateDocument()
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            var header = main.AddNewPart<HeaderPart>();
            header.Header = new Header(new Paragraph(
                new Run(new Text("Project notes")),
                new Run(new RunProperties(new Vanish()), new Text("Hidden reference"))));
            var footer = main.AddNewPart<FooterPart>();
            footer.Footer = new Footer(new Paragraph(new Run(new Text("Internal draft"))));
            main.Document = new Document(new Body(
                new Paragraph(new ParagraphProperties(new SpacingBetweenLines { Before = "120" }),
                    new Run(new Text("First body paragraph"))),
                new Paragraph(new ParagraphProperties(new PageBreakBefore()), new Run(new Text("Next page"))),
                new SectionProperties(
                    new HeaderReference { Id = main.GetIdOfPart(header), Type = HeaderFooterValues.Default },
                    new FooterReference { Id = main.GetIdOfPart(footer), Type = HeaderFooterValues.Default },
                    new PageSize { Width = 11906, Height = 16838 },
                    new PageMargin { Top = 1080, Right = 1260, Bottom = 1440, Left = 1620, Header = 480, Footer = 600, Gutter = 0 })));
        }
        return stream.ToArray();
    }
}
