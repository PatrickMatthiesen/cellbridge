using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace CellBridge.WebDemo.Tests;

public sealed class WordTableEditTests
{
    private const string Owner = "table-edit-owner";
    private const string DocumentPath = "/shared/Table.docx";
    private const string DownloadPath = DocumentPath + "?download=true";
    private const string OriginalText = "Original value";
    private const string EditedText = "Updated value";

    [Fact]
    public async Task WordObjectEditPersistsTextInTheSelectedTableParagraph()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var path = await SeedAsync(fixture, CreateDocument());
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var paragraph = TableParagraph(initial);
        Assert.Equal(OriginalText, ParagraphText(paragraph));
        Assert.True(paragraph.GetProperty("canEditText").GetBoolean());
        var objectEdit = new
        {
            source = TableSource(initial),
            tableParagraph = paragraph.GetProperty("tableParagraph").GetInt32(),
            text = EditedText,
        };
        Assert.Equal(1, objectEdit.source);
        Assert.Equal(2, objectEdit.tableParagraph);

        using var save = await PostAsync(owner, path, initial, new { version = initial.GetProperty("version"), objectEdit });
        Assert.Equal(HttpStatusCode.OK, save.StatusCode);
        var saved = await save.Content.ReadFromJsonAsync<JsonElement>();
        var version = saved.GetProperty("version").GetString();
        Assert.NotEqual(initial.GetProperty("version").GetString(), version);
        Assert.Equal(EditedText, ParagraphText(TableParagraph(saved)));

        var reopened = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.Equal(version, reopened.GetProperty("version").GetString());
        Assert.Equal(EditedText, ParagraphText(TableParagraph(reopened)));
        using var bytes = new MemoryStream(await owner.GetByteArrayAsync(DownloadPath));
        using var document = WordprocessingDocument.Open(bytes, isEditable: false);
        var body = Assert.IsType<Body>(document.MainDocumentPart?.Document?.Body);
        Assert.Equal("Table notes", Assert.Single(body.Elements<Paragraph>()).InnerText);
        var row = Assert.Single(Assert.Single(body.Elements<Table>()).Elements<TableRow>());
        Assert.Collection(row.Elements<TableCell>(),
            first => Assert.Equal("Label", Assert.Single(first.Elements<Paragraph>()).InnerText),
            second => Assert.Collection(second.Elements<Paragraph>(),
                first => Assert.Equal("Description", first.InnerText),
                target => Assert.Equal(EditedText, target.InnerText)));
    }

    [Fact]
    public async Task WordEndpointInsertsAndSavesANestedTable()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var path = await SeedAsync(fixture, CreateDocument());
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var source = TableSource(initial);
        using var insertion = await PostAsync(owner, path, initial, new
        {
            version = initial.GetProperty("version"),
            tableEdit = new { kind = "insertNested", source, row = 0, column = 1, rows = 1, columns = 1 }
        });
        Assert.Equal(HttpStatusCode.OK, insertion.StatusCode);
        var inserted = await insertion.Content.ReadFromJsonAsync<JsonElement>();
        var nested = inserted.GetProperty("layout").GetProperty("blocks")[source].GetProperty("table")
            .GetProperty("rows")[0].GetProperty("cells")[1].GetProperty("nestedTables")[0].GetProperty("table");
        var tableIndex = nested.GetProperty("tableIndex").GetInt32();
        var tableParagraph = nested.GetProperty("rows")[0].GetProperty("cells")[0]
            .GetProperty("paragraphs")[0].GetProperty("tableParagraph").GetInt32();
        using var text = await PostAsync(owner, path, inserted, new
        {
            version = inserted.GetProperty("version"),
            objectEdit = new { source, tableParagraph, text = "Nested text" }
        });
        Assert.Equal(HttpStatusCode.OK, text.StatusCode);
        var edited = await text.Content.ReadFromJsonAsync<JsonElement>();
        using var structure = await PostAsync(owner, path, edited, new
        {
            version = edited.GetProperty("version"),
            tableEdit = new { kind = "insertRow", source, tableIndex, row = 1 }
        });
        Assert.Equal(HttpStatusCode.OK, structure.StatusCode);
        var structured = await structure.Content.ReadFromJsonAsync<JsonElement>();
        using var padding = await PostAsync(owner, path, structured, new
        {
            version = structured.GetProperty("version"),
            tableEdit = new { kind = "cellPadding", source, tableIndex, size = 8.25 }
        });
        Assert.Equal(HttpStatusCode.OK, padding.StatusCode);
        var padded = await padding.Content.ReadFromJsonAsync<JsonElement>();
        var paddedTable = padded.GetProperty("layout").GetProperty("blocks")[source].GetProperty("table")
            .GetProperty("rows")[0].GetProperty("cells")[1].GetProperty("nestedTables")[0].GetProperty("table");
        Assert.Equal(165, paddedTable.GetProperty("rows")[0].GetProperty("cells")[0].GetProperty("padding")
            .GetProperty("right").GetInt32());

        using var bytes = new MemoryStream(await owner.GetByteArrayAsync(DownloadPath));
        using var document = WordprocessingDocument.Open(bytes, isEditable: false);
        var body = Assert.IsType<Body>(document.MainDocumentPart?.Document?.Body);
        var outer = Assert.Single(body.Elements<Table>());
        var parent = Assert.Single(outer.Elements<TableRow>()).Elements<TableCell>().Last();
        Assert.Equal(["Description", OriginalText, ""], parent.Elements<Paragraph>().Select(p => p.InnerText));
        var inner = Assert.Single(parent.Elements<Table>());
        Assert.Equal(["Nested text", ""], inner.Elements<TableRow>().Select(row => row.InnerText));
        var margins = Assert.IsType<TableCellMarginDefault>(inner.GetFirstChild<TableProperties>()?.GetFirstChild<TableCellMarginDefault>());
        Assert.Equal(4, margins.ChildElements.Count);
        Assert.All(margins.ChildElements, side => Assert.Equal("165", side.GetAttribute("w", side.NamespaceUri).Value));
        Assert.Null(outer.GetFirstChild<TableProperties>()?.GetFirstChild<TableCellMarginDefault>());
    }

    [Fact]
    public async Task WordObjectEditRejectsRequestsThatAlsoIncludeParagraphsOrReview()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var original = CreateDocument();
        var path = await SeedAsync(fixture, original);
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var paragraph = TableParagraph(initial);
        var version = initial.GetProperty("version");
        var paragraphs = initial.GetProperty("paragraphs");
        var review = new { kind = "suggest", source = 0, text = "Updated table notes" };
        var objectEdit = new
        {
            source = TableSource(initial),
            tableParagraph = paragraph.GetProperty("tableParagraph"),
            text = EditedText,
        };
        object[] requests =
        [
            new { version, paragraphs, objectEdit },
            new { version, review, objectEdit },
            new { version, paragraphs, review, objectEdit },
        ];

        foreach (var request in requests)
        {
            using var response = await PostAsync(owner, path, initial, request);
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        }

        var reopened = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.Equal(version.GetString(), reopened.GetProperty("version").GetString());
        Assert.Equal(OriginalText, ParagraphText(TableParagraph(reopened)));
        Assert.Equal(original, await owner.GetByteArrayAsync(DownloadPath));
    }

    private static int TableSource(JsonElement view) =>
        view.GetProperty("paragraphs")[1].GetProperty("source").GetInt32();

    private static JsonElement TableParagraph(JsonElement view) =>
        view.GetProperty("layout").GetProperty("blocks")[TableSource(view)].GetProperty("table").GetProperty("rows")[0]
            .GetProperty("cells")[1].GetProperty("paragraphs")[1];

    private static string? ParagraphText(JsonElement paragraph) =>
        Assert.Single(paragraph.GetProperty("runs").EnumerateArray()).GetProperty("text").GetString();

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, string path, JsonElement view, object edit)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(edit) };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, view.GetProperty("csrfToken").GetString());
        return await client.SendAsync(request);
    }

    private static async Task<string> SeedAsync(BrowserEditorFixture fixture, byte[] bytes)
    {
        var owner = new CellBridgeActor(new(Owner, Owner, Owner), CanCreate: true);
        var document = await fixture.Service.CreateAsync(DocumentPath, bytes, owner);
        Assert.NotNull(document);
        return $"/api/word/{document.ResourceId:D}";
    }

    private static byte[] CreateDocument()
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new Document(new Body(
                TextParagraph("Table notes"),
                new Table(
                    new TableProperties(),
                    new TableGrid(new GridColumn { Width = "2400" }, new GridColumn { Width = "4800" }),
                    new TableRow(
                        new TableCell(TextParagraph("Label")),
                        new TableCell(TextParagraph("Description"), TextParagraph(OriginalText))))));
        }
        return stream.ToArray();

        static Paragraph TextParagraph(string text) => new(new Run(new Text(text)));
    }
}
