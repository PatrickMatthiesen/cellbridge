using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using S = DocumentFormat.OpenXml.Spreadsheet;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserFormattingIntegrationTests
{
    private const string Owner = "owner";

    [Fact]
    public async Task ExcelFormatOnlySavePreservesTheExistingFormulaAndValues()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        const string name = "/shared/Formatting.xlsx";
        var id = await SeedAsync(fixture, name, CreateWorkbook());
        var path = $"/api/workbooks/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);

        var format = new { bold = true, numberFormat = "percent" };
        using var response = await PostAsync(owner, path, initial, new
        {
            version = Version(initial),
            changes = new[]
            {
                new { sheet = "Sheet1", address = "A1", value = "", formatOnly = true, format },
                new { sheet = "Sheet1", address = "B1", value = "", formatOnly = true, format },
            },
        });
        var saved = await ReadSavedAsync(response, initial);
        var reopened = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.Equal(Version(saved), Version(reopened));
        foreach (var view in new[] { saved, reopened })
        {
            var sheet = Assert.Single(view.GetProperty("sheets").EnumerateArray());
            var shared = Assert.Single(sheet.GetProperty("cellFormats").EnumerateArray());
            Assert.True(shared.GetProperty("bold").GetBoolean());
            Assert.Equal("percent", shared.GetProperty("numberFormat").GetString());
            Assert.Collection(sheet.GetProperty("cells").EnumerateArray(),
                cell => AssertCell(cell, "A1", "0.25", null),
                cell => AssertCell(cell, "B1", "0.5", "=A1*2"));
        }

        using var stream = await DownloadAsync(owner, $"{name}?download=true");
        using var document = SpreadsheetDocument.Open(stream, isEditable: false);
        var workbook = document.WorkbookPart!;
        var styles = Assert.IsType<S.Stylesheet>(workbook.WorkbookStylesPart?.Stylesheet);
        var worksheet = Assert.IsType<S.Worksheet>(Assert.Single(workbook.WorksheetParts).Worksheet);
        Assert.Collection(worksheet.Descendants<S.Cell>(),
            cell => AssertWorkbookCell(cell, styles, "A1", "0.25", null),
            cell => AssertWorkbookCell(cell, styles, "B1", "0.5", "A1*2"));
    }

    [Fact]
    public async Task ExcelInvalidFormatOnlySaveDoesNotReportFormulaValidation()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "InvalidFormatting.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);

        using var response = await PostAsync(owner, path, initial, new
        {
            version = Version(initial),
            changes = new[]
            {
                new
                {
                    sheet = "Sheet1", address = "A1", value = "", formula = true, formatOnly = true,
                    format = new { numberFormat = "invalid" },
                },
            },
        });
        Assert.Equal(HttpStatusCode.UnprocessableEntity, response.StatusCode);
        var error = await response.Content.ReadFromJsonAsync<JsonElement>();
        var message = error.GetProperty("error").GetString();
        Assert.False(string.IsNullOrWhiteSpace(message));
        Assert.DoesNotContain("formula", message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(Version(initial), Version(await owner.GetFromJsonAsync<JsonElement>(path)));
    }

    [Fact]
    public async Task WordSavesLineSpacingAndRunHighlightWithoutChangingText()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        const string text = "Meeting notes";
        using var source = new MemoryStream();
        source.Write(OfficeDocumentTemplates.CreateWordDocument());
        source.Position = 0;
        using (var document = WordprocessingDocument.Open(source, isEditable: true))
        {
            var body = Assert.IsType<W.Body>(document.MainDocumentPart?.Document?.Body);
            var paragraph = Assert.Single(body.Elements<W.Paragraph>());
            paragraph.Append(new W.Run(new W.Text(text)));
        }

        const string name = "/shared/Formatting.docx";
        var id = await SeedAsync(fixture, name, source.ToArray());
        var path = $"/api/word/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var original = Assert.Single(initial.GetProperty("paragraphs").EnumerateArray());
        var run = Assert.Single(original.GetProperty("runs").EnumerateArray());

        using var response = await PostAsync(owner, path, initial, new
        {
            version = Version(initial),
            paragraphs = new[]
            {
                new
                {
                    source = original.GetProperty("source"),
                    style = original.GetProperty("style"),
                    align = original.GetProperty("align"),
                    lineSpacing = 1.5,
                    runs = new[] { new { text, sourceRun = run.GetProperty("sourceRun"), highlight = "yellow" } },
                },
            },
        });
        var saved = await ReadSavedAsync(response, initial);
        var reopened = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.Equal(Version(saved), Version(reopened));
        var paragraphView = Assert.Single(reopened.GetProperty("paragraphs").EnumerateArray());
        Assert.Equal(1.5, paragraphView.GetProperty("lineSpacing").GetDouble());
        var runView = Assert.Single(paragraphView.GetProperty("runs").EnumerateArray());
        Assert.Equal(text, runView.GetProperty("text").GetString());
        Assert.Equal("yellow", runView.GetProperty("highlight").GetString());

        using var stream = await DownloadAsync(owner, $"{name}?download=true");
        using var downloaded = WordprocessingDocument.Open(stream, isEditable: false);
        var savedBody = Assert.IsType<W.Body>(downloaded.MainDocumentPart?.Document?.Body);
        var savedParagraph = Assert.Single(savedBody.Elements<W.Paragraph>());
        var spacing = Assert.IsType<W.SpacingBetweenLines>(savedParagraph.ParagraphProperties?.SpacingBetweenLines);
        Assert.Equal("360", spacing.Line?.Value);
        Assert.Equal(W.LineSpacingRuleValues.Auto, spacing.LineRule?.Value);
        var savedRun = Assert.Single(savedParagraph.Elements<W.Run>());
        Assert.Equal(text, savedRun.InnerText);
        Assert.Equal(W.HighlightColorValues.Yellow, savedRun.RunProperties?.Highlight?.Val?.Value);
    }

    [Fact]
    public async Task PowerPointSavesFormattingWithUnchangedTextAndRejectsAStaleSave()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Formatting.pptx", "pptx");
        var path = $"/api/slides/{id:D}";
        var blank = await owner.GetFromJsonAsync<JsonElement>(path);
        const string text = "Review agenda";
        using var inserted = await PostAsync(owner, path, blank, new
        {
            version = Version(blank),
            changes = new[] { new { slide = 0, shape = -2, paragraph = 0, text } },
        });
        var initial = await ReadSavedAsync(inserted, blank);
        var shapeId = Assert.Single(SlideShapes(initial), shape => shape.GetProperty("role").GetInt32() == -2)
            .GetProperty("id").GetInt32();
        Assert.True(shapeId > 0);

        var change = new { slide = 0, shape = shapeId, paragraph = 0, text, format = new { bold = true, align = "center", fontSize = 24 } };
        using var response = await PostAsync(owner, path, initial, new
        {
            version = Version(initial),
            changes = new[] { change },
        });
        var saved = await ReadSavedAsync(response, initial);
        var staleChange = change with { format = new { bold = false, align = "left", fontSize = 18 } };
        using var stale = await PostAsync(owner, path, initial, new
        {
            version = Version(initial),
            changes = new[] { staleChange },
        });
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);

        var reopened = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.Equal(Version(saved), Version(reopened));
        var shape = Assert.Single(SlideShapes(reopened), shape => shape.GetProperty("id").GetInt32() == shapeId);
        var paragraph = Assert.Single(shape.GetProperty("paragraphs").EnumerateArray());
        Assert.Equal(text, paragraph.GetProperty("text").GetString());
        var format = paragraph.GetProperty("format");
        Assert.True(format.GetProperty("bold").GetBoolean());
        Assert.Equal("center", format.GetProperty("align").GetString());
        Assert.Equal(24, format.GetProperty("fontSize").GetDouble());

        using var stream = await DownloadAsync(owner, download);
        using var document = PresentationDocument.Open(stream, isEditable: false);
        var slide = Assert.IsType<P.Slide>(Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide);
        var savedParagraph = Assert.Single(slide.Descendants<A.Paragraph>());
        var run = Assert.Single(savedParagraph.Elements<A.Run>());
        Assert.Equal(text, run.Text?.Text);
        Assert.Equal(A.TextAlignmentTypeValues.Center, savedParagraph.ParagraphProperties?.Alignment?.Value);
        var defaults = savedParagraph.ParagraphProperties?.GetFirstChild<A.DefaultRunProperties>();
        Assert.True(run.RunProperties?.Bold?.Value ?? defaults?.Bold?.Value);
        Assert.Equal(2400, run.RunProperties?.FontSize?.Value ?? defaults?.FontSize?.Value);
    }

    private static byte[] CreateWorkbook()
    {
        using var stream = new MemoryStream();
        stream.Write(OfficeDocumentTemplates.CreateExcelWorkbook());
        stream.Position = 0;
        using (var document = SpreadsheetDocument.Open(stream, isEditable: true))
        {
            var sheet = Assert.IsType<S.Worksheet>(Assert.Single(document.WorkbookPart!.WorksheetParts).Worksheet);
            sheet.GetFirstChild<S.SheetData>()!.Append(new S.Row(
                new S.Cell { CellReference = "A1", CellValue = new S.CellValue("0.25") },
                new S.Cell { CellReference = "B1", CellFormula = new S.CellFormula("A1*2"), CellValue = new S.CellValue("0.5") })
                { RowIndex = 1U });
        }
        return stream.ToArray();
    }

    private static void AssertCell(JsonElement cell, string address, string value, string? formula)
    {
        Assert.Equal(address, cell.GetProperty("address").GetString());
        Assert.Equal(value, cell.GetProperty("value").GetString());
        Assert.Equal(formula, cell.GetProperty("formula").GetString());
        Assert.Equal(0, cell.GetProperty("format").GetInt32());
    }

    private static void AssertWorkbookCell(S.Cell cell, S.Stylesheet styles, string address, string value, string? formula)
    {
        Assert.Equal(address, cell.CellReference?.Value);
        Assert.Equal(value, cell.CellValue?.Text);
        Assert.Equal(formula, cell.CellFormula?.Text);
        Assert.NotNull(cell.StyleIndex);
        var format = styles.CellFormats!.Elements<S.CellFormat>().ElementAt((int)cell.StyleIndex.Value);
        Assert.NotNull(format.FontId);
        var font = styles.Fonts!.Elements<S.Font>().ElementAt((int)format.FontId.Value);
        Assert.True(font.Bold is { } bold && bold.Val?.Value != false);
        Assert.NotNull(format.NumberFormatId);
        var numberFormatId = format.NumberFormatId.Value;
        if (numberFormatId is not (9 or 10))
        {
            var numberFormat = Assert.Single(styles.NumberingFormats!.Elements<S.NumberingFormat>(),
                entry => entry.NumberFormatId?.Value == numberFormatId);
            Assert.Contains('%', numberFormat.FormatCode?.Value ?? "");
        }
    }

    private static JsonElement.ArrayEnumerator SlideShapes(JsonElement view) =>
        Assert.Single(view.GetProperty("deck").GetProperty("slides").EnumerateArray()).GetProperty("shapes").EnumerateArray();

    private static async Task<Guid> SeedAsync(BrowserEditorFixture fixture, string path, byte[] package)
    {
        var created = await fixture.Service.CreateAsync(path, package, new CellBridgeActor(new(Owner, Owner, Owner), CanCreate: true));
        Assert.NotNull(created);
        return created.ResourceId;
    }

    private static string? Version(JsonElement view) => view.GetProperty("version").GetString();

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, string path, JsonElement view, object payload)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(payload) };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, view.GetProperty("csrfToken").GetString());
        return await client.SendAsync(request);
    }

    private static async Task<JsonElement> ReadSavedAsync(HttpResponseMessage response, JsonElement initial)
    {
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var saved = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.NotEqual(Version(initial), Version(saved));
        return saved;
    }

    private static async Task<MemoryStream> DownloadAsync(HttpClient client, string path)
    {
        using var response = await client.GetAsync(path);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal("attachment", response.Content.Headers.ContentDisposition?.DispositionType);
        return new MemoryStream(await response.Content.ReadAsByteArrayAsync());
    }
}
