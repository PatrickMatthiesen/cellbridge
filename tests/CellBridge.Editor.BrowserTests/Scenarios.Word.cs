using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Playwright;
using Blip = DocumentFormat.OpenXml.Drawing.Blip;
using DocProperties = DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties;
using static Microsoft.Playwright.Assertions;

namespace CellBridge.Editor.BrowserTests;

internal static partial class Scenarios
{
    private const string WordPrefix = "Keep first ";
    private const string WordFirstDeletion = "old";
    private const string WordSecondDeletion = "prior";
    private const string WordSuffix = " right";
    private const string WordReplacement = "new";
    private const string WordAnchor = "Quarterly notes";
    private const string WordCellText = "Retained table entry";
    private const string WordPictureAlt = "Three colored bands";
    private const string WordPicturePng =
        "iVBORw0KGgoAAAANSUhEUgAAAEAAAAAwCAIAAAAuKetIAAAAaElEQVR4nO3PQQmAABAAQSuZx0D+rWAIw9jAEGIIH8PBwgbYWdZtH93CDwLogwD6IIA+CKAPAuiDAPoggD74C7ifd3QBdAF0AXQBdAF0AXQBdPMBx3WOLoAugC6ALoAugC6ALoBuPOADgqoJWkLbQTkAAAAASUVORK5CYII=";

    internal static async Task WordAsync(IPage page)
    {
        var editor = page.GetByRole(AriaRole.Textbox, new() { Name = "Document text", Exact = true });
        var dialog = page.Locator("#object-dialog");
        var table = editor.Locator("table.word-table");
        var cells = table.Locator("[data-word-cell]");
        var firstCellText = cells.Locator("[data-object-edit='text']").First;
        var anchor = editor.GetByText(WordAnchor, new() { Exact = true });

        await SaveAsync(page, async () =>
        {
            await editor.Locator(":scope > p").ClickAsync();
            await page.Keyboard.InsertTextAsync(WordPrefix + WordFirstDeletion);
            await page.Keyboard.PressAsync("Enter");
            await page.Keyboard.InsertTextAsync(WordSecondDeletion + WordSuffix);
            await page.Keyboard.PressAsync("Enter");
            await page.Keyboard.InsertTextAsync(WordAnchor);
            await page.Keyboard.PressAsync("ControlOrMeta+s");
        });
        await Expect(page.Locator("#save-status")).ToHaveAttributeAsync("data-state", "saved");

        await anchor.ClickAsync();
        await page.GetByRole(AriaRole.Button, new() { Name = "Insert table", Exact = true }).ClickAsync();
        await dialog.GetByLabel("Rows").FillAsync("2");
        await dialog.GetByLabel("Columns").FillAsync("2");
        await SaveAsync(page, () => dialog.GetByRole(AriaRole.Button, new() { Name = "Insert", Exact = true }).ClickAsync());
        await Expect(dialog).ToBeHiddenAsync();
        await Expect(cells).ToHaveCountAsync(4);

        await firstCellText.ClickAsync();
        await dialog.GetByLabel("Paragraph text").FillAsync(WordCellText);
        await SaveAsync(page, () => dialog.GetByRole(AriaRole.Button, new() { Name = "Apply", Exact = true }).ClickAsync());
        await Expect(dialog).ToBeHiddenAsync();
        await Expect(firstCellText).ToHaveTextAsync(WordCellText);

        await InsertBeforeAsync("rowBefore", 6);
        await InsertBeforeAsync("columnBefore", 9);

        await anchor.ClickAsync();
        await page.GetByRole(AriaRole.Button, new() { Name = "Insert picture", Exact = true }).ClickAsync();
        await dialog.GetByLabel("Picture file").SetInputFilesAsync(new FilePayload
        {
            Name = "bands.png",
            MimeType = "image/png",
            Buffer = Convert.FromBase64String(WordPicturePng)
        });
        await dialog.Locator("#word-picture-alt").FillAsync(WordPictureAlt);
        await SaveAsync(page, () => dialog.GetByRole(AriaRole.Button, new() { Name = "Insert", Exact = true }).ClickAsync());
        await Expect(dialog).ToBeHiddenAsync();

        await page.GetByLabel("Document mode").SelectOptionAsync("suggesting");
        await Expect(page.Locator("body")).ToHaveAttributeAsync("data-mode", "suggesting");
        await editor.GetByText(WordSecondDeletion + WordSuffix, new() { Exact = true }).ClickAsync();
        await page.Keyboard.PressAsync("End");
        for (var i = 0; i < WordSuffix.Length; i++)
            await page.Keyboard.PressAsync("ArrowLeft");
        for (var i = 0; i < WordSecondDeletion.Length + 1 + WordFirstDeletion.Length; i++)
            await page.Keyboard.PressAsync("Shift+ArrowLeft");
        await page.Keyboard.PressAsync("Backspace");
        await page.Keyboard.InsertTextAsync(WordReplacement);
        await Expect(editor.Locator(".suggest-insert")).ToHaveTextAsync(WordReplacement);
        var submit = page.GetByRole(AriaRole.Button, new() { Name = "Submit suggestion", Exact = true });
        await SaveAsync(page, () => submit.ClickAsync());
        await Expect(page.Locator("#review-status")).ToHaveTextAsync("Review saved.");

        await ReloadAsync(page);
        await Expect(cells).ToHaveCountAsync(9);
        await Expect(table.Locator("[data-word-cell][data-row='1'][data-column='1']")).ToHaveTextAsync(WordCellText);
        await Expect(editor.Locator($"img[alt='{WordPictureAlt}']")).ToBeVisibleAsync();

        if (!await page.Locator("#review-panel").IsVisibleAsync())
            await page.Locator("#review-toggle").ClickAsync();
        var review = page.Locator("#review-items");
        await Expect(review.Locator("[data-kind='paragraphDelete']")).ToBeVisibleAsync();
        await Expect(review.Locator("[data-kind='insert'] > p")).ToHaveTextAsync(WordReplacement);
        await Expect(review.Locator("[data-kind='delete'] > p"))
            .ToHaveTextAsync(new[] { WordFirstDeletion, WordSecondDeletion });

        async Task InsertBeforeAsync(string action, int expectedCells)
        {
            await firstCellText.ClickAsync();
            await dialog.GetByRole(AriaRole.Button, new() { Name = "Table layout", Exact = true }).ClickAsync();
            await dialog.Locator("#word-table-action").SelectOptionAsync(action);
            await SaveAsync(page, () => dialog.GetByRole(AriaRole.Button, new() { Name = "Apply", Exact = true }).ClickAsync());
            await Expect(dialog).ToBeHiddenAsync();
            await Expect(cells).ToHaveCountAsync(expectedCells);
        }
    }

    internal static void CheckWord(WordprocessingDocument document)
    {
        var main = document.MainDocumentPart ?? throw new InvalidDataException("The DOCX has no main document part.");
        var body = main.Document?.Body ?? throw new InvalidDataException("The DOCX has no document body.");
        var table = body.Elements<Table>().Single();
        var rows = table.Elements<TableRow>().Select(row => row.Elements<TableCell>().ToArray()).ToArray();
        if (table.GetFirstChild<TableGrid>()?.Elements<GridColumn>().Count() != 3 ||
            rows.Length != 3 || rows.Any(row => row.Length != 3) || TextOf(rows[1][1]) != WordCellText)
            throw new InvalidDataException("The DOCX did not preserve the edited cell at row 2, column 2 of the 3-by-3 table.");

        var drawing = body.Descendants<Drawing>().Single();
        var picture = drawing.Descendants<DocProperties>().Single();
        var relationshipId = drawing.Descendants<Blip>().Single().Embed?.Value;
        if (picture.Description?.Value != WordPictureAlt || relationshipId is null ||
            main.GetPartById(relationshipId) is not ImagePart image || image.ContentType != "image/png")
            throw new InvalidDataException("The DOCX did not embed a PNG with the expected alternative text.");
        using var imageStream = image.GetStream(FileMode.Open, FileAccess.Read);
        using var imageBytes = new MemoryStream();
        imageStream.CopyTo(imageBytes);
        if (!imageBytes.ToArray().AsSpan().SequenceEqual(Convert.FromBase64String(WordPicturePng)))
            throw new InvalidDataException("The DOCX embedded PNG differs from the uploaded file.");

        var paragraphs = body.Elements<Paragraph>().ToArray();
        if (paragraphs.Length < 3 || TextOf(paragraphs[0]) != WordPrefix + WordReplacement ||
            TextOf(paragraphs[1]) != WordSuffix || TextOf(paragraphs[2]) != WordAnchor ||
            TextOf(paragraphs[0].Elements<InsertedRun>().Single()) != WordReplacement ||
            DeletedTextOf(paragraphs[0]) != WordFirstDeletion || DeletedTextOf(paragraphs[1]) != WordSecondDeletion ||
            paragraphs[0].ParagraphProperties?.GetFirstChild<ParagraphMarkRunProperties>()?.GetFirstChild<Deleted>() is null)
            throw new InvalidDataException("The DOCX did not preserve the text changes and deleted paragraph break as tracked revisions.");

        static string TextOf(DocumentFormat.OpenXml.OpenXmlElement element) =>
            string.Concat(element.Descendants<Text>().Select(text => text.Text));

        static string DeletedTextOf(Paragraph paragraph) =>
            string.Concat(paragraph.Elements<DeletedRun>().SelectMany(run => run.Descendants<DeletedText>())
                .Select(text => text.Text));
    }
}
