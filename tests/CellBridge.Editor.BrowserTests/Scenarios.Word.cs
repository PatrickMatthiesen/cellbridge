using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Playwright;
using Blip = DocumentFormat.OpenXml.Drawing.Blip;
using DocProperties = DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties;
using Extent = DocumentFormat.OpenXml.Drawing.Wordprocessing.Extent;
using Extents = DocumentFormat.OpenXml.Drawing.Extents;
using Inline = DocumentFormat.OpenXml.Drawing.Wordprocessing.Inline;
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
    private const string WordComment = "Confirm the quarterly figures.";
    private const string WordPictureAlt = "Three colored bands";
    private const string WordPicturePng =
        "iVBORw0KGgoAAAANSUhEUgAAAEAAAAAwCAIAAAAuKetIAAAAaElEQVR4nO3PQQmAABAAQSuZx0D+rWAIw9jAEGIIH8PBwgbYWdZtH93CDwLogwD6IIA+CKAPAuiDAPoggD74C7ifd3QBdAF0AXQBdAF0AXQBdPMBx3WOLoAugC6ALoAugC6ALoBuPOADgqoJWkLbQTkAAAAASUVORK5CYII=";
    private const string WordReplacementPng =
        "iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAIAAAB7QOjdAAAAD0lEQVR4nGNQztxyyVEEAAjCAmiC8BN+AAAAAElFTkSuQmCC";

    internal static async Task WordAsync(IPage page)
    {
        var editor = page.GetByRole(AriaRole.Textbox, new() { Name = "Document text", Exact = true });
        var dialog = page.Locator("#object-dialog");
        var table = editor.Locator("table.word-table");
        var cells = table.Locator("[data-word-cell]");
        var firstCellText = cells.Locator("[data-object-edit='text']").First;
        var cellForm = page.Locator("#word-cell-edit");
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

        var tableLayoutTool = page.Locator("#word-table-layout");
        await anchor.ClickAsync();
        await page.Keyboard.PressAsync("End");
        await page.Keyboard.PressAsync("Shift+Home");
        await CheckToolbarFocusPreservesSelectionAsync();
        await Expect(RibbonTab(page, "Table")).ToBeHiddenAsync();
        await OpenTabAsync(page, "Insert");
        await page.Locator("#word-insert-table").ClickAsync();
        await dialog.GetByRole(AriaRole.Gridcell, new() { Name = "2 rows, 3 columns" }).PressAsync("ArrowLeft");
        await Expect(dialog.GetByRole(AriaRole.Gridcell, new() { Name = "2 rows, 2 columns" })).ToBeFocusedAsync();
        await SaveAsync(page, () => page.Keyboard.PressAsync("Enter"));
        await Expect(dialog).ToBeHiddenAsync();
        await Expect(cells).ToHaveCountAsync(4);

        var cellMenu = page.GetByRole(AriaRole.Menu, new() { Name = "Table cell", Exact = true });
        await cells.Last.PressAsync("Shift+F10");
        await Expect(cellMenu).ToBeVisibleAsync();
        await SaveAsync(page, () => cellMenu.GetByRole(AriaRole.Menuitem,
            new() { Name = "Insert row above", Exact = true }).ClickAsync());
        await Expect(dialog).ToBeHiddenAsync();
        await Expect(cells).ToHaveCountAsync(6);
        await SaveAsync(page, () => page.Locator("#undo").ClickAsync());
        await Expect(cells).ToHaveCountAsync(4);

        await firstCellText.ClickAsync();
        await cellForm.GetByLabel("Paragraph text").FillAsync(WordCellText);
        await SaveAsync(page, () => cellForm.GetByRole(AriaRole.Button, new() { Name = "Apply", Exact = true }).ClickAsync());
        await Expect(cellForm).ToBeHiddenAsync();
        await Expect(firstCellText).ToHaveTextAsync(WordCellText);

        await InsertBeforeAsync("Insert row above", 6);
        await InsertBeforeAsync("Insert column left", 9);

        await cells.First.FocusAsync();
        await OpenTabAsync(page, "Table");
        await Expect(tableLayoutTool).ToBeEnabledAsync();
        await tableLayoutTool.ClickAsync();
        await Expect(dialog).ToBeVisibleAsync();
        await Expect(dialog.GetByRole(AriaRole.Button, new() { Name = "Insert row above" })).ToBeFocusedAsync();
        var width = dialog.GetByRole(AriaRole.Button, new() { Name = "Set column width" });
        await width.ClickAsync();
        await dialog.Locator("#word-table-actions-back").ClickAsync();
        await Expect(width).ToBeFocusedAsync();
        await page.Keyboard.PressAsync("Escape");
        await Expect(dialog).ToBeHiddenAsync();

        await anchor.ClickAsync();
        await page.Keyboard.PressAsync("End");
        await Expect(RibbonTab(page, "Table")).ToBeHiddenAsync();
        await OpenTabAsync(page, "Insert");
        var picker = await page.RunAndWaitForFileChooserAsync(() => page.Locator("#word-insert-picture").ClickAsync());
        await Expect(dialog).ToBeHiddenAsync();
        await SaveAsync(page, () => picker.SetFilesAsync(new FilePayload
        {
            Name = "bands.png",
            MimeType = "image/png",
            Buffer = Convert.FromBase64String(WordPicturePng)
        }));
        await Expect(dialog).ToBeHiddenAsync();

        var picture = editor.Locator("img");
        await CheckPictureAsync(WordPicturePng);

        var pictureMenu = page.GetByRole(AriaRole.Menu, new() { Name = "Picture", Exact = true });
        await picture.ClickAsync(new() { Button = MouseButton.Right });
        await Expect(pictureMenu.GetByRole(AriaRole.Menuitem, new() { Name = "Picture properties", Exact = true })).ToBeVisibleAsync();
        await Expect(pictureMenu.GetByRole(AriaRole.Menuitem, new() { Name = "Replace picture", Exact = true })).ToBeVisibleAsync();
        await pictureMenu.GetByRole(AriaRole.Menuitem, new() { Name = "Picture properties", Exact = true }).ClickAsync();
        await Expect(pictureMenu).ToBeHiddenAsync();
        await dialog.Locator("#object-alt").FillAsync(WordPictureAlt);
        await SaveAsync(page, () => dialog.Locator("#object-apply").ClickAsync());
        await Expect(picture).ToHaveAttributeAsync("alt", WordPictureAlt);
        await Expect(picture).ToBeFocusedAsync();
        await Expect(RibbonTab(page, "Picture")).ToBeVisibleAsync();
        await OpenTabAsync(page, "Home");

        await anchor.ClickAsync();
        await page.Keyboard.PressAsync("End");
        await page.Keyboard.PressAsync("Shift+Home");
        await page.Keyboard.PressAsync("Control+Alt+m");
        var commentForm = page.Locator("#review-form");
        await Expect(commentForm.Locator("#review-context")).ToHaveTextAsync(WordAnchor);
        var comment = commentForm.GetByLabel("Add comment", new() { Exact = true });
        await comment.FillAsync(WordComment);
        await Expect(page.Locator("#review-mode")).ToHaveValueAsync("editing");
        var viewport = page.ViewportSize ?? throw new InvalidOperationException("The browser viewport is missing.");
        try
        {
            await page.SetViewportSizeAsync(640, 320);
            await page.Locator("#line-spacing").ClickAsync();
            await Expect(page.Locator("#spacing-value")).ToBeInViewportAsync(new() { Ratio = 1 });
            await Expect(page.Locator("#spacing-single")).ToBeInViewportAsync(new() { Ratio = 1 });
            await Expect(page.Locator("#spacing-style")).ToBeInViewportAsync(new() { Ratio = 1 });
            await page.Keyboard.PressAsync("Escape");
            await page.Locator("#review-close").ClickAsync();
            await Expect(page.Locator("#review-panel")).ToBeHiddenAsync();
        }
        finally
        {
            await page.SetViewportSizeAsync(viewport.Width, viewport.Height);
        }
        await page.Locator("#review-toggle").ClickAsync();
        await Expect(comment).ToHaveValueAsync(WordComment);
        await SaveAsync(page, () => commentForm.GetByRole(AriaRole.Button, new() { Name = "Submit", Exact = true }).ClickAsync());
        await Expect(commentForm).ToBeHiddenAsync();
        await Expect(page.Locator("#review-mode")).ToHaveValueAsync("editing");

        await picture.ClickAsync();
        await dialog.GetByLabel("Change picture", new() { Exact = true }).SetInputFilesAsync(new FilePayload
        {
            Name = "replacement.png",
            MimeType = "image/png",
            Buffer = Convert.FromBase64String(WordReplacementPng)
        });
        await SaveAsync(page, () => dialog.GetByRole(AriaRole.Button, new() { Name = "Apply", Exact = true }).ClickAsync());
        await Expect(dialog).ToBeHiddenAsync();
        await Expect(page.Locator("#object-edit-status")).ToHaveTextAsync("Picture replaced.");

        await page.GetByRole(AriaRole.Combobox, new() { Name = "Document mode", Exact = true })
            .SelectOptionAsync("suggesting");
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
        await Expect(picture).ToBeVisibleAsync();
        await CheckPictureAsync(WordReplacementPng);

        if (!await page.Locator("#review-panel").IsVisibleAsync())
            await page.Locator("#review-toggle").ClickAsync();
        await page.GetByLabel("Review filter", new() { Exact = true }).SelectOptionAsync("changes");
        var review = page.Locator("#review-items");
        await Expect(review.Locator("[data-kind='paragraphDelete']")).ToBeVisibleAsync();
        await Expect(review.Locator("[data-kind='insert'] > p")).ToHaveTextAsync(WordReplacement);
        await Expect(review.Locator("[data-kind='delete'] > p"))
            .ToHaveTextAsync(new[] { WordFirstDeletion, WordSecondDeletion });

        // The editor displays an authenticated URL. An exported page must work offline.
        await page.Locator("#editor-file-button").ClickAsync();
        var export = await page.RunAndWaitForDownloadAsync(() => page.Locator("#word-export-html").ClickAsync());
        await using var content = await export.CreateReadStreamAsync();
        using var reader = new StreamReader(content);
        var sources = await page.EvaluateAsync<string[]>("""
            html => Array.from(new DOMParser().parseFromString(html, 'text/html').images, img => img.getAttribute('src'))
            """, await reader.ReadToEndAsync());
        if (sources is not [var source] || source != "data:image/png;base64," + WordReplacementPng)
            throw new InvalidDataException("The HTML export did not embed the saved replacement picture.");

        async Task CheckPictureAsync(string expected)
        {
            var bytes = await picture.EvaluateAsync<string>("""
                async img => {
                    await img.decode();
                    const response = await fetch(img.src, { mode: 'same-origin' });
                    if (!response.ok || !img.src.includes('/images/')) throw new Error('Missing document picture');
                    return btoa(String.fromCharCode(...new Uint8Array(await response.arrayBuffer())));
                }
                """);
            if (bytes != expected) throw new InvalidOperationException("The saved picture bytes changed.");
        }

        async Task CheckToolbarFocusPreservesSelectionAsync()
        {
            await page.Keyboard.PressAsync("Alt+F10");
            await Expect(Toolbar(page).Locator(":focus")).ToHaveCountAsync(1);
            await page.Keyboard.PressAsync("Escape");
            await Expect(editor).ToBeFocusedAsync();
            if (await editor.EvaluateAsync<string>("el => el.ownerDocument.getSelection().toString()") != WordAnchor)
                throw new InvalidOperationException("Returning from the toolbar lost the selected Word text.");
            await page.Keyboard.PressAsync("End");
        }

        async Task InsertBeforeAsync(string action, int expectedCells)
        {
            await firstCellText.ClickAsync();
            await cellForm.GetByRole(AriaRole.Button, new() { Name = "Table layout", Exact = true }).ClickAsync();
            await Expect(table).ToBeVisibleAsync();
            await SaveAsync(page, () => dialog.GetByRole(AriaRole.Button, new() { Name = action, Exact = true }).ClickAsync());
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

        var inline = body.Descendants<Drawing>().Single().GetFirstChild<Inline>()
            ?? throw new InvalidDataException("The DOCX did not preserve the inline drawing.");
        const long widthEmus = 609600;
        const long heightEmus = 457200;
        var extent = inline.GetFirstChild<Extent>();
        var pictureExtent = inline.Descendants<Extents>().Single();
        if (extent?.Cx?.Value != widthEmus || extent?.Cy?.Value != heightEmus ||
            pictureExtent.Cx?.Value != widthEmus || pictureExtent.Cy?.Value != heightEmus)
            throw new InvalidDataException("The DOCX did not preserve the original 48 by 36 pt picture size.");

        var picture = inline.Descendants<DocProperties>().Single();
        var relationshipId = inline.Descendants<Blip>().Single().Embed?.Value;
        if (picture.Description?.Value != WordPictureAlt || relationshipId is null ||
            main.GetPartById(relationshipId) is not ImagePart image || image.ContentType != "image/png")
            throw new InvalidDataException("The DOCX did not embed a PNG with the expected alternative text.");
        using var imageStream = image.GetStream(FileMode.Open, FileAccess.Read);
        using var imageBytes = new MemoryStream();
        imageStream.CopyTo(imageBytes);
        if (!imageBytes.ToArray().AsSpan().SequenceEqual(Convert.FromBase64String(WordReplacementPng)))
            throw new InvalidDataException("The DOCX embedded PNG differs from the replacement file.");

        var paragraphs = body.Elements<Paragraph>().ToArray();
        if (paragraphs.Length < 3 || TextOf(paragraphs[0]) != WordPrefix + WordReplacement ||
            TextOf(paragraphs[1]) != WordSuffix || TextOf(paragraphs[2]) != WordAnchor ||
            TextOf(paragraphs[0].Elements<InsertedRun>().Single()) != WordReplacement ||
            DeletedTextOf(paragraphs[0]) != WordFirstDeletion || DeletedTextOf(paragraphs[1]) != WordSecondDeletion ||
            paragraphs[0].ParagraphProperties?.GetFirstChild<ParagraphMarkRunProperties>()?.GetFirstChild<Deleted>() is null)
            throw new InvalidDataException("The DOCX did not preserve the text changes and deleted paragraph break as tracked revisions.");

        var comment = main.WordprocessingCommentsPart?.Comments?.Elements<Comment>().SingleOrDefault();
        var anchor = paragraphs[2];
        if (comment is null || comment.Id?.Value is not { } commentId || TextOf(comment) != WordComment ||
            anchor.Elements<CommentRangeStart>().SingleOrDefault()?.Id?.Value != commentId ||
            anchor.Elements<CommentRangeEnd>().SingleOrDefault()?.Id?.Value != commentId ||
            anchor.Descendants<CommentReference>().SingleOrDefault()?.Id?.Value != commentId)
            throw new InvalidDataException("The DOCX did not preserve the comment on the quarterly notes.");

        static string TextOf(DocumentFormat.OpenXml.OpenXmlElement element) =>
            string.Concat(element.Descendants<Text>().Select(text => text.Text));

        static string DeletedTextOf(Paragraph paragraph) =>
            string.Concat(paragraph.Elements<DeletedRun>().SelectMany(run => run.Descendants<DeletedText>())
                .Select(text => text.Text));
    }
}
