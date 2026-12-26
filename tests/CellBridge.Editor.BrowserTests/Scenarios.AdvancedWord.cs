using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Playwright;
using static Microsoft.Playwright.Assertions;

namespace CellBridge.Editor.BrowserTests;

internal static partial class Scenarios
{
    private const string WordOuterBefore = "Outer text above";
    private const string WordOuterAfter = "Outer text below";
    private const string WordInnerOriginal = "Inner cell original";
    private const string WordInnerEdited = "Inner cell edited";
    private const string WordInnerNeighbor = "Inner cell unchanged";
    private const string WordInnerDiscarded = "Discard this cell draft";
    private const string WordBelowTable = "Notes below the table";
    private const string WordFootnote = "Check the latest figures.";

    internal static byte[] CreateAdvancedWord()
    {
        using var stream = new MemoryStream();
        stream.Write(OfficeDocumentTemplates.CreateWordDocument());
        stream.Position = 0;
        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var body = document.MainDocumentPart!.Document!.Body!;
            var innerTable = new Table(
                CreateTableProperties(),
                new TableGrid(new GridColumn { Width = "2400" }, new GridColumn { Width = "2400" }),
                new TableRow(
                    new TableCell(ParagraphWith(WordInnerOriginal)),
                    new TableCell(ParagraphWith(WordInnerNeighbor))));
            var outerTable = new Table(
                CreateTableProperties(),
                new TableGrid(new GridColumn { Width = "6000" }),
                new TableRow(new TableCell(
                    ParagraphWith(WordOuterBefore),
                    innerTable,
                    ParagraphWith(WordOuterAfter))));
            body.InsertBefore(outerTable, body.Elements<SectionProperties>().Single());
        }

        return stream.ToArray();

        static Paragraph ParagraphWith(string text) => new(new Run(new Text(text)));

        static TableProperties CreateTableProperties() => new(new TableBorders(
            new TopBorder { Val = BorderValues.Single, Size = 4U },
            new LeftBorder { Val = BorderValues.Single, Size = 4U },
            new BottomBorder { Val = BorderValues.Single, Size = 4U },
            new RightBorder { Val = BorderValues.Single, Size = 4U },
            new InsideVerticalBorder { Val = BorderValues.Single, Size = 4U }));
    }

    internal static async Task AdvancedWordAsync(IPage page)
    {
        var editor = page.GetByRole(AriaRole.Textbox, new() { Name = "Document text", Exact = true });
        var nestedTable = editor.Locator("table.word-table table.word-table");
        var innerRows = nestedTable.Locator(":scope > tbody > tr");
        var outerRows = editor.Locator("table.word-table:not(table.word-table table.word-table) > tbody > tr");
        var firstInnerCell = innerRows.First.Locator(":scope > td:first-child");
        var secondInnerCell = innerRows.First.Locator(":scope > td:nth-child(2)");
        var target = firstInnerCell.Locator(":scope > [data-object-edit='text']");
        var editingCell = nestedTable.Locator(".word-cell-editing");
        var dialog = page.Locator("#object-dialog");
        var cellForm = page.Locator("#word-cell-edit");
        var paragraphText = cellForm.GetByRole(AriaRole.Textbox, new() { Name = "Paragraph text", Exact = true });
        var cellApply = cellForm.GetByRole(AriaRole.Button, new() { Name = "Apply", Exact = true });
        var cellCancel = cellForm.GetByRole(AriaRole.Button, new() { Name = "Cancel", Exact = true });

        await Expect(target).ToHaveTextAsync(WordInnerOriginal);
        await Expect(firstInnerCell).ToHaveCSSAsync("padding-top", "4px");
        var height = await outerRows.EvaluateAsync<double>("row => row.getBoundingClientRect().height");
        await editor.Locator(":scope > p").Last.ClickAsync();
        await page.Keyboard.PressAsync("End");
        foreach (var value in new[] { WordOuterBefore, WordInnerOriginal, WordInnerNeighbor, WordOuterAfter })
        {
            await page.Keyboard.PressAsync("ArrowDown");
            await Expect(paragraphText).ToBeFocusedAsync();
            await Expect(paragraphText).ToHaveTextAsync(value);
            if (Math.Abs(await outerRows.EvaluateAsync<double>("row => row.getBoundingClientRect().height") - height) > 2)
                throw new InvalidDataException("Opening an unchanged cell resized the table.");
        }
        await page.Keyboard.PressAsync("ArrowDown");
        await Expect(cellForm).ToBeHiddenAsync();
        await Expect(page.Locator("#word-table-edge")).ToHaveTextAsync("Enter to write below the table");
        await Expect(page.Locator("#save-status")).ToHaveAttributeAsync("data-state", "saved");
        await SaveAsync(page, async () =>
        {
            await page.Keyboard.PressAsync("Enter");
            await Expect(editor).ToBeFocusedAsync();
            await page.Keyboard.InsertTextAsync(WordBelowTable);
            await page.Keyboard.PressAsync("ControlOrMeta+s");
        });
        await Expect(editor.Locator(":scope > p").Last).ToHaveTextAsync(WordBelowTable);
        await page.Keyboard.PressAsync("ArrowUp");
        await Expect(paragraphText).ToHaveTextAsync(WordOuterAfter);
        await page.Keyboard.PressAsync("Escape");

        await firstInnerCell.PressAsync("Enter");
        await Expect(dialog.Locator("#word-table-context")).ToHaveTextAsync("Nested table, row 1, column 1");
        await dialog.GetByRole(AriaRole.Button, new() { Name = "Set table cell padding" }).ClickAsync();
        await dialog.GetByLabel("Cell padding (pt)", new() { Exact = true }).FillAsync("8.25");
        var apply = dialog.GetByRole(AriaRole.Button, new() { Name = "Apply", Exact = true });
        await SaveAsync(page, () => apply.ClickAsync());
        await Expect(dialog).ToBeHiddenAsync();
        await Expect(firstInnerCell).ToHaveCSSAsync("padding-right", "11px");

        await target.ClickAsync();
        await Expect(firstInnerCell.And(editingCell).And(nestedTable.Locator(".word-cell-selected"))).ToBeVisibleAsync();
        await Expect(paragraphText).ToHaveTextAsync(WordInnerOriginal);
        await paragraphText.FillAsync(WordInnerEdited);
        await Expect(paragraphText).ToHaveTextAsync(WordInnerEdited);
        await paragraphText.PressAsync("ControlOrMeta+a");
        await paragraphText.PressAsync("ControlOrMeta+b");
        await Expect(page.Locator("[data-mark='bold']")).ToHaveAttributeAsync("aria-pressed", "true");
        await Expect(target).ToHaveTextAsync(WordInnerOriginal);
        await SaveAsync(page, () => paragraphText.PressAsync("Tab"));
        await Expect(secondInnerCell.And(editingCell)).ToBeVisibleAsync();
        await Expect(paragraphText).ToHaveTextAsync(WordInnerNeighbor);
        await Expect(target).ToHaveTextAsync(WordInnerEdited);
        await target.HoverAsync();
        await Expect(target).ToHaveCSSAsync("outline-style", "none");
        await Expect(paragraphText).ToHaveCSSAsync("outline-style", "none");
        await Expect(secondInnerCell).ToHaveCSSAsync("outline-style", "solid");
        await paragraphText.PressAsync("Shift+Tab");
        await Expect(firstInnerCell.And(editingCell)).ToBeVisibleAsync();
        await Expect(paragraphText).ToHaveTextAsync(WordInnerEdited);
        await paragraphText.FillAsync(WordInnerDiscarded);

        var originalViewport = page.ViewportSize ?? throw new InvalidOperationException("The browser viewport is missing.");
        try
        {
            await page.SetViewportSizeAsync(390, 844);
            await Expect(paragraphText).ToHaveTextAsync(WordInnerDiscarded);
            await Expect(cellApply).ToBeEnabledAsync();
            await Expect(cellApply).ToBeInViewportAsync(new() { Ratio = 1 });
            await Expect(cellCancel).ToBeInViewportAsync(new() { Ratio = 1 });
            await paragraphText.PressAsync("Escape");
            await Expect(cellForm).ToBeHiddenAsync();
        }
        finally
        {
            await page.SetViewportSizeAsync(originalViewport.Width, originalViewport.Height);
        }

        await Expect(editingCell).ToHaveCountAsync(0);
        await Expect(target).ToHaveTextAsync(WordInnerEdited);
        await Expect(secondInnerCell).ToHaveTextAsync(WordInnerNeighbor);
        await Expect(dialog).ToBeHiddenAsync();

        await ApplyRowActionAsync(0, "Insert row below");
        await Expect(innerRows).ToHaveCountAsync(2);
        await Expect(target).ToHaveTextAsync(WordInnerEdited);
        await Expect(innerRows.Nth(1).Locator(":scope > td")).ToHaveTextAsync(new[] { "", "" });
        await CheckOuterRowAsync();

        await ApplyRowActionAsync(1, "Delete row");
        await Expect(innerRows).ToHaveCountAsync(1);
        await CheckOuterRowAsync();
        await SaveAsync(page, () => page.Locator("#undo").ClickAsync());
        await Expect(innerRows).ToHaveCountAsync(2);
        await Expect(target).ToHaveTextAsync(WordInnerEdited);
        await SaveAsync(page, () => page.Locator("#redo").ClickAsync());
        await Expect(innerRows).ToHaveCountAsync(1);
        await CheckOuterRowAsync();

        await CheckNestedDividerAsync();
        await editor.GetByText(WordBelowTable, new() { Exact = true }).ClickAsync();
        await page.Keyboard.PressAsync("ControlOrMeta+End");
        await OpenTabAsync(page, "References");
        await ChooseMenuActionAsync(page, page.Locator("#word-note"), "Insert footnote");
        await page.Locator("#word-note-text").FillAsync(WordFootnote);
        await SaveAsync(page, () => page.Locator("#word-note-apply").ClickAsync());

        // Replacing a different number of characters must move the native marker with the text.
        await OpenTabAsync(page, "Home");
        await page.Locator("#find-toggle").ClickAsync();
        await page.Locator("#find-regex").CheckAsync();
        await page.Locator("#find-match-case").CheckAsync();
        await page.Locator("#find-text").FillAsync("^(Notes) below");
        await page.Locator("#replace-text").FillAsync("Updated $1 below");
        await SaveAsync(page, async () =>
        {
            await page.Locator("#replace-all").ClickAsync();
            await page.Locator("#find-close").ClickAsync();
            await page.Keyboard.PressAsync("ControlOrMeta+s");
        });
        await ReloadAsync(page);
        await Expect(editor.Locator(".word-footnote")).ToContainTextAsync(WordFootnote);
        await Expect(innerRows).ToHaveCountAsync(1);
        await Expect(firstInnerCell).ToHaveCSSAsync("padding-right", "11px");
        await Expect(target).ToHaveTextAsync(WordInnerEdited);
        await Expect(nestedTable.GetByText(WordInnerNeighbor, new() { Exact = true })).ToBeVisibleAsync();
        await Expect(editor.GetByText(WordOuterBefore, new() { Exact = true })).ToBeVisibleAsync();
        await Expect(editor.GetByText(WordOuterAfter, new() { Exact = true })).ToBeVisibleAsync();

        async Task CheckNestedDividerAsync()
        {
            await page.Locator("#zoom").SelectOptionAsync("1.5");
            await firstInnerCell.ScrollIntoViewIfNeededAsync();
            var before = await BoundsAsync();
            // Drag far enough to reach the containing cell's width limit.
            const int delta = 165;
            var x = before.X + before.Width - 2;
            var y = before.Y + 10;
            await page.Mouse.MoveAsync(x, y);
            await page.Mouse.DownAsync();
            await page.Mouse.MoveAsync(x + delta, y, new() { Steps = 8 });
            await SaveAsync(page, () => page.Mouse.UpAsync());
            var after = await BoundsAsync();
            if (Math.Abs(after.X + after.Width - (before.X + before.Width + delta)) > 2)
                throw new InvalidDataException("The nested table divider did not follow the pointer at 150% zoom.");
            await SaveAsync(page, () => page.Mouse.DblClickAsync(after.X + after.Width - 2, after.Y + 10));
            if ((await BoundsAsync()).Width >= after.Width - 10)
                throw new InvalidDataException("Double-clicking the nested table divider did not fit the column to its text.");
            await SaveAsync(page, () => page.Locator("#undo").ClickAsync());
            await SaveAsync(page, () => page.Locator("#undo").ClickAsync());
            await page.Locator("#zoom").SelectOptionAsync("1");

            async Task<LocatorBoundingBoxResult> BoundsAsync() =>
                await firstInnerCell.BoundingBoxAsync() ?? throw new InvalidDataException("Missing nested cell bounds.");
        }

        async Task ApplyRowActionAsync(int rowIndex, string action)
        {
            await innerRows.Nth(rowIndex).Locator(":scope > td:first-child").PressAsync("Enter");
            await Expect(dialog.Locator("#word-table-context"))
                .ToHaveTextAsync($"Nested table, row {rowIndex + 1}, column 1");
            var button = dialog.GetByRole(AriaRole.Button, new() { Name = action, Exact = true });
            await Expect(page.Locator("#object-dialog:modal")).ToHaveCountAsync(0);
            await Expect(button).ToBeEnabledAsync();
            await SaveAsync(page, () => button.ClickAsync());
            await Expect(dialog).ToBeHiddenAsync();
        }

        async Task CheckOuterRowAsync()
        {
            await Expect(outerRows).ToHaveCountAsync(1);
            await Expect(outerRows.Locator(":scope > td")).ToHaveCountAsync(1);
            await Expect(outerRows.Locator(":scope > td > p")).ToHaveTextAsync(new[] { WordOuterBefore, WordOuterAfter });
        }
    }

    internal static void CheckAdvancedWord(WordprocessingDocument document)
    {
        var body = document.MainDocumentPart?.Document?.Body
            ?? throw new InvalidDataException("The DOCX has no document body.");
        var outerTable = body.Elements<Table>().Single();
        var paragraph = outerTable.NextSibling<Paragraph>();
        if (paragraph?.InnerText != "Updated " + WordBelowTable)
            throw new InvalidDataException("The DOCX did not preserve the new paragraph after the table.");
        if (paragraph.Elements<Run>().Last().GetFirstChild<FootnoteReference>()?.Id?.Value is not { } id ||
            document.MainDocumentPart.FootnotesPart?.Footnotes?.Elements<Footnote>()
                .SingleOrDefault(note => note.Id?.Value == id)?.InnerText.Trim() != WordFootnote)
            throw new InvalidDataException("The exported note or its marker moved away from the edited text.");
        var outerCell = outerTable.Elements<TableRow>().Single().Elements<TableCell>().Single();
        var outerBlocks = outerCell.ChildElements.Where(child => child is Paragraph or Table).ToArray();
        if (outerBlocks is not [Paragraph before, Table innerTable, Paragraph after] ||
            before.InnerText != WordOuterBefore || after.InnerText != WordOuterAfter)
            throw new InvalidDataException("The DOCX did not preserve the nested table between the two outer paragraphs.");

        var margins = innerTable.GetFirstChild<TableProperties>()?.GetFirstChild<TableCellMarginDefault>();
        if (margins is null ||
            !margins.ChildElements.Select(side => side.LocalName).SequenceEqual(["top", "left", "bottom", "right"]) ||
            margins.ChildElements.Any(side => side.GetAttribute("w", side.NamespaceUri).Value != "165" ||
                side.GetAttribute("type", side.NamespaceUri).Value != "dxa") ||
            outerTable.GetFirstChild<TableProperties>()?.GetFirstChild<TableCellMarginDefault>() is not null ||
            !innerTable.GetFirstChild<TableGrid>()!.Elements<GridColumn>().Select(column => column.Width?.Value)
                .SequenceEqual(["2400", "2400"]))
            throw new InvalidDataException("The DOCX did not preserve the authored nested table margins and original grid.");

        var innerCells = innerTable.Elements<TableRow>().Single().Elements<TableCell>().ToArray();
        if (innerCells.Length != 2 || innerCells[0].Elements<Paragraph>().Single().InnerText != WordInnerEdited ||
            innerCells[1].Elements<Paragraph>().Single().InnerText != WordInnerNeighbor)
            throw new InvalidDataException("The DOCX did not preserve the edited left cell and unchanged right cell of the nested table.");
        if (innerCells[0].Descendants<Run>().Any(run => run.InnerText.Length > 0 &&
                (run.RunProperties?.Bold is not { } bold || bold.Val?.Value == false)) ||
            innerCells[1].Descendants<Bold>().Any())
            throw new InvalidDataException("Bold formatting did not stay confined to the edited cell.");
    }
}
