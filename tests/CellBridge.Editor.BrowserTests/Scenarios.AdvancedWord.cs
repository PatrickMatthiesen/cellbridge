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
        var target = innerRows.First.Locator(":scope > td:first-child > [data-object-edit='text']");
        var dialog = page.Locator("#object-dialog");
        var paragraphText = dialog.GetByLabel("Paragraph text", new() { Exact = true });

        await Expect(target).ToHaveTextAsync(WordInnerOriginal);
        var firstInnerCell = innerRows.First.Locator(":scope > td:first-child");
        await Expect(firstInnerCell).ToHaveCSSAsync("padding-top", "4px");
        await firstInnerCell.PressAsync("Enter");
        await Expect(dialog.Locator("#word-table-context")).ToHaveTextAsync("Nested table, row 1, column 1");
        await dialog.Locator("#word-table-action").SelectOptionAsync("cellPadding");
        await dialog.GetByLabel("Cell padding (pt)", new() { Exact = true }).FillAsync("8.25");
        var apply = dialog.GetByRole(AriaRole.Button, new() { Name = "Apply", Exact = true });
        await SaveAsync(page, () => apply.ClickAsync());
        await Expect(dialog).ToBeHiddenAsync();
        await Expect(firstInnerCell).ToHaveCSSAsync("padding-right", "11px");

        await target.ClickAsync();
        await Expect(paragraphText).ToHaveValueAsync(WordInnerOriginal);
        await paragraphText.FillAsync(WordInnerEdited);
        await SaveAsync(page, () => apply.ClickAsync());
        await Expect(dialog).ToBeHiddenAsync();

        await ApplyRowActionAsync(0, "rowAfter");
        await Expect(innerRows).ToHaveCountAsync(2);
        await Expect(target).ToHaveTextAsync(WordInnerEdited);
        await Expect(innerRows.Nth(1).Locator(":scope > td")).ToHaveTextAsync(new[] { "", "" });
        await CheckOuterRowAsync();

        await ApplyRowActionAsync(1, "deleteRow");
        await Expect(innerRows).ToHaveCountAsync(1);
        await CheckOuterRowAsync();

        await ReloadAsync(page);
        await Expect(innerRows).ToHaveCountAsync(1);
        await Expect(firstInnerCell).ToHaveCSSAsync("padding-right", "11px");
        await Expect(target).ToHaveTextAsync(WordInnerEdited);
        await Expect(nestedTable.GetByText(WordInnerNeighbor, new() { Exact = true })).ToBeVisibleAsync();
        await Expect(editor.GetByText(WordOuterBefore, new() { Exact = true })).ToBeVisibleAsync();
        await Expect(editor.GetByText(WordOuterAfter, new() { Exact = true })).ToBeVisibleAsync();

        async Task ApplyRowActionAsync(int rowIndex, string action)
        {
            await innerRows.Nth(rowIndex).Locator(":scope > td:first-child").PressAsync("Enter");
            await Expect(dialog.Locator("#word-table-context"))
                .ToHaveTextAsync($"Nested table, row {rowIndex + 1}, column 1");
            await dialog.Locator("#word-table-action").SelectOptionAsync(action);
            var button = dialog.GetByRole(AriaRole.Button, new() { Name = action == "deleteRow" ? "Delete" : "Apply", Exact = true });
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
    }
}
