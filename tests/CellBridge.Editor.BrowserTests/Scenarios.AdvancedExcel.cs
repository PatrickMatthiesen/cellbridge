using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Microsoft.Playwright;
using S = DocumentFormat.OpenXml.Spreadsheet;
using static Microsoft.Playwright.Assertions;

namespace CellBridge.Editor.BrowserTests;

internal static partial class Scenarios
{
    private const string AdvancedExcelTableName = "AdvancedSales";
    private const string AdvancedExcelSum = "SUM(" + AdvancedExcelTableName + "[Amount])";

    internal static byte[] CreateAdvancedExcel()
    {
        using var stream = new MemoryStream();
        stream.Write(OfficeDocumentTemplates.CreateExcelWorkbook());
        stream.Position = 0;
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var book = document.WorkbookPart!;
            book.Workbook!.AddChild(new S.BookViews(new S.WorkbookView()));
            var part = book.WorksheetParts.Single();
            var worksheet = part.Worksheet!;
            worksheet.AddChild(new S.SheetViews(new S.SheetView(
                new S.Pane
                {
                    VerticalSplit = 1,
                    TopLeftCell = "A2",
                    ActivePane = S.PaneValues.BottomLeft,
                    State = S.PaneStateValues.Frozen,
                },
                new S.Selection
                {
                    Pane = S.PaneValues.BottomLeft,
                    ActiveCell = "B2",
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "B2" },
                }) { WorkbookViewId = 0U }));

            worksheet.GetFirstChild<S.SheetData>()!.Append(
                new S.Row(Text("A1", "Sales summary"), Text("B1", "Region"), Text("C1", "Amount")) { RowIndex = 1U },
                new S.Row(Text("B2", "North"), Number("C2", "12"),
                    Formula("E2", new S.CellFormula("C2*2")
                    {
                        FormulaType = S.CellFormulaValues.Shared,
                        SharedIndex = 0U,
                        Reference = "E2:E3",
                    }, "24"),
                    Formula("G2", new S.CellFormula(AdvancedExcelSum), "54")) { RowIndex = 2U },
                new S.Row(Text("B3", "South"), Number("C3", "42"),
                    Formula("E3", new S.CellFormula
                    {
                        FormulaType = S.CellFormulaValues.Shared,
                        SharedIndex = 0U,
                    }, "84")) { RowIndex = 3U });

            const string tableRange = "B1:C3";
            var tablePart = part.AddNewPart<TableDefinitionPart>();
            tablePart.Table = new S.Table(
                new S.AutoFilter { Reference = tableRange },
                new S.TableColumns(
                    new S.TableColumn { Id = 1U, Name = "Region" },
                    new S.TableColumn { Id = 2U, Name = "Amount" }) { Count = 2U },
                new S.TableStyleInfo { Name = "TableStyleMedium2", ShowRowStripes = true })
            {
                Id = 1U,
                Name = AdvancedExcelTableName,
                DisplayName = AdvancedExcelTableName,
                Reference = tableRange,
                TotalsRowShown = false,
            };
            worksheet.AddChild(new S.TableParts(new S.TablePart { Id = part.GetIdOfPart(tablePart) }) { Count = 1U });
        }
        return stream.ToArray();

        static S.Cell Text(string address, string value) => new(new S.InlineString(new S.Text(value)))
        {
            CellReference = address,
            DataType = S.CellValues.InlineString,
        };

        static S.Cell Number(string address, string value) => new(new S.CellValue(value)) { CellReference = address };

        static S.Cell Formula(string address, S.CellFormula formula, string value) =>
            new(formula, new S.CellValue(value)) { CellReference = address };
    }

    internal static async Task AdvancedExcelAsync(IPage page)
    {
        var address = page.Locator("#address");
        var valueBar = page.Locator("#value");
        var dialog = page.Locator("#structure-dialog");

        await Expect(page.Locator("#cell-B1")).ToHaveTextAsync("Region");
        await Expect(page.Locator("#cell-G2")).ToHaveTextAsync("54");
        await SelectAsync("E2:E3");
        await Expect(page.Locator("#sort-ascending")).ToBeDisabledAsync();
        await Expect(page.Locator("#sort-descending")).ToBeDisabledAsync();
        // Rename the column in place, keeping the structured reference and its result in sync.
        await SelectExcelRangeAsync(address, valueBar, "C1", tableHeader: true);
        await valueBar.FillAsync("Units");
        await SaveAsync(page, () => valueBar.PressAsync("Enter"));
        await CheckFormulaAsync("G2", "SUM(AdvancedSales[Units])", "54");
        await SaveStructureHistoryAsync(page, "#undo");
        await CheckFormulaAsync("G2", AdvancedExcelSum, "54");

        // Changing a shared follower must not alter the master.
        await SelectAsync("E3");
        await valueBar.FillAsync("=C3*3");
        await SaveAsync(page, () => valueBar.PressAsync("Enter"));
        await CheckFormulaAsync("E2", "C2*2", "24");
        await CheckFormulaAsync("E3", "C3*3", "126");
        await SaveAsync(page, () => page.Locator("#undo").ClickAsync());
        await CheckFormulaAsync("E3", "C3*2", "84");

        await SelectExcelRangeAsync(address, valueBar, "B1", tableHeader: true);
        var rowColumnPanel = await OpenToolPanelAsync(page, page.Locator("#structure"));
        await SaveAsync(page, () => rowColumnPanel.Locator("button[data-structure-command='insertColumn']").ClickAsync());
        await Expect(dialog).ToBeHiddenAsync();
        await Expect(rowColumnPanel).ToBeHiddenAsync();
        await CheckInsertedColumnAsync();

        await SaveStructureHistoryAsync(page, "#undo");
        await Expect(page.Locator("#cell-B1")).ToHaveTextAsync("Region");
        await Expect(page.Locator("#cell-C1")).ToHaveTextAsync("Amount");
        await Expect(page.Locator("#cell-D1")).ToHaveTextAsync("");
        await Expect(page.Locator("#cell-G2")).ToHaveTextAsync("54");

        await SaveStructureHistoryAsync(page, "#redo");
        await CheckInsertedColumnAsync();

        await ReloadAsync(page);
        await Expect(page.Locator("#cell-A1")).ToHaveTextAsync("Sales summary");
        await CheckInsertedColumnAsync();
        await Expect(page.Locator("#cell-C1")).ToHaveCSSAsync("background-color", "rgb(21, 96, 130)");
        await Expect(page.Locator("#cell-C1")).ToHaveCSSAsync("color", "rgb(255, 255, 255)");
        await Expect(page.Locator("#cell-C1")).ToHaveCSSAsync("font-weight", "700");
        await Expect(page.Locator("#cell-D2")).ToHaveTextAsync("12");
        await Expect(page.Locator("#cell-D2")).ToHaveCSSAsync("background-color", "rgb(192, 230, 245)");
        await Expect(page.Locator("#cell-D3")).ToHaveTextAsync("42");
        await Expect(page.Locator("#cell-D3")).ToHaveCSSAsync("background-color", "rgb(255, 255, 255)");
        await CheckFormulaAsync("F2", "D2*2", "24");
        await CheckFormulaAsync("F3", "D3*2", "84");
        await CheckFormulaAsync("H2", AdvancedExcelSum, "54");

        var originalViewport = page.ViewportSize ?? throw new InvalidOperationException("The browser viewport is missing.");
        var formulaToggle = page.Locator("#expand-formula");
        try
        {
            await page.SetViewportSizeAsync(390, originalViewport.Height);
            await Expect(formulaToggle).ToHaveAttributeAsync("aria-expanded", "false");
            if (!await valueBar.EvaluateAsync<bool>("el => el.scrollHeight <= el.clientHeight + 1"))
                throw new InvalidOperationException("The collapsed H2 formula wraps at 390px.");

            await formulaToggle.ClickAsync();
            await Expect(formulaToggle).ToHaveAttributeAsync("aria-expanded", "true");
            await Expect(valueBar).ToHaveValueAsync("=" + AdvancedExcelSum);
            if (!await valueBar.EvaluateAsync<bool>("el => el.scrollHeight <= el.clientHeight + 1 && el.scrollWidth <= el.clientWidth + 1"))
                throw new InvalidOperationException("The expanded H2 formula does not fit at 390px.");

            await formulaToggle.ClickAsync();
            await Expect(formulaToggle).ToHaveAttributeAsync("aria-expanded", "false");
        }
        finally
        {
            await page.SetViewportSizeAsync(originalViewport.Width, originalViewport.Height);
        }

        // A private filter hides rows locally and leaves formulas and the saved table alone.
        await page.Locator("#cell-C2").ClickAsync();
        await OpenTabAsync(page, "Data");
        await page.Locator("#filter-view").ClickAsync();
        await Expect(page.Locator("#filter-range")).ToContainTextAsync("C1:D3");
        await page.Locator("#filter-search").FillAsync("North");
        await page.Locator("#filter-apply").ClickAsync();
        await Expect(page.Locator("#cell-C3")).ToBeHiddenAsync();
        await Expect(page.Locator("#cell-H2")).ToHaveTextAsync("54");
        await page.Locator("#filter-clear").ClickAsync();
        await Expect(page.Locator("#cell-C3")).ToHaveTextAsync("South");
        await page.Locator("#cell-C3").ClickAsync();
        await page.Keyboard.PressAsync("Shift+F2");
        await page.Locator("#note-text").FillAsync("Confirm the amount");
        await SaveAsync(page, () => dialog.Locator("#structure-apply").ClickAsync());

        // Inserting a reference in the middle must preserve the remaining formula and its destination.
        await SelectAsync("E7");
        await valueBar.FillAsync("=SUM(,D3)");
        await valueBar.EvaluateAsync("field => field.setSelectionRange(5, 5)");
        var amount = page.Locator("#cell-D2");
        await amount.ClickAsync();
        await Expect(valueBar).ToHaveValueAsync("=SUM(D2,D3)");
        await Expect(address).ToHaveValueAsync("E7");
        await Expect(page.Locator(".formula-reference")).ToHaveCountAsync(2);
        await page.Keyboard.PressAsync("Escape");
        await Expect(page.Locator("#cell-E7")).ToHaveTextAsync("");

        await page.Locator("#cell-E7").ClickAsync();
        await page.Keyboard.TypeAsync("=SUM(");
        await amount.DragToAsync(page.Locator("#cell-D3"));
        // A live draft keeps its caret and reference outline as the referenced column moves.
        var reference = page.Locator(".formula-reference");
        var width = await reference.EvaluateAsync<int>("el => el.offsetWidth");
        var divider = await page.Locator(".axis-divider[data-axis='column'][data-index='3']").BoundingBoxAsync()
            ?? throw new InvalidOperationException("The divider disappeared while editing a formula.");
        var x = divider.X + divider.Width / 2;
        var y = divider.Y + divider.Height / 2;
        await page.Mouse.MoveAsync(x, y);
        await page.Mouse.DownAsync();
        await page.Mouse.MoveAsync(x + 21, y, new() { Steps = 4 });
        await page.Mouse.UpAsync();
        await Expect(page.Locator("#cell-editor")).ToBeFocusedAsync();
        await Expect(reference).ToHaveCSSAsync("width", $"{width + 21}px");
        await page.Keyboard.TypeAsync(")");
        await Expect(valueBar).ToHaveValueAsync("=SUM(D2:D3)");
        await SaveAsync(page, () => page.Keyboard.PressAsync("Enter"));
        await ReloadAsync(page);
        await CheckFormulaAsync("E7", "SUM(D2:D3)", "54");
        await Expect(page.Locator("#cell-C3.has-note")).ToHaveTextAsync("South");

        // A syntax error must leave unrelated totals visible and the grid usable.
        await SelectAsync("C19");
        await valueBar.FillAsync("24-02-2026");
        await SaveAsync(page, () => valueBar.PressAsync("Enter"));
        await SelectAsync("D19");
        await valueBar.FillAsync("=MONTH(C19");
        await valueBar.PressAsync("Enter");
        await Expect(page.Locator("#notice-text")).ToContainTextAsync("closing parenthesis");
        await Expect(page.Locator("#cell-E7")).ToHaveTextAsync("54");
        await Expect(page.Locator("#cell-F2")).ToHaveTextAsync("24");
        await Expect(page.Locator("#cell-H2")).ToHaveTextAsync("54");
        var dateDivider = page.Locator(".axis-divider[data-axis='column'][data-index='2']");
        await dateDivider.DblClickAsync();
        await Expect(page.Locator("#cell-C19")).ToHaveTextAsync("2026-02-24");
        await page.Locator("#fix-formula").ClickAsync();
        await Expect(valueBar).ToBeFocusedAsync();
        await Expect(valueBar).ToHaveValueAsync("=MONTH(C19");
        await page.Keyboard.TypeAsync(")");
        await SaveAsync(page, () => valueBar.PressAsync("Enter"));
        await ReloadAsync(page);
        await CheckFormulaAsync("D19", "MONTH(C19)", "2");
        await Expect(page.Locator("#cell-C19")).ToHaveTextAsync("2026-02-24");

        Task SelectAsync(string range) => SelectExcelRangeAsync(address, valueBar, range);

        async Task CheckInsertedColumnAsync()
        {
            await Expect(page.Locator("#cell-B1")).ToHaveTextAsync("");
            await Expect(page.Locator("#cell-C1")).ToHaveTextAsync("Region");
            await Expect(page.Locator("#cell-D1")).ToHaveTextAsync("Amount");
        }

        async Task CheckFormulaAsync(string cell, string formula, string value)
        {
            await SelectAsync(cell);
            await Expect(valueBar).ToHaveValueAsync("=" + formula);
            await Expect(page.Locator($"#cell-{cell}")).ToHaveTextAsync(value);
        }
    }

    internal static void CheckAdvancedExcel(SpreadsheetDocument document)
    {
        var book = document.WorkbookPart ?? throw new InvalidDataException("The workbook part is missing.");
        var part = book.WorksheetParts.Single();
        var worksheet = part.Worksheet ?? throw new InvalidDataException("The worksheet XML is missing.");
        var cells = worksheet.Descendants<S.Cell>().ToDictionary(cell => cell.CellReference!.Value!);

        Require(ReadCell("A1") == "Sales summary" &&
            new[] { "B1", "B2", "B3" }.All(address => (ReadCell(address) is null or "") && ReadFormula(address) is null),
            "Column B should be blank after the insertion, with the original label still in A1.");
        Require(ReadCell("C1") == "Region" && ReadCell("D1") == "Amount" &&
            ReadCell("C2") == "North" && ReadCell("D2") == "12" &&
            ReadCell("C3") == "South" && ReadCell("D3") == "42", "The table cells did not move to C1:D3.");

        var tableLink = worksheet.GetFirstChild<S.TableParts>()?.Elements<S.TablePart>().Single().Id?.Value
            ?? throw new InvalidDataException("The worksheet table relationship is missing.");
        var table = ((TableDefinitionPart)part.GetPartById(tableLink)).Table
            ?? throw new InvalidDataException("The table definition is missing.");
        Require(table.Name?.Value == AdvancedExcelTableName && table.DisplayName?.Value == AdvancedExcelTableName &&
            table.Reference?.Value == "C1:D3" && table.AutoFilter?.Reference?.Value == "C1:D3" &&
            table.TableColumns?.Elements<S.TableColumn>().Select(column => column.Name?.Value)
                .SequenceEqual(["Region", "Amount"]) == true,
            "The saved AdvancedSales table has an unexpected range, filter or columns.");

        Require(IsOrdinaryFormula(ReadFormula("H2"), AdvancedExcelSum),
            "H2 should contain the structured-reference sum for AdvancedSales[Amount].");
        Require(IsOrdinaryFormula(ReadFormula("E7"), "SUM(D2:D3)"),
            "The range selected while entering a formula should be stored in E7.");
        Require(ReadCell("C19") == new DateTime(2026, 2, 24).ToOADate().ToString(CultureInfo.InvariantCulture) &&
            IsOrdinaryFormula(ReadFormula("D19"), "MONTH(C19)"),
            "The saved date must be numeric and the corrected MONTH formula must reference it.");
        var note = part.WorksheetCommentsPart?.Comments?.Descendants<S.Comment>().Single();
        Require(note?.Reference?.Value == "C3" && note.GetFirstChild<S.CommentText>()?.InnerText == "Confirm the amount",
            "The saved note should be attached to the South cell.");
        Require(!worksheet.Descendants<S.Row>().Any(row => row.Hidden?.Value == true),
            "The private filter must not hide rows in the exported workbook.");
        Require(IsOrdinaryFormula(ReadFormula("F2"), "D2*2") && IsOrdinaryFormula(ReadFormula("F3"), "D3*2"),
            "The shared formulas should expand to ordinary formulas in F2 and F3 that double D2 and D3.");
        Require(ReadFormula("E2") is null && ReadFormula("E3") is null && ReadFormula("G2") is null,
            "The saved worksheet still has formulas at their original addresses.");

        var view = worksheet.SheetViews?.Elements<S.SheetView>().Single();
        var pane = view?.Pane;
        Require(pane?.State?.Value == S.PaneStateValues.Frozen && pane.VerticalSplit?.Value == 1 &&
            (pane.HorizontalSplit?.Value ?? 0) == 0 && pane.TopLeftCell?.Value == "A2" &&
            pane.ActivePane?.Value == S.PaneValues.BottomLeft,
            "The saved worksheet should freeze the first row with A2 at the top left of the scrolling pane.");
        var selection = view?.Elements<S.Selection>().Single();
        Require(selection?.Pane?.Value == S.PaneValues.BottomLeft && selection.ActiveCell?.Value == "C2" &&
            selection.SequenceOfReferences?.InnerText == "C2", "The bottom pane selection should move to C2.");

        string? ReadCell(string address)
        {
            var cell = cells.GetValueOrDefault(address);
            if (cell?.DataType?.Value == S.CellValues.SharedString)
            {
                var index = int.Parse(cell.CellValue!.Text, CultureInfo.InvariantCulture);
                return book.SharedStringTablePart!.SharedStringTable!.Elements<S.SharedStringItem>().ElementAt(index).InnerText;
            }
            return cell?.InlineString?.InnerText ?? cell?.CellValue?.Text;
        }

        S.CellFormula? ReadFormula(string address) => cells.GetValueOrDefault(address)?.CellFormula;

        static bool IsOrdinaryFormula(S.CellFormula? formula, string text) =>
            formula?.Text == text && (formula.FormulaType is null || formula.FormulaType.Value == S.CellFormulaValues.Normal) &&
            formula.Reference is null && formula.SharedIndex is null;

        static void Require(bool condition, string message)
        {
            if (!condition)
                throw new InvalidDataException(message);
        }
    }
}
