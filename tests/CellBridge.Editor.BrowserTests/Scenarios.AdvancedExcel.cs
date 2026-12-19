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
        await SelectAsync("B1");
        await page.Locator("#structure").ClickAsync();
        await dialog.Locator("#structure-command").SelectOptionAsync("insertColumn");
        await SaveAsync(page, () => dialog.Locator("#structure-apply").ClickAsync());
        await Expect(dialog).ToBeHiddenAsync();

        await ReloadAsync(page);
        await Expect(page.Locator("#cell-A1")).ToHaveTextAsync("Sales summary");
        await Expect(page.Locator("#cell-B1")).ToHaveTextAsync("");
        await Expect(page.Locator("#cell-C1")).ToHaveTextAsync("Region");
        await Expect(page.Locator("#cell-C1")).ToHaveCSSAsync("background-color", "rgb(21, 96, 130)");
        await Expect(page.Locator("#cell-C1")).ToHaveCSSAsync("color", "rgb(255, 255, 255)");
        await Expect(page.Locator("#cell-C1")).ToHaveCSSAsync("font-weight", "700");
        await Expect(page.Locator("#cell-D1")).ToHaveTextAsync("Amount");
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

        async Task SelectAsync(string cell)
        {
            await address.FillAsync(cell);
            await address.PressAsync("Enter");
            await Expect(valueBar).ToHaveAttributeAsync("aria-label", $"Formula or value for {cell}");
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
