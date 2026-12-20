using System.Globalization;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Microsoft.Playwright;
using S = DocumentFormat.OpenXml.Spreadsheet;
using static Microsoft.Playwright.Assertions;

namespace CellBridge.Editor.BrowserTests;

internal static partial class Scenarios
{
    private const string ExcelFarValue = "Beyond AZ500";
    private const string ExcelTableName = "BrowserRevenue";
    private const string ExcelTableRange = "B2:C4";
    private const string ExcelTableStyle = "TableStyleMedium4";
    private const string ExcelChartTitle = "Revenue by region";
    private const string ExcelRuleRange = "C3:C4";

    internal static async Task ExcelAsync(IPage page)
    {
        var address = page.Locator("#address");
        var valueBar = page.Locator("#value");
        var save = page.Locator("#save");
        var dialog = page.Locator("#structure-dialog");

        await SetCellAsync("BA501", ExcelFarValue);
        await Expect(page.Locator("#cell-BA501")).ToHaveTextAsync(ExcelFarValue);
        await ApplyAsync("A1", "insertRow");
        await ApplyAsync("A1", "insertColumn");
        await ApplyAsync("B2", "rowHeight", fields => fields.Locator("#structure-size").FillAsync("36"));
        await ApplyAsync("B2", "columnWidth", fields => fields.Locator("#structure-size").FillAsync("28"));

        await SetCellAsync("B2", "Region");
        await SetCellAsync("C2", "Amount");
        await SetCellAsync("B3", "North");
        await SetCellAsync("C3", "12");
        await SetCellAsync("B4", "South");
        await SetCellAsync("C4", "42");

        await ApplyAsync(ExcelTableRange, "createTable", fields => fields.Locator("input[name=name]").FillAsync(ExcelTableName));
        await ApplyAsync("B2", "styleTable", fields => fields.Locator("select[name=type]").SelectOptionAsync(ExcelTableStyle));
        await ApplyAsync(ExcelTableRange, "addChart", async fields =>
        {
            await fields.Locator("#structure-chart-type").SelectOptionAsync("column");
            await fields.Locator("input[name=name]").FillAsync(ExcelChartTitle);
        });
        await ApplyAsync(ExcelRuleRange, "addRule", async fields =>
        {
            await fields.Locator("#structure-rule-type").SelectOptionAsync("comparison");
            await fields.Locator("select[name=operator]").SelectOptionAsync("greaterThan");
            await fields.Locator("input[name=value]").FillAsync("20");
            await fields.Locator("input[name=color]").FillAsync("#ffd966");
        });

        await ReloadAsync(page);
        await SelectAsync("BB502");
        var movedCell = page.Locator("#cell-BB502");
        await Expect(movedCell).ToHaveTextAsync(ExcelFarValue);
        await Expect(movedCell).ToBeInViewportAsync();

        await SelectAsync("E2");
        var chart = page.Locator("#workbook-charts").GetByRole(AriaRole.Img, new() { Name = ExcelChartTitle + ". Column chart" });
        await Expect(chart).ToBeInViewportAsync();

        await SelectAsync("B2");
        var tableHeader = page.Locator("#cell-B2");
        await Expect(tableHeader).ToHaveTextAsync("Region");
        await Expect(tableHeader).ToHaveCSSAsync("background-color", "rgb(25, 107, 36)");
        await Expect(tableHeader).ToHaveCSSAsync("color", "rgb(255, 255, 255)");
        await Expect(tableHeader).ToHaveCSSAsync("font-weight", "700");
        await Expect(tableHeader).ToHaveCSSAsync("height", "48px");
        await Expect(tableHeader).ToHaveCSSAsync("width", "196px");
        await Expect(page.Locator("#cell-C3")).ToHaveTextAsync("12");
        await Expect(page.Locator("#cell-C3")).ToHaveCSSAsync("background-color", "rgb(193, 240, 200)");
        await Expect(page.Locator("#cell-C3.has-conditional-fill")).ToHaveCountAsync(0);
        await Expect(page.Locator("#cell-B4")).ToHaveCSSAsync("background-color", "rgb(255, 255, 255)");
        await Expect(page.Locator("#cell-C4")).ToHaveTextAsync("42");
        await Expect(page.Locator("#cell-C4")).ToHaveCSSAsync("background-color", "rgb(255, 217, 102)");

        async Task SelectAsync(string range)
        {
            await address.FillAsync(range);
            await address.PressAsync("Enter");
            await Expect(address).ToHaveValueAsync(range);
            await Expect(valueBar).ToHaveAttributeAsync("aria-label", $"Formula or value for {range.Split(':')[0]}");
        }

        async Task SetCellAsync(string cell, string value)
        {
            await SelectAsync(cell);
            await valueBar.FillAsync(value);
            await SaveAsync(page, () => save.ClickAsync());
        }

        async Task ApplyAsync(string range, string command, Func<ILocator, Task>? configure = null)
        {
            await SelectAsync(range);
            await page.Locator("#structure").ClickAsync();
            await dialog.Locator("#structure-command").SelectOptionAsync(command);
            if (configure is not null)
                await configure(dialog.Locator($"fieldset[data-commands~='{command}']"));
            await SaveAsync(page, () => dialog.Locator("#structure-apply").ClickAsync());
            await Expect(dialog).ToBeHiddenAsync();
        }
    }

    internal static void CheckExcel(SpreadsheetDocument document)
    {
        var book = document.WorkbookPart ?? throw new InvalidDataException("The workbook part is missing.");
        var sheet = book.Workbook?.Sheets?.Elements<S.Sheet>().SingleOrDefault()
            ?? throw new InvalidDataException("The workbook sheet is missing.");
        var sheetLink = sheet.Id?.Value ?? throw new InvalidDataException("The workbook sheet relationship is missing.");
        var part = (WorksheetPart)book.GetPartById(sheetLink);
        var worksheet = part.Worksheet ?? throw new InvalidDataException("The worksheet XML is missing.");
        var cells = worksheet.Descendants<S.Cell>().ToDictionary(cell => cell.CellReference!.Value!);

        Require(ReadCell("BB502") == ExcelFarValue && ReadCell("BA501") is null,
            "The distant value did not move from BA501 to BB502 after the row and column insertions.");
        Require(ReadCell("B2") == "Region" && ReadCell("C2") == "Amount" &&
            ReadCell("B3") == "North" && ReadCell("C3") == "12" &&
            ReadCell("B4") == "South" && ReadCell("C4") == "42", "The table source cells contain unexpected values.");
        Require(worksheet.Descendants<S.Row>().Any(row =>
            row.RowIndex?.Value == 2 && row.CustomHeight?.Value == true && row.Height?.Value == 36),
            "The second row lacks its custom height of 36 points.");
        Require(worksheet.Descendants<S.Column>().Any(column =>
            column.Min?.Value <= 2 && column.Max?.Value >= 2 && column.CustomWidth?.Value == true && column.Width?.Value == 28),
            "Column B lacks its custom width of 28 Excel character units.");

        var tableLink = worksheet.GetFirstChild<S.TableParts>()?.Elements<S.TablePart>().Single().Id?.Value
            ?? throw new InvalidDataException("The worksheet table relationship is missing.");
        var table = ((TableDefinitionPart)part.GetPartById(tableLink)).Table
            ?? throw new InvalidDataException("The table definition is missing.");
        Require(table.DisplayName?.Value == ExcelTableName && table.Reference?.Value == ExcelTableRange &&
            table.AutoFilter?.Reference?.Value == ExcelTableRange && table.TableStyleInfo?.Name?.Value == ExcelTableStyle &&
            table.TableColumns?.Elements<S.TableColumn>().Select(column => column.Name?.Value).SequenceEqual(["Region", "Amount"]) == true,
            "The saved table has an unexpected name, range, columns, filter or style.");

        var formatting = worksheet.Elements<S.ConditionalFormatting>().Single();
        var rule = formatting.Elements<S.ConditionalFormattingRule>().Single();
        Require(formatting.SequenceOfReferences?.InnerText == ExcelRuleRange && rule.Type?.Value == S.ConditionalFormatValues.CellIs &&
            rule.Operator?.Value == S.ConditionalFormattingOperatorValues.GreaterThan && rule.GetFirstChild<S.Formula>()?.Text == "20",
            "The saved conditional formatting rule does not compare the values in C3:C4 against 20.");
        var formatId = rule.FormatId?.Value ?? throw new InvalidDataException("The conditional rule has no differential format.");
        var differential = book.WorkbookStylesPart?.Stylesheet?.DifferentialFormats?.Elements<S.DifferentialFormat>()
            .ElementAtOrDefault(checked((int)formatId));
        var fill = differential?.GetFirstChild<S.Fill>()?.GetFirstChild<S.PatternFill>();
        Require(fill?.PatternType?.Value == S.PatternValues.Solid && fill.BackgroundColor?.Rgb?.Value == "FFFFD966",
            "The conditional formatting fill color is missing or incorrect.");

        var chartPart = part.DrawingsPart?.ChartParts.Single() ?? throw new InvalidDataException("The worksheet chart is missing.");
        using var chartStream = chartPart.GetStream(FileMode.Open, FileAccess.Read);
        var chartXml = XDocument.Load(chartStream);
        XNamespace c = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var chart = chartXml.Root?.Element(c + "chart");
        Require(string.Concat(chart?.Element(c + "title")?.Descendants(a + "t").Select(text => text.Value) ?? []) == ExcelChartTitle,
            "The saved chart title is incorrect.");
        var columns = chart?.Element(c + "plotArea")?.Element(c + "barChart");
        var series = columns?.Elements(c + "ser").Single();
        var categories = series?.Element(c + "cat")?.Element(c + "strRef");
        var values = series?.Element(c + "val")?.Element(c + "numRef");
        var sheetPrefix = $"'{sheet.Name!.Value!.Replace("'", "''", StringComparison.Ordinal)}'!";
        Require((string?)columns?.Element(c + "barDir")?.Attribute("val") == "col" &&
            (string?)categories?.Element(c + "f") == sheetPrefix + "$B$3:$B$4" &&
            (string?)values?.Element(c + "f") == sheetPrefix + "$C$3:$C$4" &&
            categories?.Descendants(c + "v").Select(value => value.Value).SequenceEqual(["North", "South"]) == true &&
            values?.Descendants(c + "v").Select(value => value.Value).SequenceEqual(["12", "42"]) == true,
            "The saved column chart has unexpected category or value data.");

        string? ReadCell(string address)
        {
            if (!cells.TryGetValue(address, out var cell))
                return null;
            if (cell.DataType?.Value == S.CellValues.SharedString)
            {
                var index = int.Parse(cell.CellValue!.Text, CultureInfo.InvariantCulture);
                return book.SharedStringTablePart!.SharedStringTable!.Elements<S.SharedStringItem>().ElementAt(index).InnerText;
            }
            return cell.GetFirstChild<S.InlineString>()?.InnerText ?? cell.CellValue?.Text;
        }

        static void Require(bool condition, string message)
        {
            if (!condition)
                throw new InvalidDataException(message);
        }
    }
}
