using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using Drawing = DocumentFormat.OpenXml.Drawing;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookTableTests
{
    [Fact]
    public void CreatesStylesResizesAndConvertsAnExcelTable()
    {
        using var workbook = CreateWorkbook();
        using var formatted = BrowserWorkbook.Apply(workbook, [new("Data", "A2", "",
            Format: new(NumberFormat: "number"), FormatOnly: true)]);
        using var created = Author(formatted, new("createTable", "Data", "A1:B3", Name: "Sales"));
        using (var document = SpreadsheetDocument.Open(created, false))
        {
            var sheet = GetSheet(document);
            var part = Assert.Single(sheet.TableDefinitionParts);
            var table = part.Table!;
            Assert.Equal("Sales", table.DisplayName!.Value);
            Assert.Equal("A1:B3", table.Reference!.Value);
            Assert.Equal("A1:B3", table.AutoFilter!.Reference!.Value);
            Assert.Equal(["Revenue", "Column2"], table.TableColumns!.Elements<TableColumn>().Select(column => column.Name!.Value));
            Assert.Equal(sheet.GetIdOfPart(part),
                Assert.Single(sheet.Worksheet!.GetFirstChild<TableParts>()!.Elements<TablePart>()).Id!.Value);
            Assert.Empty(new OpenXmlValidator().Validate(document));
        }
        created.Position = 0;
        var response = BrowserWorkbookSheetResponse.Create(BrowserWorkbook.Read(created)[0]);
        var layout = response.Layout;
        var info = Assert.Single(layout.Tables!);
        Assert.Equal(new BrowserReadOnlyRange(1, 1, 3, 2), info.Range);
        Assert.Equal("Sales", info.Name);
        Assert.True(info.Header);
        Assert.Null(info.ThemeColors);
        Assert.Contains("\"tables\":[", JsonSerializer.Serialize(response, JsonSerializerOptions.Web));

        using var styled = Author(created, new("styleTable", "Data", "B2", Type: "TableStyleMedium9"));
        using var resized = Author(styled, new("resizeTable", "Data", "A1:C4"));
        var result = BrowserWorkbook.Read(resized)[0];
        Assert.Equal("TableStyleMedium9", Assert.Single(result.Layout.Tables!).Style);
        Assert.Equal("Column3", Assert.Single(result.Cells, cell => cell.Address == "C1").Value);
        Assert.Equal("12", Assert.Single(result.Cells, cell => cell.Address == "A2").Value);
        Assert.Equal("4", Assert.Single(result.Cells, cell => cell.Address == "C2").Value);

        using var converted = Author(resized, new("deleteTable", "Data", "A2"));
        using (var document = SpreadsheetDocument.Open(converted, false))
        {
            var sheet = GetSheet(document);
            Assert.Empty(sheet.TableDefinitionParts);
            Assert.Null(sheet.Worksheet!.GetFirstChild<TableParts>());
            Assert.Empty(new OpenXmlValidator().Validate(document));
        }
        converted.Position = 0;
        var reopened = BrowserWorkbook.Read(converted)[0];
        Assert.Null(reopened.Layout.Tables);
        var preserved = Assert.Single(reopened.Cells, cell => cell.Address == "A2");
        Assert.Equal("12", preserved.Value);
        Assert.Equal("number", preserved.Format!.NumberFormat);
        Assert.Equal("Column2", Assert.Single(reopened.Cells, cell => cell.Address == "B1").Value);
    }

    [Theory]
    [InlineData("TableStyleMedium2", "#FF0000", "#FFCCCC", null)]
    [InlineData("TableStyleMedium4", "#0000FF", "#CCCCFF", null)]
    [InlineData("TableStyleMedium9", "#FF0000", "#FF9999", "#FFCCCC")]
    public void ReadsTableColorsFromWorkbookTheme(string style, string header, string stripe, string? body)
    {
        using var workbook = CreateWorkbook();
        using var table = Author(workbook, new("createTable", "Data", "A1:B3", Type: style));
        using (var document = SpreadsheetDocument.Open(table, true))
        {
            using var themeSource = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
            using var presentation = PresentationDocument.Open(themeSource, false);
            using var source = presentation.PresentationPart!.SlideMasterParts.Single().ThemePart!.GetStream();
            var part = document.WorkbookPart!.AddNewPart<ThemePart>();
            part.FeedData(source);
            var theme = part.Theme!;
            var scheme = theme.ThemeElements!.ColorScheme!;
            scheme.GetFirstChild<Drawing.Accent1Color>()!.GetFirstChild<Drawing.RgbColorModelHex>()!.Val = "FF0000";
            scheme.GetFirstChild<Drawing.Accent3Color>()!.GetFirstChild<Drawing.RgbColorModelHex>()!.Val = "0000FF";
            theme.Save();
        }

        table.Position = 0;
        var info = Assert.Single(BrowserWorkbook.Read(table)[0].Layout.Tables!);
        Assert.Equal(new BrowserTableThemeColors(header, stripe, body), info.ThemeColors);
    }

    [Fact]
    public void CreatesUniqueHeadersAndRequiresAnExactMatchToTheReviewedRenames()
    {
        using var workbook = CreateWorkbook();
        var longName = new string('x', 253) + "😀";
        var shortened = new string('x', 253) + "2";
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            var row = GetSheet(document).Worksheet!.Descendants<Row>().First();
            row.RemoveAllChildren<Cell>();
            string[] names = ["a", "b", "B", "b2", "", "Column", "Column", "Column5", longName, longName, "ῃ", "ῌ"];
            for (var index = 0; index < names.Length; index++)
            {
                if (names[index] == "")
                    continue;
                row.Append(new Cell
                {
                    CellReference = $"{(char)('A' + index)}1", DataType = CellValues.InlineString,
                    InlineString = new InlineString(new Text(names[index]))
                });
            }
        }

        BrowserTableHeaderRename[] preview = [
            new("C1", "B", "B3"), new("G1", "Column", "Column2"),
            new("J1", longName, shortened), new("L1", "ῌ", "ῌ2")
        ];
        var command = new BrowserWorkbookEdit("createTable", "Data", "A1:L2", HeaderRenames: preview);
        Assert.Contains("differ from the preview", Assert.Throws<InvalidDataException>(() =>
            Author(workbook, command with { HeaderRenames = null })).Message);
        Assert.Contains("differ from the preview", Assert.Throws<InvalidDataException>(() =>
            Author(workbook, command with { HeaderRenames = preview[1..] })).Message);
        using var created = Author(workbook, command);
        string[] expected = ["a", "b", "B3", "b2", "Column6", "Column", "Column2", "Column5",
            longName, shortened, "ῃ", "ῌ2"];
        using (var document = SpreadsheetDocument.Open(created, false))
        {
            var table = Assert.Single(GetSheet(document).TableDefinitionParts).Table!;
            Assert.Equal(expected, table.TableColumns!.Elements<TableColumn>().Select(column => column.Name!.Value));
            Assert.Empty(new OpenXmlValidator().Validate(document));
        }
        created.Position = 0;
        var result = BrowserWorkbook.Read(created)[0];
        Assert.Equal(expected, result.Cells.Where(cell => cell.Address.EndsWith('1')).Select(cell => cell.Value));
        Assert.Equal("12", Assert.Single(result.Cells, cell => cell.Address == "A2").Value);
    }

    [Fact]
    public void RejectsRenamingADuplicateRichTextHeader()
    {
        using var workbook = CreateWorkbook();
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            GetSheet(document).Worksheet!.Descendants<Row>().First().Append(new Cell
            {
                CellReference = "B1", DataType = CellValues.InlineString,
                InlineString = new InlineString(new Run(new RunProperties(new Bold()), new Text("Revenue")))
            });
        }
        Assert.Contains("B1 is read-only", Assert.Throws<InvalidDataException>(() =>
            Author(workbook, new("createTable", "Data", "A1:B2"))).Message);
    }

    [Fact]
    public void KeepsValuesAndColumnIdentityWhenResizingAHeaderlessTable()
    {
        using var workbook = CreateWorkbook();
        using var created = Author(workbook, new("createTable", "Data", "A1:B3", Header: false));
        using var resized = Author(created, new("resizeTable", "Data", "B2:C4"));
        using var document = SpreadsheetDocument.Open(resized, false);
        var sheet = GetSheet(document);
        var table = Assert.Single(sheet.TableDefinitionParts).Table!;
        Assert.Equal("Table1", table.DisplayName!.Value);
        Assert.Equal(0U, table.HeaderRowCount!.Value);
        Assert.Null(table.AutoFilter);
        Assert.Equal("B2:C4", table.Reference!.Value);
        Assert.Equal(["Column2", "Column3"], table.TableColumns!.Elements<TableColumn>().Select(column => column.Name!.Value));
        Assert.Equal([2U, 3U], table.TableColumns!.Elements<TableColumn>().Select(column => column.Id!.Value));
        Assert.Equal("4", Assert.Single(sheet.Worksheet!.Descendants<Cell>(), cell => cell.CellReference == "C2").CellValue!.Text);
        Assert.Empty(new OpenXmlValidator().Validate(document));
    }

    [Fact]
    public void AddsBorderToEveryCellAndPreservesExistingFormatting()
    {
        using var workbook = CreateWorkbook();
        using var formatted = BrowserWorkbook.Apply(workbook, [new("Data", "A2", "",
            Format: new(Bold: true, Fill: "#ABCDEF", NumberFormat: "number"), FormatOnly: true)]);
        using var bordered = Author(formatted, new("border", "Data", "A2:B3", Color: "#714a9c"));
        var browserSheet = BrowserWorkbook.Read(bordered)[0];
        var selected = browserSheet.Cells.Where(cell => cell.Address is "A2" or "A3" or "B2" or "B3").ToArray();
        Assert.Equal(4, selected.Length);
        foreach (var cell in selected)
        {
            var appearance = browserSheet.Layout.Appearances[cell.AppearanceId!.Value];
            Assert.Equal("1px solid #714A9C", appearance.Top);
            Assert.Equal(appearance.Top, appearance.Bottom);
            Assert.Equal(appearance.Top, appearance.Left);
            Assert.Equal(appearance.Top, appearance.Right);
        }
        var original = Assert.Single(selected, cell => cell.Address == "A2");
        Assert.Equal("12", original.Value);
        Assert.True(original.Format!.Bold);
        Assert.Equal("#ABCDEF", original.Format.Fill);
        Assert.Equal("number", original.Format.NumberFormat);
        Assert.Null(Assert.Single(browserSheet.Cells, cell => cell.Address == "C2").AppearanceId);

        using var repeated = Author(bordered, new("border", "Data", "A2:B3", Color: "#714A9C"));
        bordered.Position = 0;
        using var first = SpreadsheetDocument.Open(bordered, false);
        using var second = SpreadsheetDocument.Open(repeated, false);
        Assert.Equal(first.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.OuterXml,
            second.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.OuterXml);
        Assert.Empty(new OpenXmlValidator().Validate(second));
    }

    [Fact]
    public void AddsBorderToAnEmptyCellInAWorkbookWithoutStyles()
    {
        using var workbook = CreateWorkbook();
        using var bordered = Author(workbook, new("border", "Summary", "B3", Color: "#FFFFFF"));
        var result = BrowserWorkbook.Read(bordered)[1];
        var cell = Assert.Single(result.Cells);
        Assert.Equal("B3", cell.Address);
        Assert.Equal("1px solid #FFFFFF", result.Layout.Appearances[cell.AppearanceId!.Value].Top);
        bordered.Position = 0;
        using var document = SpreadsheetDocument.Open(bordered, false);
        Assert.Empty(new OpenXmlValidator().Validate(document));
    }

    [Fact]
    public void RejectsOverlapsNamesAndCrossSheetStructuredReferences()
    {
        using var workbook = CreateWorkbook();
        using var table = Author(workbook, new("createTable", "Data", "A1:B3", Name: "Sales"));
        Assert.Throws<InvalidDataException>(() => Author(table, new("createTable", "Data", "B3:D5")));
        Assert.Throws<InvalidDataException>(() => Author(table, new("createTable", "Summary", "A1:B3", Name: "sales")));
        Assert.Throws<InvalidDataException>(() => Author(table, new("createTable", "Summary", "A1:B3", Name: "R99C1")));
        Assert.Throws<InvalidDataException>(() => Author(table, new("border", "Data", "A2", Color: "white")));

        table.Position = 0;
        using var copy = new MemoryStream();
        table.CopyTo(copy);
        copy.Position = 0;
        using (var document = SpreadsheetDocument.Open(copy, true))
        {
            var summary = GetSheet(document, "Summary");
            summary.Worksheet!.GetFirstChild<SheetData>()!.Append(new Row(new Cell
            {
                CellReference = "D1", CellFormula = new CellFormula("SUM(sales[Revenue])"), CellValue = new CellValue("12")
            }) { RowIndex = 1U });
        }
        copy.Position = 0;
        Assert.Contains("dependent formulas", Assert.Throws<InvalidDataException>(() =>
            Author(copy, new("deleteTable", "Data", "B2"))).Message);
        Assert.Contains("dependent formulas", Assert.Throws<InvalidDataException>(() =>
            Author(copy, new("resizeTable", "Data", "A1:B4"))).Message);
        using var styled = Author(copy, new("styleTable", "Data", "B2", Type: "TableStyleLight1"));
        Assert.Equal("TableStyleLight1", Assert.Single(BrowserWorkbook.Read(styled)[0].Layout.Tables!).Style);
    }

    private static MemoryStream Author(Stream input, BrowserWorkbookEdit edit)
    {
        input.Position = 0;
        return BrowserWorkbook.Author(input, edit);
    }

    private static WorksheetPart GetSheet(SpreadsheetDocument document, string name = "Data")
    {
        var book = document.WorkbookPart!;
        var sheet = book.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == name);
        return (WorksheetPart)book.GetPartById(sheet.Id!);
    }

    private static MemoryStream CreateWorkbook()
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            book.Workbook = new Workbook(new Sheets());
            var data = AddSheet(book, "Data", 1);
            AddSheet(book, "Summary", 2);
            var strings = book.AddNewPart<SharedStringTablePart>();
            strings.SharedStringTable = new SharedStringTable(new SharedStringItem(new Text("Revenue")));
            data.Worksheet!.GetFirstChild<SheetData>()!.Append(
                new Row(new Cell { CellReference = "A1", DataType = CellValues.SharedString, CellValue = new("0") }) { RowIndex = 1 },
                new Row(new Cell { CellReference = "A2", CellValue = new("12") },
                    new Cell { CellReference = "C2", CellValue = new("4") }) { RowIndex = 2 });
        }
        stream.Position = 0;
        return stream;
    }

    private static WorksheetPart AddSheet(WorkbookPart book, string name, uint id)
    {
        var part = book.AddNewPart<WorksheetPart>();
        part.Worksheet = new Worksheet(new SheetData());
        book.Workbook!.Sheets!.Append(new Sheet { Name = name, SheetId = id, Id = book.GetIdOfPart(part) });
        return part;
    }
}
