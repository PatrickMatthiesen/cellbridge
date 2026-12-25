using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookProjectionTests
{
    [Theory]
    [InlineData("2", false, "256")]
    [InlineData("", true, "256")]
    [InlineData("9", false, "263")]
    public void CalculatedPreviewMatchesFullProjectionAndReopenedResults(string value, bool formatOnly, string total)
    {
        using var source = CreateWorkbook();
        var original = source.ToArray();
        BrowserChange[] changes =
        [
            new("Inputs", "A1", value, Format: formatOnly ? new(Bold: true) : null, FormatOnly: formatOnly)
        ];

        var full = BrowserWorkbook.Preview(source, changes);
        source.Position = 0;
        var calculated = BrowserWorkbook.Preview(source, changes, calculatedOnly: true);
        Assert.Equal(264, full.Sum(sheet => sheet.Cells.Length));
        Assert.Equal(full.SelectMany(sheet => sheet.Cells).Where(cell => cell.Calculated),
            calculated.SelectMany(sheet => sheet.Cells));
        Assert.Equal([total, total, "#DIV/0!"], calculated[0].Cells.Select(cell => cell.Value));
        Assert.Equal(["384", "384", "#DIV/0!"], calculated[1].Cells.Select(cell => cell.Value));
        Assert.Equal(original, source.ToArray());

        source.Position = 0;
        using var saved = BrowserWorkbook.Apply(source, changes);
        if (value == "2")
            Assert.Equal(original, saved.ToArray());
        var reopened = BrowserWorkbook.Read(saved);
        Assert.Equal(calculated.SelectMany(sheet => sheet.Cells).Select(cell => cell.Value),
            reopened.SelectMany(sheet => sheet.Cells).Where(cell => cell.Calculated).Select(cell => cell.Value));

        saved.Position = 0;
        using var native = SpreadsheetDocument.Open(saved, false);
        var formula = native.WorkbookPart!.WorksheetParts.First().Worksheet!.Descendants<Cell>()
            .Single(cell => cell.CellReference == "B1");
        Assert.Equal(value == "9" ? null : "999", formula.CellValue?.Text);
    }

    [Fact]
    public void CalculatedPreviewKeepsScalarChartInputsUntilChartsAreRefreshed()
    {
        using var source = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(source, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            book.Workbook = new Workbook(new Sheets());
            AddSheet(book, 1, "Data", new SheetData(
                new Row(TextCell("A1", "Month"), TextCell("B1", "Amount")) { RowIndex = 1 },
                new Row(TextCell("A2", "Jan"), Number("B2", "3")) { RowIndex = 2 },
                new Row(TextCell("A3", "Feb"), Formula("B3", "B2*2")) { RowIndex = 3 }));
        }
        source.Position = 0;
        using var workbook = BrowserWorkbook.Author(source, new("addChart", "Data", "A1:B3", Type: "column"));
        var preview = Assert.Single(BrowserWorkbook.Preview(workbook, [new("Data", "B2", "7")], calculatedOnly: true));

        var cell = Assert.Single(preview.Cells);
        Assert.Equal("B3", cell.Address);
        Assert.Equal("14", cell.Value);
        var chart = Assert.Single(preview.Charts!);
        Assert.Equal(["Jan", "Feb"], chart.Labels);
        Assert.Equal(new double?[] { 7, 14 }, Assert.Single(chart.Series).Values);
        Assert.False(chart.UsesSavedData);
    }

    private static MemoryStream CreateWorkbook()
    {
        var workbook = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(workbook, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            book.Workbook = new Workbook(new Sheets());
            AddSheet(book, 1, "Inputs", CreateData("2"));
            AddSheet(book, 2, "Summary", CreateData("3"));
        }
        workbook.Position = 0;
        return workbook;
    }

    private static SheetData CreateData(string value)
    {
        var data = new SheetData();
        for (var index = 1u; index <= 128; index++)
        {
            var row = new Row(Number($"A{index}", value)) { RowIndex = index };
            switch (index)
            {
                case 1:
                    row.Append(Formula("B1", "SUM($A$1:$A$128)"), Formula("C1", "MEDIAN(A1:A128)"));
                    break;
                case 2:
                    row.Append(Formula("B2", "SUM($A$1:$A$128)"));
                    break;
                case 3:
                    row.Append(Formula("B3", "1/0"));
                    break;
            }
            data.Append(row);
        }
        return data;
    }

    private static void AddSheet(WorkbookPart book, uint id, string name, SheetData data)
    {
        var part = book.AddNewPart<WorksheetPart>();
        part.Worksheet = new Worksheet(data);
        book.Workbook!.Sheets!.Append(new Sheet { Id = book.GetIdOfPart(part), SheetId = id, Name = name });
    }

    private static Cell Number(string address, string value) => new(new CellValue(value)) { CellReference = address };

    private static Cell Formula(string address, string formula) =>
        new(new CellFormula(formula), new CellValue("999")) { CellReference = address };

    private static Cell TextCell(string address, string value) => new(new InlineString(new Text(value)))
    {
        CellReference = address, DataType = CellValues.InlineString
    };
}
