using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookPackageTests
{
    [Fact]
    public void ApplyEditsBothVisibleSheetsAndClearsTheStaleFormulaCache()
    {
        using var input = CreateWorkbook();
        var sheets = BrowserWorkbook.Read(input);

        Assert.Equal(["Inputs", "Summary"], sheets.Select(sheet => sheet.Name));
        Assert.Equal(new BrowserCell("A1", "3", null, false), CellAt(sheets[0], "A1"));
        Assert.Equal(new BrowserCell("B1", "6", "=Inputs!A1*2", true), CellAt(sheets[1], "B1"));

        input.Position = 0;
        using var updated = BrowserWorkbook.Apply(input, [new("Inputs", "A1", "5"), new("Summary", "A1", "Revised")]);
        sheets = BrowserWorkbook.Read(updated);

        Assert.Equal(["Inputs", "Summary"], sheets.Select(sheet => sheet.Name));
        Assert.Equal(new BrowserCell("A1", "5", null, false), CellAt(sheets[0], "A1"));
        Assert.Equal(new BrowserCell("A1", "Revised", null, false), CellAt(sheets[1], "A1"));
        Assert.Equal(new BrowserCell("B1", "", "=Inputs!A1*2", true), CellAt(sheets[1], "B1"));

        updated.Position = 0;
        using var document = SpreadsheetDocument.Open(updated, false);
        var workbook = document.WorkbookPart!;
        var workbookRoot = workbook.Workbook!;
        var packageSheets = workbookRoot.Sheets!.Elements<Sheet>();
        var hidden = Assert.Single(packageSheets, sheet => sheet.Name?.Value == "Notes");
        Assert.Equal(SheetStateValues.Hidden, hidden.State!.Value);
        var notes = (WorksheetPart)workbook.GetPartById(hidden.Id!.Value!);
        Assert.Equal("Private notes", Assert.Single(notes.Worksheet!.Descendants<Cell>()).InlineString!.InnerText);
        var summary = Assert.Single(packageSheets, sheet => sheet.Name?.Value == "Summary");
        var summaryPart = (WorksheetPart)workbook.GetPartById(summary.Id!.Value!);
        var formula = Assert.Single(summaryPart.Worksheet!.Descendants<Cell>(), cell => cell.CellReference?.Value == "B1");
        Assert.Equal("Inputs!A1*2", formula.CellFormula!.Text);
        Assert.Null(formula.CellValue);
        Assert.True(workbookRoot.CalculationProperties!.FullCalculationOnLoad!.Value);
        Assert.Equal(CalculateModeValues.Manual, workbookRoot.CalculationProperties.CalculationMode!.Value);
        Assert.Equal("CellBridge tests", document.ExtendedFilePropertiesPart!.Properties!.Company!.Text);
    }

    [Theory]
    [InlineData("Notes", "A1")]
    [InlineData("Summary", "A1")]
    [InlineData("Inputs", "B1")]
    [InlineData("Inputs", "C1")]
    public void ApplyRejectsHiddenProtectedAndMergedCells(string sheet, string address)
    {
        using var input = CreateWorkbook(protectSummary: true);
        var sheets = BrowserWorkbook.Read(input);
        Assert.True(CellAt(sheets[0], "B1").ReadOnly);
        Assert.Contains(new BrowserReadOnlyRange(1, 2, 1, 3), sheets[0].ReadOnlyRanges);
        Assert.True(sheets[1].ReadOnly);
        Assert.True(CellAt(sheets[1], "A1").ReadOnly);

        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(input, [new(sheet, address, "Blocked")]));
    }

    [Fact]
    public void ApplyRejectsFormulaCells()
    {
        using var input = CreateWorkbook();
        var sheets = BrowserWorkbook.Read(input);
        Assert.True(CellAt(sheets[1], "B1").ReadOnly);

        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(input, [new("Summary", "B1", "Blocked")]));
    }

    private static BrowserCell CellAt(BrowserSheet sheet, string address) =>
        Assert.Single(sheet.Cells, cell => cell.Address == address);

    private static MemoryStream CreateWorkbook(bool protectSummary = false)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            document.AddExtendedFilePropertiesPart().Properties = new Properties(new Company("CellBridge tests"));
            workbook.Workbook = new Workbook(new Sheets(), new CalculationProperties
                { CalculationId = 191029U, CalculationMode = CalculateModeValues.Manual });

            var inputs = AddSheet(workbook, 1, "Inputs", new Cell { CellReference = "A1", CellValue = new CellValue("3") },
                TextCell("B1", "Merged label"));
            inputs.Append(new MergeCells(new MergeCell { Reference = "B1:C1" }));

            var summary = AddSheet(workbook, 2, "Summary", TextCell("A1", "Totals"),
                new Cell { CellReference = "B1", CellFormula = new CellFormula("Inputs!A1*2"), CellValue = new CellValue("6") });
            if (protectSummary)
                summary.Append(new SheetProtection { Sheet = true });

            AddSheet(workbook, 3, "Notes", TextCell("A1", "Private notes"));
            workbook.Workbook.Sheets!.Elements<Sheet>().Last().State = SheetStateValues.Hidden;
        }
        stream.Position = 0;
        return stream;
    }

    private static Worksheet AddSheet(WorkbookPart workbook, uint id, string name, params Cell[] cells)
    {
        var part = workbook.AddNewPart<WorksheetPart>();
        part.Worksheet = new Worksheet(new SheetData(new Row(cells) { RowIndex = 1U }));
        workbook.Workbook!.Sheets!.Append(new Sheet { Id = workbook.GetIdOfPart(part), SheetId = id, Name = name });
        return part.Worksheet;
    }

    private static Cell TextCell(string address, string value) =>
        new() { CellReference = address, DataType = CellValues.InlineString, InlineString = new InlineString(new Text(value)) };
}
