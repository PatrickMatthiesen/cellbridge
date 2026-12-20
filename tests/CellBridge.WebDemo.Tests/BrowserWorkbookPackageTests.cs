using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookPackageTests
{
    [Fact]
    public void ReadClipsTableInputsToTheGridAndOmitsReadOnlyTables()
    {
        using var input = CreateWorkbook(protectSummary: true);
        using (var document = SpreadsheetDocument.Open(input, true))
        {
            var workbook = document.WorkbookPart!;
            var sheets = workbook.Workbook!.Sheets!.Elements<Sheet>().ToArray();
            var inputs = (WorksheetPart)workbook.GetPartById(sheets[0].Id!.Value!);
            var summary = (WorksheetPart)workbook.GetPartById(sheets[1].Id!.Value!);
            AddTable(inputs, 1, "DW9999:DY10002", "First", "Second", "Third");
            AddTable(inputs, 2, "EA1:EA2", "Outside");
            AddTable(summary, 3, "D1:D3", "Protected");
        }

        input.Position = 0;
        var sheetsInGrid = BrowserWorkbook.Read(input);
        var inputsInGrid = sheetsInGrid[0];
        Assert.False(inputsInGrid.ReadOnly);
        Assert.Equal(new BrowserReadOnlyRange(9999, 127, 10000, 128), Assert.Single(inputsInGrid.Layout.TableInputs!));
        Assert.Contains(new BrowserReadOnlyRange(9999, 127, 9999, 128), inputsInGrid.ReadOnlyRanges);
        Assert.DoesNotContain(inputsInGrid.ReadOnlyRanges, range => range.EndRow == 10000 && range.EndColumn == 128);
        Assert.True(sheetsInGrid[1].ReadOnly);
        Assert.Null(sheetsInGrid[1].Layout.TableInputs);

        input.Position = 0;
        using var saved = BrowserWorkbook.Apply(input, [new("Inputs", "DX10000", "=1+2")]);
        Assert.Equal("=1+2", CellAt(BrowserWorkbook.Read(saved)[0], "DX10000").Value);
    }

    [Fact]
    public void PreviewMatchesSavedValuesForEditedFormulasAndTheirDependencies()
    {
        using var original = CreateWorkbook();
        using var input = BrowserWorkbook.Apply(original, [new("Inputs", "A2", "=A1+1", Formula: true)]);
        BrowserChange[] changes =
        [
            new("Inputs", "A1", "5"),
            new("Inputs", "A2", "=A1*3", Formula: true, Format: new(Bold: true)),
            new("Inputs", "A3", "=A2+1", Formula: true)
        ];

        var preview = BrowserWorkbook.Preview(input, changes);
        input.Position = 0;
        using var edited = BrowserWorkbook.Apply(input, changes);
        var saved = BrowserWorkbook.Read(edited);

        Assert.Equal(saved.Select(sheet => sheet.Name), preview.Select(sheet => sheet.Name));
        Assert.Equal(saved.SelectMany(sheet => sheet.Cells).Select(CellValue),
            preview.SelectMany(sheet => sheet.Cells).Select(CellValue));
        Assert.Equal("15", CellAt(preview[0], "A2").Value);
        Assert.Equal("16", CellAt(preview[0], "A3").Value);
        Assert.Equal("10", CellAt(preview[1], "B1").Value);

        input.Position = 0;
        var reopened = BrowserWorkbook.Read(input);
        Assert.Equal("4", CellAt(reopened[0], "A2").Value);
        Assert.DoesNotContain(reopened[0].Cells, cell => cell.Address == "A3");
        Assert.Equal("6", CellAt(reopened[1], "B1").Value);
    }

    [Theory]
    [InlineData("Notes", "A1", "Blocked", false)]
    [InlineData("inputs", "A1", "Blocked", false)]
    [InlineData("Inputs", "DY1", "Blocked", false)]
    [InlineData("Inputs", "C1", "Blocked", false)]
    [InlineData("Inputs", "A1", "=Notes!A1", true)]
    public void PreviewRejectsTheSameUnsupportedChangesAsApply(string sheet, string address, string value, bool formula)
    {
        using var input = CreateWorkbook();
        BrowserChange[] changes = [new(sheet, address, value, formula)];
        var apply = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(input, changes));
        input.Position = 0;
        var preview = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(input, changes));
        Assert.Equal(apply.Message, preview.Message);
    }

    [Theory]
    [InlineData("3", "42")]
    [InlineData("5", "")]
    public void PreviewUsesSavedFormulaCachesOnlyWhenValuesAreUnchanged(string inputValue, string cachedValue)
    {
        using var input = CreateWorkbook(includeUnsupportedFormula: true);
        BrowserChange[] changes = [new("Inputs", "A1", inputValue)];

        var preview = BrowserWorkbook.Preview(input, changes);
        input.Position = 0;
        using var edited = BrowserWorkbook.Apply(input, changes);
        var saved = BrowserWorkbook.Read(edited);

        var formula = CellAt(preview[1], "C1");
        Assert.False(formula.Calculated);
        Assert.Equal(cachedValue, formula.Value);
        Assert.Equal(CellAt(saved[1], "C1"), formula);
    }

    [Fact]
    public void PreviewHidesStaleArrayResultsWithoutChangingTheWorkbook()
    {
        using var input = CreateWorkbook();
        using (var document = SpreadsheetDocument.Open(input, true))
        {
            var workbook = document.WorkbookPart!;
            var summary = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(item => item.Name?.Value == "Summary");
            var worksheet = ((WorksheetPart)workbook.GetPartById(summary.Id!.Value!)).Worksheet!;
            var row = worksheet.GetFirstChild<SheetData>()!.GetFirstChild<Row>()!;
            row.Append(
                new Cell(new CellFormula("Inputs!A1*{1,2}") { FormulaType = CellFormulaValues.Array, Reference = "C1:D1" },
                    new CellValue("3")) { CellReference = "C1" },
                new Cell(new CellValue("6")) { CellReference = "D1" });
        }

        input.Position = 0;
        var original = input.ToArray();
        BrowserChange[] changes = [new("Inputs", "A1", "5")];
        var preview = BrowserWorkbook.Preview(input, changes);
        input.Position = 0;
        using var edited = BrowserWorkbook.Apply(input, changes);
        var saved = BrowserWorkbook.Read(edited);

        Assert.Equal(CellAt(saved[1], "C1"), CellAt(preview[1], "C1"));
        Assert.Equal(CellAt(saved[1], "D1"), CellAt(preview[1], "D1"));
        Assert.Equal("", CellAt(preview[1], "C1").Value);
        Assert.Equal(new BrowserCell("D1", "", null, true, RawType: "blank"), CellAt(preview[1], "D1"));
        Assert.Equal(original, input.ToArray());
    }

    [Fact]
    public void PreviewEnforcesTheGridCharacterLimitForScalarCells()
    {
        const string message = "This workbook has too much data for the browser grid.";
        using var input = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(input, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            workbook.Workbook = new Workbook(new Sheets());
            workbook.AddNewPart<SharedStringTablePart>().SharedStringTable =
                new SharedStringTable(new SharedStringItem(new Text(new string('t', 32_767))));
            var data = AddSheet(workbook, 1, "Inputs").GetFirstChild<SheetData>()!;
            data.RemoveAllChildren();
            for (var index = 1u; index <= 129u; index++)
            {
                var cell = new Cell(new CellValue("0")) { CellReference = $"A{index}", DataType = CellValues.SharedString };
                data.Append(new Row(cell) { RowIndex = index });
            }
        }

        input.Position = 0;
        Assert.Equal(message, Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(input, [])).Message);
    }

    [Fact]
    public void ReadProjectsCanonicalAddressesForExplicitAndInferredCoordinates()
    {
        using var input = CreateWorkbook();
        using (var document = SpreadsheetDocument.Open(input, true))
        {
            var workbook = document.WorkbookPart!;
            var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(item => item.Name?.Value == "Inputs");
            var row = ((WorksheetPart)workbook.GetPartById(sheet.Id!.Value!)).Worksheet!.Descendants<Row>().First();
            row.RowIndex = null;
            row.Elements<Cell>().First().CellReference = "$a$01";
            row.Elements<Cell>().Last().CellReference = null;
        }

        input.Position = 0;
        var cells = BrowserWorkbook.Read(input)[0].Cells;
        Assert.Equal(["A1", "B1"], cells.Select(cell => cell.Address));
        Assert.Equal(["3", "Merged label"], cells.Select(cell => cell.Value));
    }

    [Fact]
    public void ApplyEditsBothVisibleSheetsAndClearsTheStaleFormulaCache()
    {
        using var input = CreateWorkbook();
        var sheets = BrowserWorkbook.Read(input);

        Assert.Equal(["Inputs", "Summary"], sheets.Select(sheet => sheet.Name));
        Assert.Equal(new BrowserCell("A1", "3", null, false, RawType: "number"), CellAt(sheets[0], "A1"));
        Assert.Equal(new BrowserCell("B1", "6", "=Inputs!A1*2", false, true, "formula", ResultType: "number"), CellAt(sheets[1], "B1"));

        input.Position = 0;
        using var updated = BrowserWorkbook.Apply(input, [new("Inputs", "A1", "5"), new("Summary", "A1", "Revised")]);
        sheets = BrowserWorkbook.Read(updated);

        Assert.Equal(["Inputs", "Summary"], sheets.Select(sheet => sheet.Name));
        Assert.Equal(new BrowserCell("A1", "5", null, false, RawType: "number"), CellAt(sheets[0], "A1"));
        Assert.Equal(new BrowserCell("A1", "Revised", null, false, RawType: "string"), CellAt(sheets[1], "A1"));
        Assert.Equal(new BrowserCell("B1", "10", "=Inputs!A1*2", false, true, "formula", ResultType: "number"), CellAt(sheets[1], "B1"));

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
    public void ReadsLayoutAndPreservesItWhenAnOrdinaryCellChanges()
    {
        using var input = CreateWorkbook();
        var original = BrowserWorkbook.Read(input)[0].Layout;
        Assert.False(original.ShowGridLines);
        Assert.Equal(17, original.DefaultRowHeight);
        Assert.Equal(9.5, original.DefaultColumnWidth);
        Assert.Equal(36, original.RowHeights[1]);
        Assert.Equal(28.5, original.ColumnWidths[2]);
        Assert.Equal(0, original.ColumnWidths[4]);
        Assert.Equal(new BrowserReadOnlyRange(1, 2, 1, 3), Assert.Single(original.Merges));

        input.Position = 0;
        using var edited = BrowserWorkbook.Apply(input, [new("Inputs", "A1", "5")]);
        var worksheet = BrowserWorkbook.Read(edited)[0];
        Assert.Equal("5", CellAt(worksheet, "A1").Value);
        Assert.Equal(original.Merges, worksheet.Layout.Merges);
        Assert.Equal(original.RowHeights, worksheet.Layout.RowHeights);
        Assert.Equal(original.ColumnWidths, worksheet.Layout.ColumnWidths);
        Assert.False(worksheet.Layout.ShowGridLines);
    }

    [Fact]
    public void ApplyRejectsOverwritingUnsupportedFormulaCells()
    {
        using var input = CreateWorkbook(includeUnsupportedFormula: true);
        var sheets = BrowserWorkbook.Read(input);
        Assert.True(CellAt(sheets[1], "C1").ReadOnly);

        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(input, [new("Summary", "C1", "Blocked")]));
    }

    private static BrowserCell CellAt(BrowserSheet sheet, string address) =>
        Assert.Single(sheet.Cells, cell => cell.Address == address);

    private static BrowserCell CellValue(BrowserCell cell) => cell with { Format = null, AppearanceId = null };

    private static MemoryStream CreateWorkbook(bool protectSummary = false, bool includeUnsupportedFormula = false)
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
            inputs.PrependChild(new SheetViews(new SheetView { WorkbookViewId = 0U, ShowGridLines = false }));
            inputs.InsertAfter(new SheetFormatProperties { DefaultRowHeight = 17D, DefaultColumnWidth = 9.5D }, inputs.SheetViews);
            inputs.InsertBefore(new Columns(
                new Column { Min = 2U, Max = 3U, Width = 28.5D, CustomWidth = true },
                new Column { Min = 4U, Max = 4U, Hidden = true }), inputs.GetFirstChild<SheetData>());
            var inputRow = inputs.GetFirstChild<SheetData>()!.GetFirstChild<Row>()!;
            inputRow.Height = 36D;
            inputRow.CustomHeight = true;
            inputs.Append(new MergeCells(new MergeCell { Reference = "B1:C1" }));

            var summary = AddSheet(workbook, 2, "Summary", TextCell("A1", "Totals"),
                new Cell { CellReference = "B1", CellFormula = new CellFormula("Inputs!A1*2"), CellValue = new CellValue("6") });
            if (includeUnsupportedFormula)
                summary.GetFirstChild<SheetData>()!.GetFirstChild<Row>()!.Append(
                    new Cell { CellReference = "C1", CellFormula = new CellFormula("INDIRECT(\"A1\")"), CellValue = new CellValue("42") });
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

    private static void AddTable(WorksheetPart sheet, uint id, string reference, params string[] names)
    {
        var part = sheet.AddNewPart<TableDefinitionPart>();
        var name = "Table" + id;
        part.Table = new Table(new TableColumns(names.Select((column, index) =>
            new TableColumn { Id = (uint)index + 1, Name = column })) { Count = (uint)names.Length })
        {
            Id = id, Name = name, DisplayName = name, Reference = reference
        };
        var worksheet = sheet.Worksheet!;
        var tables = worksheet.GetFirstChild<TableParts>() ?? worksheet.AppendChild(new TableParts());
        tables.Append(new TablePart { Id = sheet.GetIdOfPart(part) });
        tables.Count = (uint)tables.ChildElements.Count;
    }
}
