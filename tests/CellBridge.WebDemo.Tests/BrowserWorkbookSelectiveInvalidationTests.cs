using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookSelectiveInvalidationTests
{
    [Fact]
    public void ValueEditPreservesUntouchedRecordsAndInvalidatesOnlyDependentFormulas()
    {
        using var input = CreateWorkbook(book =>
        {
            AddSheet(book, "Sheet1", [Row(1, Number("A1", "3")), Row(2, Number("A2", "4"))]);
            AddSheet(book, "HiddenData", Enumerable.Range(1, 12_000).Select(index =>
                Row((uint)index, Number($"A{index}", index.ToString(CultureInfo.InvariantCulture)),
                    Number($"B{index}", (index * 17).ToString(CultureInfo.InvariantCulture)))), hidden: true);
            AddSheet(book, "Independent", [Row(1, Number("A1", "11"), Formula("B1", "SUM(A1:A10)", "11"))]);
            AddSheet(book, "Dependent", [Row(1, Formula("A1", "Sheet1!A1*2", "6"), Formula("B1", "Sheet1!A2", "4"))]);
            AddSheet(book, "Chain", [Row(1, Formula("A1", "Dependent!A1+10", "16"))]);
        });
        var original = input.ToArray();
        using var package = new ExcelPackage(original, BrowserWorkbook.Limits, new(BrowserWorkbook.Limits.MaxSessionBytes),
            requireStandardWorkbook: true);
        Assert.False(package.SheetPartMayContainFormulas(2));
        Assert.Null(package.LoadedWorksheetRoot(2));
        Assert.True(package.SheetPartMayContainFormulas(3));
        Assert.Null(package.LoadedWorksheetRoot(3));

        using var saved = BrowserWorkbook.Apply(input,
            [new("Sheet1", "A1", "5"), new("Sheet1", "A2", "", Format: new(Bold: true), FormatOnly: true)]);
        var updated = saved.ToArray();
        AssertRetainedRecord(original, updated, package.SheetPath(2));
        AssertRetainedRecord(original, updated, package.SheetPath(3));

        using var document = OpenSaved(saved);
        Assert.Equal("11", FindCell(document, "Independent", "B1").CellValue!.Text);
        AssertInvalidated(FindCell(document, "Dependent", "A1"));
        Assert.Equal("4", FindCell(document, "Dependent", "B1").CellValue!.Text);
        AssertInvalidated(FindCell(document, "Chain", "A1"));
    }

    [Theory]
    [InlineData("A2", "5", null)]
    [InlineData("B2", null, "3")]
    public void ResolvesNamedRangesAndTableColumns(string address, string? namedCache, string? tableCache)
    {
        using var input = CreateWorkbook(book =>
        {
            var data = AddSheet(book, "Data log",
                [Row(1, Label("A1", "Amount"), Label("B1", "Units")), Row(2, Number("A2", "3"), Number("B2", "5"))]);
            var table = data.AddNewPart<TableDefinitionPart>();
            table.Table = new Table(new TableColumns(new TableColumn { Id = 1U, Name = "Amount" },
                new TableColumn { Id = 2U, Name = "Units" }) { Count = 2U })
            {
                Id = 1U, Name = "Sales", DisplayName = "Sales", Reference = "A1:B2"
            };
            data.Worksheet!.Append(new TableParts(new TablePart { Id = data.GetIdOfPart(table) }) { Count = 1U });
            AddSheet(book, "Summary", [Row(1, Formula("A1", "SUM(MyNamedRange)", "5"), Formula("B1", "SUM(Sales[Amount])", "3"))]);
            book.Workbook!.AddChild(new DefinedNames(new DefinedName("'Data log'!$B$2:$B$3") { Name = "MyNamedRange" }));
        });

        using var saved = BrowserWorkbook.Apply(input, [new("Data log", address, "8")]);
        using var document = OpenSaved(saved);
        Assert.Equal(namedCache, FindCell(document, "Summary", "A1").CellValue?.Text);
        Assert.Equal(tableCache, FindCell(document, "Summary", "B1").CellValue?.Text);
    }

    [Theory]
    [InlineData("INDIRECT(\"A1\")")]
    [InlineData("HYPERLINK(\"https://example.com\")")]
    [InlineData("TODAY()")]
    [InlineData("RAND()")]
    [InlineData("'[1]Other'!A1")]
    [InlineData("SUM(MissingName)")]
    [InlineData("SUM(MissingTable[Amount])")]
    public void IneligibleFormulaInvalidatesItsSheetAndDownstreamFormulas(string text)
    {
        using var input = CreateWorkbook(book =>
        {
            AddSheet(book, "Sheet1", [Row(1, Number("A1", "3")), Row(2, Number("A2", "4"))]);
            AddSheet(book, "Fallback", [Row(1, Formula("A1", text, "3"), Formula("B1", "2+2", "4"))]);
            AddSheet(book, "Downstream", [Row(1, Formula("A1", "Fallback!B1*2", "8"), Formula("B1", "Sheet1!A2", "4"))]);
        });

        using var saved = BrowserWorkbook.Apply(input, [new("Sheet1", "A1", "5")]);
        using var document = OpenSaved(saved);
        AssertInvalidated(FindCell(document, "Fallback", "A1"));
        AssertInvalidated(FindCell(document, "Fallback", "B1"));
        AssertInvalidated(FindCell(document, "Downstream", "A1"));
        Assert.Equal("4", FindCell(document, "Downstream", "B1").CellValue!.Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CalculatedRangeInvalidationReachesFormulasThatOnlyReferenceAResultCell(bool dataTable)
    {
        using var input = CreateWorkbook(book =>
        {
            AddSheet(book, "Sheet1", [Row(1, Number("A1", "3"))]);
            var anchor = Formula("A1", "1+1", "2");
            anchor.CellFormula!.FormulaType = dataTable ? CellFormulaValues.DataTable : CellFormulaValues.Array;
            anchor.CellFormula.Reference = "A1:B1";
            var result = Number("B1", "1");
            result.DataType = CellValues.Boolean;
            AddSheet(book, "Calculated", [Row(1, anchor, result)]);
            AddSheet(book, "Downstream", [Row(1, Formula("A1", "SUM(Calculated!B1:C1)", "1"))]);
        });

        using var saved = BrowserWorkbook.Apply(input, [new("Sheet1", "A1", "5")]);
        using var document = OpenSaved(saved);
        AssertInvalidated(FindCell(document, "Calculated", "A1"));
        var result = FindCell(document, "Calculated", "B1");
        Assert.Null(result.CellValue);
        Assert.Null(result.DataType);
        AssertInvalidated(FindCell(document, "Downstream", "A1"));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SpillGrowthInvalidatesDependentsOutsideTheSavedRange(bool hasSavedRange)
    {
        using var input = CreateWorkbook(book =>
        {
            AddSheet(book, "Sheet1", [Row(1, Number("A1", "1"))]);
            AddSheet(book, "Summary", [Row(1, Formula("C1", "Calc!B2", "0"),
                Formula("D1", "SUM(Calc!B2:B3)", "0")), Row(2, Formula("C2", "C1+1", "1"))]);
            var anchor = Formula("B1", "_xlfn.SEQUENCE(Sheet1!A1)", "1");
            if (hasSavedRange)
            {
                anchor.CellFormula!.FormulaType = CellFormulaValues.Array;
                anchor.CellFormula.Reference = "B1:B1";
            }
            AddSheet(book, "Calc", [Row(1, anchor)]);
            AddSheet(book, "Independent", [Row(1, Number("A1", "11"), Formula("D1", "Independent!A1+1", "12"))]);
        });
        var original = input.ToArray();
        using var package = new ExcelPackage(original, BrowserWorkbook.Limits, new(BrowserWorkbook.Limits.MaxSessionBytes),
            requireStandardWorkbook: true);

        using var saved = BrowserWorkbook.Apply(input, [new("Sheet1", "A1", "2")]);
        AssertRetainedRecord(original, saved.ToArray(), package.SheetPath(4));
        using var document = OpenSaved(saved);
        AssertInvalidated(FindCell(document, "Calc", "B1"));
        AssertInvalidated(FindCell(document, "Summary", "C1"));
        AssertInvalidated(FindCell(document, "Summary", "D1"));
        AssertInvalidated(FindCell(document, "Summary", "C2"));
        Assert.Equal("12", FindCell(document, "Independent", "D1").CellValue!.Text);
    }

    [Fact]
    public void ValueEditRejectsDuplicateRowsOnAnUnloadedHiddenSheet()
    {
        using var input = CreateWorkbook(book =>
        {
            AddSheet(book, "Sheet1", [Row(1, Number("A1", "1"))]);
            AddSheet(book, "HiddenData", [Row(2), Row(2)], hidden: true);
        });

        var exception = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(input, [new("Sheet1", "A1", "2")]));
        Assert.Equal("Worksheet rows are out of order or out of range.", exception.Message);
    }

    [Fact]
    public void ConditionalAggregateInvalidatesWhenAnImplicitResultCellChanges()
    {
        using var input = CreateWorkbook(book =>
        {
            AddSheet(book, "Sheet1", [Row(1, Number("A1", "1"), Number("B1", "3")), Row(2, Number("A2", "1"), Number("B2", "4"))]);
            AddSheet(book, "Summary", [Row(1, Formula("A1", "SUMIF(Sheet1!A1:A2,1,Sheet1!B1)", "7"), Formula("B1", "1+1", "2"))]);
        });

        using var saved = BrowserWorkbook.Apply(input, [new("Sheet1", "B2", "5")]);
        using var document = OpenSaved(saved);
        AssertInvalidated(FindCell(document, "Summary", "A1"));
        Assert.Equal("2", FindCell(document, "Summary", "B1").CellValue!.Text);
    }

    [Fact]
    public void FormulaProbeUsesCurrentContentsOfLoadedWorksheet()
    {
        using var input = CreateWorkbook(book => AddSheet(book, "Sheet1", [Row(1, Number("A1", "3"))]));
        using var package = new ExcelPackage(input.ToArray(), BrowserWorkbook.Limits, new(BrowserWorkbook.Limits.MaxSessionBytes),
            requireStandardWorkbook: true);
        var worksheet = package.Sheet(1);
        var address = new CellAddress(1, 1);
        Assert.False(package.SheetPartMayContainFormulas(1));

        worksheet.Apply(new Dictionary<CellAddress, ExcelCellValue> { [address] = ExcelCellValue.Formula("=1+1") }, persist: false);
        Assert.True(package.SheetPartMayContainFormulas(1));
        Assert.Equal(address, Assert.Single(worksheet.FormulaCells()));

        worksheet.Apply(new Dictionary<CellAddress, ExcelCellValue> { [address] = ExcelCellValue.Number(3) }, persist: false);
        Assert.False(package.SheetPartMayContainFormulas(1));
        Assert.Empty(worksheet.FormulaCells());
    }

    private static MemoryStream CreateWorkbook(Action<WorkbookPart> populate)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            book.Workbook = new Workbook(new Sheets());
            populate(book);
        }
        stream.Position = 0;
        return stream;
    }

    private static WorksheetPart AddSheet(WorkbookPart book, string name, IEnumerable<Row> rows, bool hidden = false)
    {
        var part = book.AddNewPart<WorksheetPart>();
        part.Worksheet = new Worksheet(new SheetData(rows));
        var sheets = book.Workbook!.Sheets!;
        var sheet = new Sheet { Id = book.GetIdOfPart(part), SheetId = (uint)sheets.ChildElements.Count + 1, Name = name };
        if (hidden)
            sheet.State = SheetStateValues.Hidden;
        sheets.Append(sheet);
        return part;
    }

    private static Row Row(uint index, params Cell[] cells) => new(cells) { RowIndex = index };

    private static Cell Number(string address, string value) => new() { CellReference = address, CellValue = new CellValue(value) };

    private static Cell Label(string address, string text) =>
        new() { CellReference = address, DataType = CellValues.InlineString, InlineString = new InlineString(new Text(text)) };

    private static Cell Formula(string address, string formula, string cache) =>
        new() { CellReference = address, CellFormula = new CellFormula(formula), CellValue = new CellValue(cache), DataType = CellValues.Number };

    private static SpreadsheetDocument OpenSaved(MemoryStream saved)
    {
        saved.Position = 0;
        return SpreadsheetDocument.Open(saved, false);
    }

    private static Cell FindCell(SpreadsheetDocument document, string sheetName, string address)
    {
        var book = document.WorkbookPart!;
        var sheet = book.Workbook!.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name?.Value == sheetName);
        var part = (WorksheetPart)book.GetPartById(sheet.Id!.Value!);
        return part.Worksheet!.Descendants<Cell>().Single(cell => cell.CellReference?.Value == address);
    }

    private static void AssertInvalidated(Cell cell)
    {
        Assert.NotNull(cell.CellFormula);
        Assert.Null(cell.CellValue);
        Assert.Null(cell.DataType);
    }

    private static void AssertRetainedRecord(byte[] original, byte[] updated, string path)
    {
        var (originalCrc, originalRecord) = ReadZipRecord(original, path);
        var (updatedCrc, updatedRecord) = ReadZipRecord(updated, path);
        Assert.Equal(originalCrc, updatedCrc);
        Assert.Equal(originalRecord, updatedRecord);
    }

    private static (uint Crc, byte[] Record) ReadZipRecord(byte[] bytes, string path)
    {
        var directory = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(bytes.Length - 6));
        var entries = new List<(string Path, int Offset, uint Crc)>();
        for (var position = directory; position < bytes.Length - 22;)
        {
            var entry = bytes.AsSpan(position);
            var nameLength = BinaryPrimitives.ReadUInt16LittleEndian(entry[28..]);
            var extraLength = BinaryPrimitives.ReadUInt16LittleEndian(entry[30..]);
            var commentLength = BinaryPrimitives.ReadUInt16LittleEndian(entry[32..]);
            entries.Add((Encoding.UTF8.GetString(entry.Slice(46, nameLength)),
                BinaryPrimitives.ReadInt32LittleEndian(entry[42..]), BinaryPrimitives.ReadUInt32LittleEndian(entry[16..])));
            position += 46 + nameLength + extraLength + commentLength;
        }

        var record = entries.Single(entry => entry.Path == path);
        var end = entries.Where(entry => entry.Offset > record.Offset).Select(entry => entry.Offset).DefaultIfEmpty(directory).Min();
        return (record.Crc, bytes[record.Offset..end]);
    }
}
