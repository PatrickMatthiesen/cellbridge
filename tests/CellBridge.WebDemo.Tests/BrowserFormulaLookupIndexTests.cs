using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserFormulaLookupIndexTests
{
    [Fact]
    public void ReadsOnlyStoredKeysAndSharesExactMatchesAcrossLookupFunctions()
    {
        using var workbook = CreateWorkbook(
        [
            SourceRow(1, Value("A1", "#DIV/0!", CellValues.Error), Value("C1", "-2")),
            SourceRow(20, Text("A20", "needle"), Text("B20", "first"), Value("C20", "-2")),
            SourceRow(9999, Text("A9999", "NEEDLE"), Text("B9999", "last"), Value("C9999", "5"))
        ],
            """MATCH("needle",Inputs!A1:A10000,0)""",
            """VLOOKUP("NEEDLE",Inputs!A1:B10000,2,FALSE)""",
            """XLOOKUP("needle",Inputs!A1:A10000,Inputs!B1:B10000,,,-1)""",
            """XLOOKUP("NEEDLE",Inputs!A1:A10000,Inputs!B1:B10000)""",
            """XLOOKUP("n*e",Inputs!A1:A10000,Inputs!B1:B10000,,2,-1)""",
            """XLOOKUP(0,Inputs!C1:C10000,Inputs!B1:B10000,,-1,-1)""",
            """XLOOKUP(,Inputs!A1:A10000,Inputs!B1:B10000,"miss")""",
            """MATCH(-2,Inputs!C1:C10000,1)""");
        using var reads = new LookupReads();

        var cells = ReadResults(workbook);

        Assert.Equal(["20", "first", "last", "first", "last", "first", "0"], cells.Take(7).Select(cell => cell.Value));
        Assert.All(cells.Take(7), cell => Assert.True(cell.Calculated));
        Assert.False(cells[7].Calculated);
        Assert.Equal([2, 0, 1, 0, 1, 3, 2], reads.Counts);
    }

    [Fact]
    public void ExtendsAnIndexAcrossDenseQueriesAndKeepsTypesAndDirectionsDistinct()
    {
        var rows = Enumerable.Range(1, 512).Select(index => SourceRow(index,
            index switch
            {
                510 => Text("A510", "2"),
                511 => Value("A511", "1", CellValues.Boolean),
                512 => Value("A512", "2"),
                _ => Value($"A{index}", index.ToString())
            },
            Value($"B{index}", index.ToString())));
        using var workbook = CreateWorkbook(rows,
            "MATCH(256,Inputs!A1:A512,0)",
            "MATCH(509,Inputs!A1:A512,0)",
            "VLOOKUP(2,Inputs!A1:B512,2,FALSE)",
            "MATCH(TRUE,Inputs!A1:A512,0)",
            """MATCH("2",Inputs!A1:A512,0)""",
            """XLOOKUP("2",Inputs!A1:A512,Inputs!B1:B512)""",
            "XLOOKUP(2,Inputs!A1:A512,Inputs!B1:B512,,,-1)",
            "XLOOKUP(2,Inputs!A1:A512,Inputs!B1:B512,,,-1)");
        using var reads = new LookupReads();

        var cells = ReadResults(workbook);

        Assert.Equal(["256", "509", "2", "511", "510", "510", "512", "512"], cells.Select(cell => cell.Value));
        Assert.Equal([256, 253, 0, 2, 510, 0, 1, 0], reads.Counts);
    }

    [Fact]
    public void ExtendsAReverseHorizontalIndexInSearchOrder()
    {
        using var workbook = CreateWorkbook(
            [SourceRow(1, Value("C1", "3"), Value("AF1", "5"), Value("AK1", "3")),
             SourceRow(2, Text("C2", "early"), Text("AF2", "middle"), Text("AK2", "late"))],
            "XLOOKUP(3,Inputs!A1:AZ1,Inputs!A2:AZ2,,,-1)",
            "XLOOKUP(5,Inputs!A1:AZ1,Inputs!A2:AZ2,,,-1)",
            "XLOOKUP(3,Inputs!A1:AZ1,Inputs!A2:AZ2,,,-1)",
            "MATCH(3,Inputs!A1:AZ1,0)");
        using var reads = new LookupReads();

        var cells = ReadResults(workbook);

        Assert.Equal(["late", "middle", "late", "3"], cells.Select(cell => cell.Value));
        Assert.Equal([1, 1, 0, 1], reads.Counts);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ReadsMissingCalculatedKeysInOrder(bool array)
    {
        var calculated = new Cell(new CellFormula("1")
        {
            FormulaType = array ? CellFormulaValues.Array : CellFormulaValues.DataTable,
            Reference = "A2:B2"
        }, new CellValue("1")) { CellReference = "A2" };
        using var workbook = CreateWorkbook(
            [SourceRow(2, calculated), SourceRow(3, Value("B3", "7"), Value("C3", "9"))],
            "MATCH(7,Inputs!B1:B64,0)",
            """XLOOKUP(7,Inputs!B1:B64,Inputs!C1:C64,"fallback")""",
            "XLOOKUP(7,Inputs!B1:B64,Inputs!C1:C64,,,-1)");

        var cells = ReadResults(workbook);

        Assert.False(cells[0].Calculated);
        Assert.False(cells[1].Calculated);
        Assert.True(cells[2].Calculated);
        Assert.Equal("9", cells[2].Value);
    }

    [Fact]
    public void PreservesUnavailableDependenciesAndDefersFallbackAndColumnErrors()
    {
        using var workbook = CreateWorkbook(
            [SourceRow(2, Value("A2", "2"), Value("B2", "22")),
             SourceRow(10, new Cell(new CellFormula("""INDIRECT("A2")"""), new CellValue("2")) { CellReference = "A10" }),
             SourceRow(11, Value("A11", "11"), Value("B11", "111"))],
            "MATCH(2,Inputs!A1:A64,0)",
            "MATCH(11,Inputs!A1:A64,0)",
            "VLOOKUP(11,Inputs!A1:B64,3,FALSE)",
            """XLOOKUP(11,Inputs!A1:A64,Inputs!B1:B64,"fallback")""",
            "VLOOKUP(2,Inputs!A1:B64,3,FALSE)",
            "XLOOKUP(11,Inputs!A1:A64,Inputs!B1:B64,1/0,,-1)",
            "MATCH(2,Inputs!A1:A64,0)");

        var cells = ReadResults(workbook);

        Assert.Equal("2", cells[0].Value);
        Assert.All(cells.Skip(1).Take(3), cell => Assert.False(cell.Calculated));
        Assert.Equal(["#REF!", "111", "2"], cells.Skip(4).Select(cell => cell.Value));
    }

    [Fact]
    public void UsesTheSameTextComparisonBudgetOnIndexHits()
    {
        const string lookup = "MATCH(Inputs!B1,Inputs!A1:A300,0)";
        var filler = new string('x', 200);
        var key = new string('X', 199) + 'b';
        var rows = Enumerable.Range(1, 270).Select(index => index == 1
            ? SourceRow(index, Text("A1", filler), Text("B1", key))
            : SourceRow(index, Text($"A{index}", index == 270 ? key.ToLowerInvariant() : filler)));
        using var workbook = CreateWorkbook(rows, lookup, lookup + "+" + lookup, lookup, "2+3");
        using var reads = new LookupReads();

        var cells = ReadResults(workbook);

        Assert.Equal("270", cells[0].Value);
        Assert.False(cells[1].Calculated);
        Assert.Equal(["270", "5"], cells.Skip(2).Select(cell => cell.Value));
        Assert.Equal([270, 0, 0], reads.Counts);
    }

    [Fact]
    public void ChargesAffordableWorkbookStepsBeforeThePerCellLimit()
    {
        const string lookup = "IFERROR(MATCH(0,Inputs!A1:A10000,0),0)";
        var expensive = string.Join("+", Enumerable.Repeat(lookup, 11));
        var affordable = string.Join("+", Enumerable.Repeat(lookup, 9));
        using var workbook = CreateWorkbook([], [.. Enumerable.Repeat(expensive, 19), affordable, lookup]);

        var cells = ReadResults(workbook);

        Assert.All(cells.Take(19), cell => Assert.False(cell.Calculated));
        Assert.True(cells[19].Calculated);
        Assert.Equal("0", cells[19].Value);
        Assert.False(cells[20].Calculated);
    }

    [Fact]
    public void ContinuesScanningAfterTheVectorIndexLimit()
    {
        var formulas = Enumerable.Range(40, 65).Select(end => $"MATCH(7,Inputs!A1:A{end},0)");
        using var workbook = CreateWorkbook([SourceRow(39, Value("A39", "7"))],
            [.. formulas, "MATCH(7,Inputs!A1:A104,0)", "MATCH(7,Inputs!A1:A40,0)"]);
        using var reads = new LookupReads();

        var cells = ReadResults(workbook);

        Assert.All(cells, cell => Assert.Equal("39", cell.Value));
        Assert.Equal(66, reads.Counts.Count(count => count == 1));
        Assert.Equal(0, reads.Counts.Last());
    }

    [Fact]
    public void ContinuesScanningAfterTheIndexedKeyLimit()
    {
        var rows = Enumerable.Range(1, 8300).Select(index => SourceRow(index, Value($"A{index}", index.ToString())));
        using var workbook = CreateWorkbook(rows,
            "MATCH(0,Inputs!A1:A8300,0)",
            "XLOOKUP(0,Inputs!A1:A8300,Inputs!A1:A8300,,,-1)",
            "MATCH(0,Inputs!A2:A8300,0)",
            "MATCH(0,Inputs!A3:A8300,0)",
            "MATCH(0,Inputs!A3:A8300,0)",
            "MATCH(0,Inputs!A4:A8300,0)",
            "MATCH(0,Inputs!A1:A8300,0)");
        using var reads = new LookupReads();

        var cells = ReadResults(workbook);

        Assert.All(cells, cell => Assert.Equal("#N/A", cell.Value));
        Assert.Equal([8300, 8300, 8299, 8298, 429, 8297, 0], reads.Counts);
    }

    [Fact]
    public void IncrementalReuseTracksVisitedPrefixesIncludingUnstoredKeys()
    {
        using var workbook = CreateWorkbook(
            [SourceRow(1, Text("C1", "fallback")), SourceRow(40, Text("A40", "yes"), Text("B40", "first")),
             SourceRow(80, Text("A80", "YES"), Text("B80", "last"))],
            """MATCH("yes",Inputs!A1:A100,0)""",
            """VLOOKUP("yes",Inputs!A1:B100,2,FALSE)""",
            """XLOOKUP("yes",Inputs!A1:A100,Inputs!B1:B100,,,-1)""",
            """XLOOKUP("absent",Inputs!A1:A100,Inputs!B1:B100,Inputs!C1)""");
        using var cache = new BrowserFormula.CalculationCache();
        using var reads = new LookupReads();
        var original = ReadResults(workbook, cache);
        Assert.Equal(["40", "first", "last", "fallback"], original.Select(cell => cell.Value));
        Assert.Equal([1, 0, 1, 2], reads.Counts);
        reads.Counts.Clear();
        Assert.Equal(original, ReadResults(workbook, cache));
        Assert.Empty(reads.Counts);

        workbook.Position = 0;
        var middleChange = BrowserWorkbook.Preview(workbook, [new("Inputs", "A60", "absent"), new("Inputs", "B60", "new")],
            calculatedOnly: true, cache: cache).First().Cells;
        Assert.Equal(["40", "first", "last", "new"], middleChange.Select(cell => cell.Value));
        Assert.Equal([2], reads.Counts);
        reads.Counts.Clear();

        workbook.Position = 0;
        var edgeChanges = BrowserWorkbook.Preview(workbook,
            [new("Inputs", "A20", "yes"), new("Inputs", "B20", "new first"),
             new("Inputs", "A90", "yes"), new("Inputs", "B90", "new last")],
            calculatedOnly: true, cache: cache).First().Cells;
        Assert.Equal(["20", "new first", "new last", "fallback"], edgeChanges.Select(cell => cell.Value));
        Assert.Equal([1, 0, 1, 4], reads.Counts);
    }

    private static BrowserCell[] ReadResults(MemoryStream workbook, BrowserFormula.CalculationCache? cache = null)
    {
        workbook.Position = 0;
        return BrowserWorkbook.Read(workbook, cache: cache).First().Cells.ToArray();
    }

    private static MemoryStream CreateWorkbook(IEnumerable<Row> sourceRows, params string[] formulas)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            var results = book.AddNewPart<WorksheetPart>();
            results.Worksheet = new Worksheet(new SheetData(formulas.Select((formula, index) =>
                SourceRow(index + 1, new Cell(new CellFormula(formula)) { CellReference = $"A{index + 1}" }))));
            var inputs = book.AddNewPart<WorksheetPart>();
            inputs.Worksheet = new Worksheet(new SheetData(sourceRows));
            book.Workbook = new Workbook(new Sheets(
                new Sheet { Id = book.GetIdOfPart(results), SheetId = 1U, Name = "Results" },
                new Sheet { Id = book.GetIdOfPart(inputs), SheetId = 2U, Name = "Inputs" }));
        }
        stream.Position = 0;
        return stream;
    }

    private static Row SourceRow(int index, params Cell[] cells) => new(cells) { RowIndex = (uint)index };

    private static Cell Value(string address, string value, CellValues? type = null) =>
        new(new CellValue(value)) { CellReference = address, DataType = type };

    private static Cell Text(string address, string value) => Value(address, value, CellValues.String);

    private sealed class LookupReads : IDisposable
    {
        private readonly Action<int>? _previous = BrowserFormula.LookupCompleted.Value;

        internal List<int> Counts { get; } = [];

        internal LookupReads() => BrowserFormula.LookupCompleted.Value = Counts.Add;

        public void Dispose() => BrowserFormula.LookupCompleted.Value = _previous;
    }
}
