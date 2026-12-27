using System.Globalization;
using System.Security.Cryptography;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserSparseAggregateTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ConditionalAggregatesAgreeForAbsentAndStoredBlankCells(bool storeBlanks)
    {
        Cell[] data =
        [
            Scalar("A1", "hit", CellValues.String), Scalar("C1", "4"), Scalar("C2", "5"),
            Scalar("B3", "hit", CellValues.String), Scalar("D3", "8"),
            Formula("A4", "\"\""), Scalar("C4", "9"),
            Scalar("B5", "0"), Scalar("C5", "1", CellValues.Boolean), Scalar("D5", "2"),
            Scalar("F6", "block", CellValues.String)
        ];
        var stored = data.Select(cell => cell.CellReference!.Value).ToHashSet();
        IEnumerable<Cell> blanks = storeBlanks
            ? Enumerable.Range(1, 50).SelectMany(row => "ABCDEF".Select(column => $"{column}{row}"))
                .Where(address => !stored.Contains(address)).Select(address => new Cell { CellReference = address })
            : [];
        using var workbook = CreateWorkbook(
            [.. data, .. blanks,
                Formula("G1", "SUMIF(A1:B50,\"h*\",C1)"),
                Formula("G2", "AVERAGEIF(A1:B50,\"h*\",C1)"),
                Formula("G3", "SUMIFS(C1:D50,A1:B50,\"\",E1:F50,\"\")"),
                Formula("G4", "AVERAGEIFS(C1:D50,A1:B50,\"\",E1:F50,\"\")"),
                Formula("G5", "COUNTIFS(A1:B50,\"h*\",C1:D50,\">5\")"),
                Formula("G6", "COUNTIFS(A1:B50,\"\",E1:F50,\"\")"),
                Formula("G7", "COUNTIFS(A1:B50,0,C1:D50,\">0\")"),
                Formula("G8", "COUNTIFS(A1:B50,\"*\",C1:D50,\">0\")")]);

        Assert.Equal(["12", "6", "15", "7", "1", "96", "1", "3"],
            BrowserWorkbook.Read(workbook).Single().Cells.Where(cell => cell.Address.StartsWith('G'))
                .Select(cell => cell.Value));
    }

    [Fact]
    public void MultipliesMatchingOffsetsInSparseRectanglesWithDifferentOrigins()
    {
        using var workbook = CreateWorkbook(
            Scalar("A1", "2"), Scalar("B2", "5"), Scalar("A12", "6"), Scalar("B100", "11"),
            Scalar("D5", "3"), Scalar("E6", "7"), Scalar("D15", "3"), Scalar("E104", "13"),
            Formula("G1", "SUMPRODUCT(A1:B100,D5:E104)"));

        var result = Assert.Single(BrowserWorkbook.Read(workbook).Single().Cells, cell => cell.Address == "G1");
        Assert.True(result.Calculated);
        Assert.Equal("184", result.Value);
    }

    [Fact]
    public void ReadsSparseOffsetsInRowAndArgumentOrderWithTheUsualShortCircuit()
    {
        using var workbook = CreateWorkbook(
            Scalar("A6", "keep", CellValues.String), Formula("B5", "1/0"), Scalar("B6", "7"),
            Formula("C6", "SQRT(-1)"), Scalar("D1", "1E+200"), Scalar("E1", "1E+200"),
            Formula("F5", "UNSUPPORTED(1)"), Scalar("F6", "1"),
            Formula("G1", "SUMPRODUCT(C1:C1000,B1:B1000)"),
            Formula("G2", "SUMPRODUCT(C6:C1000,B5:B999)"),
            Formula("G3", "SUMIF(A1:A1000,\"keep\",B1)"),
            Formula("G4", "SUMIF(A1:A1000,\"\",B1)"),
            Formula("G5", "COUNTIFS(A1:A1000,\"keep\",F1:F1000,1)"),
            Formula("G6", "COUNTIFS(F1:F1000,1,A1:A1000,\"keep\")"),
            Formula("G7", "SUMPRODUCT(B1:B1000,F1:F1000)"),
            Formula("G8", "SUMPRODUCT(D1:D1000,E1:E1000,A1:A1000)"));
        var cells = BrowserWorkbook.Read(workbook).Single().Cells.ToDictionary(cell => cell.Address);

        Assert.Equal(["#DIV/0!", "#NUM!", "7", "#DIV/0!", "1", "", "#DIV/0!", "#NUM!"],
            Enumerable.Range(1, 8).Select(row => cells[$"G{row}"].Value));
        Assert.False(cells["G6"].Calculated);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReadsUnstoredFollowersInCalculatedRanges(bool dataTable)
    {
        var master = Formula("A1", "1");
        master.CellFormula!.FormulaType = dataTable ? CellFormulaValues.DataTable : CellFormulaValues.Array;
        master.CellFormula.Reference = "A1:A100";
        using var workbook = CreateWorkbook(
            master, Scalar("B2", "match", CellValues.String),
            Formula("E1", "SUMPRODUCT(A2:A100,B2:B100)"),
            Formula("E2", "SUMIFS(B2:B100,A2:A100,\"match\")"),
            Formula("E3", "AVERAGEIF(B2:B100,\"match\",A2)"),
            Formula("E4", "COUNTIFS(B2:B100,\"skip\",A2:A100,\"never\")"));
        var cells = BrowserWorkbook.Read(workbook).Single().Cells.ToDictionary(cell => cell.Address);

        Assert.All(new[] { "E1", "E2", "E3" }, address => Assert.False(cells[address].Calculated));
        Assert.Equal("0", cells["E4"].Value);
    }

    [Fact]
    public void ChargesSparseGapsAgainstBothCalculationLimits()
    {
        const string almostPerCellLimit = "SUMPRODUCT(C1:G9995,C1:G9995)";
        const string overPerCellLimit = "SUMPRODUCT(C1:H10000,C1:H10000)";
        using var workbook = CreateWorkbook(
            [Formula("A1", overPerCellLimit), Formula("A2", "1+1"),
                .. Enumerable.Range(1, 19).Select(row => Formula($"I{row}", almostPerCellLimit)),
                Formula("I20", overPerCellLimit), Formula("I21", "1+1")]);
        var cells = BrowserWorkbook.Read(workbook).Single().Cells.ToDictionary(cell => cell.Address);

        Assert.False(cells["A1"].Calculated);
        Assert.Equal("2", cells["A2"].Value);
        Assert.All(Enumerable.Range(1, 19), row => Assert.Equal("0", cells[$"I{row}"].Value));
        Assert.False(cells["I20"].Calculated);
        Assert.False(cells["I21"].Calculated);
    }

    [Fact]
    public void InvalidatesWarmAggregatesWhenAnEditFillsPreviouslySkippedOffsets()
    {
        const string sumIf = "SUMIF(A1:A3000,\"yes\",C1)";
        const string countIfs = "COUNTIFS(A1:A3000,\"yes\",C1:C3000,\">0\")";
        const string sumProduct = "SUMPRODUCT(C1:C3000,E1:E3000)";
        using var workbook = CreateWorkbook(
            Scalar("A1", "yes", CellValues.String), Scalar("C1", "3"), Scalar("E1", "4"),
            Formula("H1", sumIf), Formula("H2", countIfs), Formula("H3", sumProduct), Formula("I1", "2"));
        using var cache = new BrowserFormula.CalculationCache();
        Assert.Equal(["3", "1", "12", "2"], Results(BrowserWorkbook.Read(workbook, cache: cache)));
        var key = Convert.ToHexString(SHA256.HashData(workbook.ToArray()));
        var snapshot = Assert.IsType<BrowserFormula.CalculationSnapshot>(cache.Find(key));
        Assert.Equal(2, snapshot.Entries.Values.Count(entry => entry.Ranges.Length == 1 && entry.Cells.Length == 1));
        Assert.Single(snapshot.Entries.Values, entry => entry.Ranges.Length == 2 && entry.Cells.Length == 0);
        Assert.Equal(
            sumIf.Length + 2 + 3_000 + "yes".Length + 1 +
            countIfs.Length + 3 + 3_000 + "yes".Length + 1 +
            sumProduct.Length + 1 + 6_000 + 2,
            snapshot.Work);

        var evaluations = new List<string>();
        BrowserFormula.FormulaEvaluated.Value = (_, address) => evaluations.Add(address);
        try
        {
            workbook.Position = 0;
            var preview = BrowserWorkbook.Preview(workbook,
                [new("Sheet1", "A2500", "yes"), new("Sheet1", "C2500", "6"), new("Sheet1", "E2500", "2")],
                calculatedOnly: true, cache: cache);
            Assert.Equal(["9", "2", "24", "2"], Results(preview));
            Assert.Equal(["H1", "H2", "H3"], evaluations);
        }
        finally
        {
            BrowserFormula.FormulaEvaluated.Value = null;
        }

        static IEnumerable<string> Results(BrowserSheet[] sheets) =>
            sheets.Single().Cells.Where(cell => cell.Calculated).OrderBy(cell => cell.Address, StringComparer.Ordinal)
                .Select(cell => cell.Value);
    }

    private static MemoryStream CreateWorkbook(params Cell[] cells)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            var sheet = book.AddNewPart<WorksheetPart>();
            var rows = cells.GroupBy(cell => uint.Parse(cell.CellReference!.Value!.AsSpan(1), CultureInfo.InvariantCulture))
                .OrderBy(row => row.Key)
                .Select(row => new Row(row.OrderBy(cell => cell.CellReference!.Value, StringComparer.Ordinal))
                    { RowIndex = row.Key });
            sheet.Worksheet = new Worksheet(new SheetData(rows));
            book.Workbook = new Workbook(new Sheets(new Sheet { Id = book.GetIdOfPart(sheet), Name = "Sheet1", SheetId = 1U }));
        }
        stream.Position = 0;
        return stream;
    }

    private static Cell Scalar(string address, string value, CellValues? type = null) =>
        new() { CellReference = address, CellValue = new CellValue(value), DataType = type is { } dataType ? new(dataType) : null };

    private static Cell Formula(string address, string formula) =>
        new() { CellReference = address, CellFormula = new CellFormula(formula) };
}
