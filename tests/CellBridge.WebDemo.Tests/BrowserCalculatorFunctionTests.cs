using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserCalculatorFunctionTests
{
    [Theory]
    [InlineData("MOD(7,3)", "1")]
    [InlineData("MOD(-7,3)", "2")]
    [InlineData("MOD(7,-3)", "-2")]
    [InlineData("MOD(-7,-3)", "-1")]
    [InlineData("MOD(5.5,-2)", "-0.5")]
    [InlineData("MOD(-6,3)", "0")]
    [InlineData("MOD(1125899999999,1)", "0")]
    [InlineData("MOD(1125900000000,1)", "#NUM!", "error")]
    [InlineData("MOD(7,0)", "#DIV/0!", "error")]
    [InlineData("MOD(7,A2)", "#DIV/0!", "error")]
    [InlineData("SQRT(\"81\")", "9")]
    [InlineData("SQRT(A2)", "0")]
    [InlineData("SQRT(-1)", "#NUM!", "error")]
    [InlineData("SQRT(\"damage\")", "#VALUE!", "error")]
    [InlineData("POWER(2,-3)", "0.125")]
    [InlineData("POWER(-2,3)", "-8")]
    [InlineData("POWER(-8,1/3)", "-2")]
    [InlineData("POWER(-8,2/3)", "#NUM!", "error")]
    [InlineData("POWER(-8,0.5)", "#NUM!", "error")]
    [InlineData("POWER(0,2)", "0")]
    [InlineData("POWER(0,0)", "#NUM!", "error")]
    [InlineData("POWER(0,-2)", "#DIV/0!", "error")]
    [InlineData("POWER(10,309)", "#NUM!", "error")]
    [InlineData("POWER(10,-309)", "0")]
    [InlineData("LOG(1000)", "3")]
    [InlineData("LOG(100,)", "2")]
    [InlineData("LOG(8,2)", "3")]
    [InlineData("LOG(8,0.5)", "-3")]
    [InlineData("LOG(1,2)", "0")]
    [InlineData("LOG(0)", "#NUM!", "error")]
    [InlineData("LOG(8,-2)", "#NUM!", "error")]
    [InlineData("LOG(8,0)", "#NUM!", "error")]
    [InlineData("LOG(8,1)", "#DIV/0!", "error")]
    [InlineData("LOG(8,A1)", "#N/A", "error")]
    [InlineData("LOG10(0.01)", "-2")]
    [InlineData("LOG10(-1)", "#NUM!", "error")]
    [InlineData("INT(\"2.9\")", "2")]
    [InlineData("INT(-2.1)", "-3")]
    [InlineData("INT(TRUE)", "1")]
    [InlineData("INT(A1)", "#N/A", "error")]
    [InlineData("CHOOSE(1.9,\"light\",A1)", "light", "text")]
    [InlineData("CHOOSE(2.9,#REF!,TRUE)", "TRUE", "boolean")]
    [InlineData("CHOOSE(\"2\",1/0,7)", "7")]
    [InlineData("CHOOSE(1,A2)", "0")]
    [InlineData("CHOOSE(2,7,A1)", "#N/A", "error")]
    [InlineData("CHOOSE(A1,7)", "#N/A", "error")]
    [InlineData("CHOOSE(-1,7)", "#VALUE!", "error")]
    [InlineData("CHOOSE(0.9,7)", "#VALUE!", "error")]
    [InlineData("CHOOSE(3,7,9)", "#VALUE!", "error")]
    [InlineData("CHOOSE(1E100,7,9)", "#VALUE!", "error")]
    [InlineData("CHOOSE(\"bad\",7,9)", "#VALUE!", "error")]
    [InlineData("IFERROR(CHOOSE(2,7,SQRT(-1)),42)", "42")]
    public void RecalculatesImportedScalarFunctions(string formula, string expected, string resultType = "number")
    {
        using var workbook = CreateWorkbook(new Cell
        {
            CellReference = "A1", CellValue = new CellValue("#N/A"), DataType = CellValues.Error
        }, ImportedFormula("B1", formula));

        Assert.Equal(new BrowserCell("B1", expected, "=" + formula, false, true, "formula", ResultType: resultType),
            BrowserWorkbook.Read(workbook).Single().Cells.Single(cell => cell.Address == "B1"));
    }

    [Theory]
    [InlineData("=MOD(1)")]
    [InlineData("=MOD(1,)")]
    [InlineData("=SQRT()")]
    [InlineData("=POWER(2,3,4)")]
    [InlineData("=LOG(,2)")]
    [InlineData("=LOG(8,2,10)")]
    [InlineData("=LOG10(1,2)")]
    [InlineData("=INT(1;2)")]
    [InlineData("=INT(A1:A2)")]
    [InlineData("=CHOOSE(1)")]
    [InlineData("=CHOOSE(,7)")]
    [InlineData("=CHOOSE(1,7,)")]
    [InlineData("=CHOOSE(A1:A2,7)")]
    [InlineData("=CHOOSE(1,7,A1:A2)")]
    [InlineData("=CHOOSE(1,7,Missing!A1)")]
    [InlineData("=CHOOSE(1,7,'[Other.xlsx]Damage'!A1)")]
    [InlineData("=CHOOSE(1,7,DX10001)")]
    [InlineData("=CHOOSE(1,7,INDIRECT(\"A1\"))")]
    [InlineData("=SUM(CHOOSE(1,A1):A2)")]
    public void RejectsMalformedCallsAndUnsupportedReferencesInPreviewAndSave(string formula)
    {
        using var workbook = CreateWorkbook();
        BrowserChange[] changes = [new("Damage", "B1", formula, Formula: true)];

        var preview = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(workbook, changes));
        workbook.Position = 0;
        var save = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, changes));
        Assert.Equal(preview.Message, save.Message);
        Assert.Contains("Damage!B1", save.Message);
    }

    [Fact]
    public void RecalculatesDamageFromImportedFormulasAndPersistsAnAuthoredChoice()
    {
        using var workbook = CreateWorkbook(
            new Cell { CellReference = "A1", CellValue = new CellValue("64") },
            new Cell { CellReference = "B1", CellValue = new CellValue("5") },
            ImportedFormula("C1", "MOD(B1,3)+1"),
            ImportedFormula("D1", "INT(SQRT(A1)+LOG(8,2)+LOG10(100)+LOG(1000))"),
            ImportedFormula("E1", "CHOOSE(C1,D1,POWER(D1,2),INT(POWER(D1,2)*1.5))"));
        Assert.Equal("384", BrowserWorkbook.Read(workbook).Single().Cells.Single(cell => cell.Address == "E1").Value);

        const string attackLabel = "=CHOOSE(C1,\"normal\",\"heavy\",\"critical\")";
        BrowserChange[] changes =
        [
            new("Damage", "A1", "81"),
            new("Damage", "B1", "4"),
            new("Damage", "F1", attackLabel, Formula: true)
        ];
        workbook.Position = 0;
        var preview = BrowserWorkbook.Preview(workbook, changes).Single().Cells.ToDictionary(cell => cell.Address);
        Assert.Equal("2", preview["C1"].Value);
        Assert.Equal("17", preview["D1"].Value);
        Assert.Equal("289", preview["E1"].Value);
        Assert.Equal("heavy", preview["F1"].Value);

        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        var reopened = BrowserWorkbook.Read(saved).Single().Cells.ToDictionary(cell => cell.Address);
        foreach (var address in new[] { "C1", "D1", "E1", "F1" })
            Assert.Equal(preview[address], reopened[address]);

        saved.Position = 0;
        using var package = SpreadsheetDocument.Open(saved, false);
        var cells = Assert.Single(package.WorkbookPart!.WorksheetParts).Worksheet!.Descendants<Cell>().ToArray();
        Assert.Equal(attackLabel[1..], cells.Single(cell => cell.CellReference?.Value == "F1").CellFormula!.Text);
        Assert.All(cells.Where(cell => cell.CellFormula is not null), cell => Assert.Null(cell.CellValue));
    }

    [Fact]
    public void SkipsUnchosenBranchesThatWouldExceedTheCalculationBudget()
    {
        const string expensive = "TEXTJOIN(\"\",FALSE,J1:DX10000)";
        using var workbook = CreateWorkbook(
            ImportedFormula("A1", $"CHOOSE(1,7,{expensive})"),
            ImportedFormula("B1", $"CHOOSE(2,7,{expensive})"),
            ImportedFormula("C1", "CHOOSE(1,9,C1)"),
            ImportedFormula("D1", "CHOOSE(1,11,B1)"));
        var cells = BrowserWorkbook.Read(workbook).Single().Cells.ToDictionary(cell => cell.Address);

        Assert.Equal("7", cells["A1"].Value);
        Assert.False(cells["B1"].Calculated);
        Assert.False(cells["B1"].ReadOnly);
        Assert.Equal("9", cells["C1"].Value);
        Assert.Equal("11", cells["D1"].Value);
    }

    [Fact]
    public void CountsEveryChoiceAgainstTheAuthoringAndImportExpressionLimits()
    {
        using var workbook = CreateWorkbook(ImportedFormula("A1", ManyChoices(127)), ImportedFormula("B1", ManyChoices(191)));
        var cells = BrowserWorkbook.Read(workbook).Single().Cells.ToDictionary(cell => cell.Address);
        Assert.Equal("7", cells["A1"].Value);
        Assert.True(cells["A1"].Calculated);
        Assert.True(cells["A1"].ReadOnly);
        Assert.False(cells["B1"].Calculated);

        workbook.Position = 0;
        var valid = new BrowserChange("Damage", "C1", "=" + ManyChoices(126), Formula: true);
        Assert.Equal("7", BrowserWorkbook.Preview(workbook, [valid]).Single().Cells.Single(cell => cell.Address == "C1").Value);

        workbook.Position = 0;
        var tooMany = valid with { Value = "=" + ManyChoices(127) };
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, [tooMany]));

        static string ManyChoices(int count) => $"CHOOSE({count},{string.Join(',', Enumerable.Repeat("0", count - 1))},7)";
    }

    private static Cell ImportedFormula(string address, string formula) =>
        new() { CellReference = address, CellFormula = new CellFormula(formula), CellValue = new CellValue("999") };

    private static MemoryStream CreateWorkbook(params Cell[] cells)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            var sheet = workbook.AddNewPart<WorksheetPart>();
            sheet.Worksheet = new Worksheet(new SheetData(new Row(cells) { RowIndex = 1U }));
            workbook.Workbook = new Workbook(new Sheets(new Sheet
                { Id = workbook.GetIdOfPart(sheet), SheetId = 1U, Name = "Damage" }));
        }
        stream.Position = 0;
        return stream;
    }
}
