using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserFormulaTests
{
    [Theory]
    [InlineData("=WEBSERVICE(\"https://example.test/\")")]
    [InlineData("=HYPERLINK(\"https://example.test/\",\"Link\")")]
    [InlineData("=IF(FALSE,WEBSERVICE(\"https://example.test/\"),1)")]
    [InlineData("=cmd|' /C calc'!A0")]
    [InlineData("=[Workbook.xlsx]Sheet1!A1")]
    [InlineData("=MissingSheet!A1")]
    [InlineData("=SUM(Amount)")]
    [InlineData("=SUM(Table1[Amount])")]
    [InlineData("=SUM(A:A)")]
    [InlineData("=SUM(A1:DY10000)")]
    [InlineData("=DX10001")]
    [InlineData("=A0")]
    [InlineData("=A01")]
    [InlineData("=A1#")]
    [InlineData("=@A1")]
    [InlineData("=A1:A2")]
    [InlineData("=SUM(A1:B2+1)")]
    [InlineData("=SUM(1;2)")]
    [InlineData("=1+")]
    [InlineData("=IF(1)")]
    [InlineData("=SUM()")]
    [InlineData("=ROUND(1)")]
    [InlineData("=ROUND(1,2,3)")]
    [InlineData("=ROUND(A1:A2,0)")]
    [InlineData("=FLOOR(1)")]
    [InlineData("=CEILING(1,2,3)")]
    [InlineData("=ROUNDUP()")]
    [InlineData("=ROUNDDOWN(1)")]
    [InlineData("=ABS()")]
    [InlineData("=ISERROR(A1:A2)")]
    [InlineData("=SUMPRODUCT()")]
    [InlineData("=SUMPRODUCT(A1:A3*B1:B3)")]
    [InlineData("=SUMPRODUCT(A1:A3,2)")]
    [InlineData("=VLOOKUP(1,A1:B2,2)")]
    [InlineData("=VLOOKUP(1,A1:B2,2,)")]
    [InlineData("=VLOOKUP(1,A1:B2,2,TRUE)")]
    [InlineData("=VLOOKUP(1,A1:B2,2,1)")]
    [InlineData("=VLOOKUP(1,A1:B2,2,A1)")]
    [InlineData("=VLOOKUP(1,A1:B2,2,\"FALSE\")")]
    [InlineData("=VLOOKUP(1,1,1,FALSE)")]
    [InlineData("=VLOOKUP(1,A1:DX10001,2,FALSE)")]
    [InlineData("=VLOOKUP(A1:A2,A1:B2,2,FALSE)")]
    [InlineData("=VLOOKUP(1,A1:B2,A1:B2,FALSE)")]
    [InlineData("==A1")]
    [InlineData("SUM(A1)")]
    public void RejectsUnsupportedOrMalformedFormulaChanges(string formula)
    {
        using var workbook = CreateWorkbook([Scalar("A1", "3")]);
        Assert.Throws<InvalidDataException>(() =>
            BrowserWorkbook.Apply(workbook, [new("Sheet1", "B1", formula, Formula: true)]));
    }

    [Theory]
    [InlineData("=2+3*4", "14")]
    [InlineData("=(2+3)*4", "20")]
    [InlineData("=2^3^2", "64")]
    [InlineData("=-2^2", "4")]
    [InlineData("=2^-2", "0.25")]
    [InlineData("=4/2-1", "1")]
    [InlineData("=sum($A$1:$A$5, 2, 1E1)", "15")]
    [InlineData("=MIN(A1:A5,-2)", "-2")]
    [InlineData("=MAX(A1:A5)", "3")]
    [InlineData("=AVERAGE(A1:A5)", "1.5")]
    [InlineData("=COUNT(A1:A5)", "2")]
    [InlineData("=COUNT(A1:A5,TRUE,\"2\")", "4")]
    [InlineData("=A1<>A2", "TRUE", "boolean")]
    [InlineData("=A1<=A2", "FALSE", "boolean")]
    [InlineData("=A1>A2", "TRUE", "boolean")]
    [InlineData("=A1+A5>=A1", "TRUE", "boolean")]
    [InlineData("=a5=0", "TRUE", "boolean")]
    [InlineData("=IF(COUNT(A1:A5)=2,\"A \"\"quoted\"\" label\",1/0)", "A \"quoted\" label", "text")]
    [InlineData("=IF(0,1/0)", "FALSE", "boolean")]
    [InlineData("=A1/0", "#DIV/0!", "error")]
    [InlineData("=AVERAGE(A5:A6)", "#DIV/0!", "error")]
    [InlineData("=COUNT(B1:B2)", "0")]
    [InlineData("=ROUND(2.15,1)", "2.2")]
    [InlineData("=ROUND(-1.475,2)", "-1.48")]
    [InlineData("=ROUND(1.005,2)", "1.01")]
    [InlineData("=ROUND(1.005-2^-52,2)", "1.01")]
    [InlineData("=ROUND(1.004999999999999,2)", "1")]
    [InlineData("=ROUND(1.00499999999999,2)", "1")]
    [InlineData("=ROUND(21.5,-1)", "20")]
    [InlineData("=ROUND(-50.55,-2)", "-100")]
    [InlineData("=ROUND(626.3,-3)", "1000")]
    [InlineData("=ROUND(2.5,-0.9)", "3")]
    [InlineData("=ROUND(1.25,1.9)", "1.3")]
    [InlineData("=ROUND($A$3,0)", "7")]
    [InlineData("=ROUND(A4,FALSE)", "1")]
    [InlineData("=ROUND(A5,0)", "0")]
    [InlineData("=ROUND(,2)", "0")]
    [InlineData("=ROUND(2.5,)", "3")]
    [InlineData("=ROUND(1.2345E-300,311)", "1.2345E-300")]
    [InlineData("=ROUND(9.9E307,-308)", "1E+308")]
    [InlineData("=ROUND(1.23,1E300)", "1.23")]
    [InlineData("=ROUND(1.23,-1E300)", "0")]
    [InlineData("=ROUND(B1,0)", "#DIV/0!", "error")]
    [InlineData("=ROUND(1,B1)", "#DIV/0!", "error")]
    [InlineData("=ROUND(\"not a number\",B1)", "#VALUE!", "error")]
    [InlineData("=ROUND(1,\"\")", "#VALUE!", "error")]
    public void EvaluatesCommonFormulasAndIgnoresStoredResults(string formula, string expected, string resultType = "number")
    {
        using var workbook = CreateWorkbook([
            Scalar("A1", "3"), Scalar("B1", "#DIV/0!", CellValues.Error), Formula("C1", formula[1..], "12345"),
            Scalar("A2", "0"), Scalar("A3", "7", CellValues.String), Scalar("A4", "1", CellValues.Boolean)]);
        Assert.Equal(new BrowserCell("C1", expected, formula, ReadOnly: false, Calculated: true, RawType: "formula", ResultType: resultType),
            ReadCell(workbook, "C1"));
    }

    [Theory]
    [InlineData("=FLOOR(3.7,2)", "2")]
    [InlineData("=FLOOR(-2.5,2)", "-4")]
    [InlineData("=FLOOR(-2.5,-2)", "-2")]
    [InlineData("=FLOOR(2.5,-2)", "#NUM!", "error")]
    [InlineData("=FLOOR(2,)", "#DIV/0!", "error")]
    [InlineData("=FLOOR(,0)", "0")]
    [InlineData("=FLOOR(0.3,0.1)", "0.3")]
    [InlineData("=FLOOR(0.9,0.1*3)", "0.9")]
    [InlineData("=FLOOR(2.3-2,0.1)", "0.3")]
    [InlineData("=FLOOR(0.299999999999999,0.1)", "0.2")]
    [InlineData("=CEILING(0.234,0.01)", "0.24")]
    [InlineData("=CEILING(-2.5,2)", "-2")]
    [InlineData("=CEILING(-2.5,-2)", "-4")]
    [InlineData("=CEILING(2.5,-2)", "#NUM!", "error")]
    [InlineData("=CEILING(2,)", "0")]
    [InlineData("=CEILING(0.1+0.2,0.1)", "0.3")]
    [InlineData("=CEILING(0.300000000000001,0.1)", "0.4")]
    [InlineData("=CEILING(1E-300,1E300)", "1E+300")]
    [InlineData("=CEILING(1,B1)", "#N/A", "error")]
    [InlineData("=ROUNDUP(-3.14159,1)", "-3.2")]
    [InlineData("=ROUNDUP(31415.92654,-2)", "31500")]
    [InlineData("=ROUNDUP((0.3+0.9*3)/(0.6/0.8),0)", "4")]
    [InlineData("=ROUNDUP(0.1+0.2,1)", "0.3")]
    [InlineData("=ROUNDUP(0.300000000000001,1)", "0.4")]
    [InlineData("=ROUNDUP(,2)", "0")]
    [InlineData("=ROUNDUP(1.23,-300)", "1E+300")]
    [InlineData("=ROUNDUP(1.23,-1E300)", "#NUM!", "error")]
    [InlineData("=ROUNDDOWN(-3.14159,1)", "-3.1")]
    [InlineData("=ROUNDDOWN(31415.92654,-2)", "31400")]
    [InlineData("=ROUNDDOWN(2.3-2,1)", "0.3")]
    [InlineData("=ROUNDDOWN(0.299999999999999,1)", "0.2")]
    [InlineData("=ROUNDDOWN(1.79,1.9)", "1.7")]
    [InlineData("=ROUNDDOWN(-3.7,)", "-3")]
    [InlineData("=ROUNDDOWN(B1,0)", "#N/A", "error")]
    [InlineData("=ABS(\"-7\")", "7")]
    [InlineData("=ABS(TRUE)", "1")]
    [InlineData("=ABS(A1)", "0")]
    [InlineData("=ABS(\"text\")", "#VALUE!", "error")]
    [InlineData("=ABS(B1)", "#N/A", "error")]
    [InlineData("=IF(ABS(0.3-0.1-0.2)<0.0001,0,9)", "0")]
    [InlineData("=ISERROR(B1)", "TRUE", "boolean")]
    [InlineData("=ISERROR(1/0)", "TRUE", "boolean")]
    [InlineData("=ISERROR(\"#N/A\")", "FALSE", "boolean")]
    [InlineData("=ISERROR(A1)", "FALSE", "boolean")]
    public void EvaluatesRoundingAndErrorPredicates(string formula, string expected, string resultType = "number")
    {
        using var workbook = CreateWorkbook([Scalar("B1", "#N/A", CellValues.Error), Formula("C1", formula[1..], "99")]);
        var cell = ReadCell(workbook, "C1");
        Assert.True(cell.Calculated);
        Assert.Equal(expected, cell.Value);
        Assert.Equal(resultType, cell.ResultType);
    }

    [Fact]
    public void RecalculatesMultilineLookupFormulasInPreviewAndAfterSave()
    {
        const string cost = "=IF(ISERROR(VLOOKUP(A1,F1:H2,2,FALSE)),\"\",\n\t A2*VLOOKUP(A1,F1:H2,2,FALSE))";
        const string harvest = "=IF(A2=0,\"\",\r\n A2*FLOOR(28/VLOOKUP(A1,F1:H2,3,FALSE),1))";
        using var workbook = CreateWorkbook([
            Scalar("A1", "Blue", CellValues.String), Scalar("A2", "4"),
            Scalar("F1", "Blue", CellValues.String), Scalar("G1", "30"), Scalar("H1", "7")]);
        BrowserChange[] changes =
        [
            new("Sheet1", "B1", cost, Formula: true),
            new("Sheet1", "C1", harvest, Formula: true)
        ];
        var preview = BrowserWorkbook.Preview(workbook, changes).Single().Cells;
        Assert.Equal(["120", "16"], preview.Where(cell => cell.Calculated).Select(cell => cell.Value));

        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        Assert.Equal("120", ReadCell(saved, "B1").Value);
        Assert.Equal("16", ReadCell(saved, "C1").Value);
    }

    [Fact]
    public void CalculatesLongImportedFormulasWithinTheParseBudget()
    {
        string CropPrice(string fallback) => Enumerable.Range(1, 8).Reverse().Aggregate(fallback,
            (rest, index) => $"IF(VLOOKUP(A1,'Sheet1'!$C$1:$D$3,2,FALSE)=\"Crop quality category {index}\",FLOOR(A2/3,1),\n{rest})");

        var formula = $"IF(A1=0,0,IF(A3,1.4*{CropPrice("0")},{CropPrice("0")}))";
        Assert.InRange(formula.Length, 1_360, 1_536);
        var overLength = formula + new string(' ', 1_537 - formula.Length);
        var overBudget = string.Join("+", Enumerable.Repeat("1", 193));
        using var workbook = CreateWorkbook([
            Scalar("A1", "1"), Formula("B1", formula, "99"),
            Scalar("C1", "1"), Scalar("D1", "Crop quality category 8", CellValues.String),
            Scalar("A2", "24"), Formula("B2", overLength, "99"),
            Scalar("A3", "0"), Formula("B3", overBudget, "99")]);
        Assert.Equal("8", ReadCell(workbook, "B1").Value);
        Assert.False(ReadCell(workbook, "B2").Calculated);
        Assert.False(ReadCell(workbook, "B3").Calculated);
        workbook.Position = 0;
        Assert.Throws<InvalidDataException>(() =>
            BrowserWorkbook.Apply(workbook, [new("Sheet1", "B4", "=" + formula, Formula: true)]));
    }

    [Fact]
    public void LeavesUnknownDependenciesUncalculatedInIsErrorAndSumProduct()
    {
        using var workbook = CreateWorkbook([
            Formula("A1", "UNSUPPORTED(1)", "42"), Formula("B1", "ISERROR(A1)", "99"),
            Formula("B2", "ISERROR(C2)", "99"), Formula("C2", "B2", "99"),
            Formula("B3", "SUMPRODUCT(A1:A2,C3:C4)", "99")]);
        foreach (var address in new[] { "B1", "B2", "B3" })
        {
            var cell = ReadCell(workbook, address);
            Assert.False(cell.Calculated);
            Assert.Empty(cell.Value);
        }
    }

    [Theory]
    [InlineData("=SUMPRODUCT(A1:B2,C1:D2)", "40", "number")]
    [InlineData("=SUMPRODUCT(A1:A2)", "2", "number")]
    [InlineData("=SUMPRODUCT(A1:A2,D1)", "#VALUE!", "error")]
    [InlineData("=SUMPRODUCT(A1:A2,C1:D1)", "#VALUE!", "error")]
    [InlineData("=SUMPRODUCT(A1:A3,C1:C3)", "#N/A", "error")]
    public void EvaluatesSumProductWithMatchingRangesAndNonNumericCells(string formula, string expected, string resultType)
    {
        using var workbook = CreateWorkbook([
            Scalar("A1", "2"), Scalar("A2", "11", CellValues.String), Scalar("A3", "#N/A", CellValues.Error),
            Scalar("B1", "1", CellValues.Boolean), Scalar("B2", "3"),
            Scalar("C1", "5"), Scalar("C2", "8"), Scalar("D1", "9"), Scalar("D2", "10"),
            Formula("E1", formula[1..], "99")]);
        var cell = ReadCell(workbook, "E1");
        Assert.True(cell.Calculated);
        Assert.Equal(expected, cell.Value);
        Assert.Equal(resultType, cell.ResultType);
    }

    [Fact]
    public void StopsSumProductWhenItExceedsThePerCellBudget()
    {
        using var workbook = CreateWorkbook([
            Scalar("A1", "3"), Formula("G1", "ISERROR(SUMPRODUCT(A1:F10000,A1:F10000))", "99"),
            Formula("G2", "SUMPRODUCT(A1:A2)", "99")]);
        var exhausted = ReadCell(workbook, "G1");
        Assert.False(exhausted.Calculated);
        Assert.Empty(exhausted.Value);
        Assert.Equal("3", ReadCell(workbook, "G2").Value);
    }

    [Fact]
    public void RecalculatesTwoCellSumProductAcrossSheets()
    {
        using var workbook = CreateWorkbook([Scalar("A1", "2"), Scalar("A2", "3")]);
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            var book = document.WorkbookPart!;
            var orders = book.AddNewPart<WorksheetPart>();
            orders.Worksheet = new Worksheet(new SheetData(
                new Row(Scalar("A1", "1.2")) { RowIndex = 1U },
                new Row(Scalar("A2", "3.4")) { RowIndex = 2U }));
            Assert.NotNull(book.Workbook);
            book.Workbook.Sheets!.Append(new Sheet { Id = book.GetIdOfPart(orders), Name = "Orders", SheetId = 2U });
        }
        workbook.Position = 0;

        BrowserChange[] changes =
        [
            new("Sheet1", "B1", "=ROUND(SUMPRODUCT(A1:A2,Orders!$A$1:$A$2),2)", Formula: true),
            new("Orders", "A2", "4.5")
        ];
        Assert.Equal("15.9", BrowserWorkbook.Preview(workbook, changes)[0].Cells.Single(cell => cell.Address == "B1").Value);
        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        Assert.Equal("15.9", BrowserWorkbook.Read(saved)[0].Cells.Single(cell => cell.Address == "B1").Value);
    }

    [Fact]
    public void KeepsFullPrecisionForDependenciesAndFormatsNumbersForText()
    {
        using var workbook = CreateWorkbook([
            Formula("A1", "0.1+0.2", "99"), Scalar("B1", "0.3"), Scalar("C1", "hit", CellValues.String),
            Formula("A2", "(A1-B1)*2^54", "99"), Formula("B2", "A1&\"\"", "99"),
            Formula("C2", "VLOOKUP(A1,B1:C1,2,FALSE)", "99")]);

        var cells = BrowserWorkbook.Read(workbook).Single().Cells.ToDictionary(cell => cell.Address);
        Assert.All(new[] { "A1", "A2", "B2", "C2" }, address => Assert.True(cells[address].Calculated));
        Assert.Equal("0.3", cells["A1"].Value);
        Assert.Equal("1", cells["A2"].Value);
        Assert.Equal("0.3", cells["B2"].Value);
        Assert.Equal("#N/A", cells["C2"].Value);
    }

    [Fact]
    public void BindsRepeatedFormulaTextInEachSheet()
    {
        const string formula = "InputValue+1";
        const string withLocalReference = "IF(FALSE,OnlyFirst,1)";
        using var workbook = CreateWorkbook([
            Scalar("A1", "4"), Formula("B1", formula, "99"), Formula("C1", withLocalReference, "99")]);
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            var book = document.WorkbookPart!;
            var second = book.AddNewPart<WorksheetPart>();
            second.Worksheet = new Worksheet(new SheetData(new Row(
                Scalar("A1", "11"), Formula("B1", formula, "99"), Formula("C1", withLocalReference, "99")) { RowIndex = 1U }));
            Assert.NotNull(book.Workbook);
            book.Workbook.Sheets!.Append(new Sheet { Id = book.GetIdOfPart(second), Name = "Sheet2", SheetId = 2U });
            book.Workbook.DefinedNames = new DefinedNames(
                new DefinedName("Sheet1!$A$1") { Name = "InputValue", LocalSheetId = 0U },
                new DefinedName("Sheet2!$A$1") { Name = "InputValue", LocalSheetId = 1U },
                new DefinedName("Sheet1!$A$1") { Name = "OnlyFirst", LocalSheetId = 0U });
            book.Workbook.CalculationProperties = new CalculationProperties { CalculationCompleted = false };
        }

        workbook.Position = 0;
        var sheets = BrowserWorkbook.Read(workbook);
        var firstCells = sheets[0].Cells.ToDictionary(cell => cell.Address);
        var secondCells = sheets[1].Cells.ToDictionary(cell => cell.Address);
        Assert.Equal("5", firstCells["B1"].Value);
        Assert.Equal("12", secondCells["B1"].Value);
        Assert.True(firstCells["C1"].Calculated);
        Assert.True(secondCells["C1"].ReadOnly);
        Assert.False(secondCells["C1"].Calculated);
    }

    [Theory]
    [InlineData("VLOOKUP(\"Widget\",$A$1:B$14,2,FALSE)", "first")]
    [InlineData("VLOOKUP(\"Widget\",Sheet1!$A$1:B$14,2,FALSE)", "first")]
    [InlineData("vlookup(\"Widget\",$B14:$A$1,2,0)", "first")]
    [InlineData("VLOOKUP(7,A1:B14,2.9,FALSE)", "numeric")]
    [InlineData("VLOOKUP(\"7\",A1:B14,\"2\",FALSE)", "text")]
    [InlineData("VLOOKUP(TRUE,A1:B14,2,FALSE)", "boolean")]
    [InlineData("VLOOKUP(0,A7:B9,2,FALSE)", "zero")]
    [InlineData("VLOOKUP(E1,A7:B9,2,FALSE)", "zero")]
    [InlineData("VLOOKUP(,A7:B9,2,FALSE)", "zero")]
    [InlineData("VLOOKUP(0,A7:B8,2,FALSE)", "#N/A", "error")]
    [InlineData("VLOOKUP(\"\",A7:B9,2,FALSE)", "empty text")]
    [InlineData("VLOOKUP(\"empty\",A1:B14,2,FALSE)", "0", "number")]
    [InlineData("VLOOKUP(\"empty\",A1:B14,2,FALSE)=\"\"", "TRUE", "boolean")]
    [InlineData("COUNT(VLOOKUP(\"empty\",A1:B14,2,FALSE))", "1", "number")]
    [InlineData("AVERAGE(VLOOKUP(\"empty\",A1:B14,2,FALSE),4)", "2", "number")]
    [InlineData("VLOOKUP(\"failure\",A1:B14,2,FALSE)", "#DIV/0!", "error")]
    [InlineData("VLOOKUP(A1,A1:B14,3,FALSE)", "#DIV/0!", "error")]
    [InlineData("VLOOKUP(\"Widget\",A1:B14,1/0,FALSE)", "#DIV/0!", "error")]
    [InlineData("VLOOKUP(\"Widget\",A1:B14,0.9,FALSE)", "#VALUE!", "error")]
    [InlineData("VLOOKUP(\"Widget\",A1:B14,,FALSE)", "#VALUE!", "error")]
    [InlineData("VLOOKUP(\"Widget\",A1:B14,3,FALSE)", "#REF!", "error")]
    [InlineData("VLOOKUP(\"absent\",A1:B14,3,FALSE)", "#N/A", "error")]
    [InlineData("VLOOKUP(\"Widget\",$A$2,1,FALSE)", "widget")]
    [InlineData("VLOOKUP(\"w*dge?\",A1:B14,2,FALSE)", "first")]
    [InlineData("VLOOKUP(\"x~*y\",A1:B14,2,FALSE)", "literal asterisk")]
    [InlineData("VLOOKUP(\"foo~\",A1:B14,2,FALSE)", "plain text")]
    [InlineData("VLOOKUP(A15,A1:B14,2,FALSE)", "#VALUE!", "error")]
    [InlineData("VLOOKUP(ROUND(0.1+0.2,1),A16:B16,2,FALSE)", "rounded")]
    public void EvaluatesExactLookupsWithExcelMatchingAndErrorRules(string formula, string expected, string resultType = "text")
    {
        using var workbook = CreateWorkbook([
            Scalar("A1", "#DIV/0!", CellValues.Error),
            Scalar("A2", "widget", CellValues.String), Scalar("B2", "first", CellValues.String),
            Scalar("A3", "WIDGET", CellValues.String), Scalar("B3", "second", CellValues.String),
            Scalar("A4", "7"), Scalar("B4", "numeric", CellValues.String),
            Scalar("A5", "7", CellValues.String), Scalar("B5", "text", CellValues.String),
            Scalar("A6", "true", CellValues.Boolean), Scalar("B6", "boolean", CellValues.String),
            Scalar("B7", "missing key", CellValues.String),
            Formula("A8", "\"\"", "8"), Scalar("B8", "empty text", CellValues.String),
            Scalar("A9", "0"), Scalar("B9", "zero", CellValues.String),
            Scalar("A10", "empty", CellValues.String),
            Scalar("A11", "failure", CellValues.String), Formula("B11", "1/0", "11"),
            Scalar("A12", "xy", CellValues.String),
            Scalar("A13", "x*y", CellValues.String), Scalar("B13", "literal asterisk", CellValues.String),
            Scalar("A14", "foo", CellValues.String), Scalar("B14", "plain text", CellValues.String),
            Scalar("A15", new string('a', 256), CellValues.String),
            Scalar("A16", "0.3"), Scalar("B16", "rounded", CellValues.String),
            Formula("F1", formula, "99")]);

        Assert.Equal(new BrowserCell("F1", expected, "=" + formula, false, true, RawType: "formula", ResultType: resultType), ReadCell(workbook, "F1"));
    }

    [Fact]
    public void SavesLookupAndRoundTogetherAsARealFormula()
    {
        const string formula = "=ROUND(VLOOKUP(D1,$A$1:$B$2,2,FALSE),1)";
        using var workbook = CreateWorkbook([
            Scalar("A1", "120"), Scalar("B1", "2.15"),
            Scalar("A2", "130"), Scalar("B2", "3.25"), Scalar("D1", "120")]);
        using var revised = BrowserWorkbook.Apply(workbook, [new("Sheet1", "E1", formula, Formula: true)]);
        Assert.Equal(new BrowserCell("E1", "2.2", formula, false, true, RawType: "formula", ResultType: "number"), ReadCell(revised, "E1"));

        revised.Position = 0;
        using (var document = SpreadsheetDocument.Open(revised, false))
        {
            var saved = Assert.Single(document.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>(),
                cell => cell.CellReference!.Value == "E1");
            Assert.Equal(formula[1..], saved.CellFormula!.Text);
            Assert.Null(saved.CellValue);
        }

        revised.Position = 0;
        using var updated = BrowserWorkbook.Apply(revised, [new("Sheet1", "D1", "130")]);
        Assert.Equal(new BrowserCell("E1", "3.3", formula, false, true, RawType: "formula", ResultType: "number"), ReadCell(updated, "E1"));
    }

    [Fact]
    public void LooksUpOnlyTheRequiredCellsAndDoesNotUseUnsupportedCaches()
    {
        using var workbook = CreateWorkbook([
            Scalar("A1", "7"), Formula("B1", "OtherSheet!A1", "19"), Scalar("C1", "25"),
            Formula("A2", "OtherSheet!A1", "8"), Scalar("B2", "26"),
            Scalar("A3", "8"), Scalar("B3", "27"),
            Formula("D1", "VLOOKUP(7,A1:C3,3,FALSE)", "99"),
            Formula("D2", "VLOOKUP(7,A1:C3,2,FALSE)", "99"),
            Formula("D3", "VLOOKUP(8,A1:C3,2,FALSE)", "99")]);

        var cells = BrowserWorkbook.Read(workbook).Single().Cells.ToDictionary(cell => cell.Address);
        Assert.Equal("25", cells["D1"].Value);
        Assert.True(cells["D1"].Calculated);
        foreach (var address in new[] { "D2", "D3" })
        {
            Assert.Empty(cells[address].Value);
            Assert.False(cells[address].Calculated);
        }
    }

    [Fact]
    public void CapsWildcardLookupWorkAndStillCalculatesOtherCells()
    {
        var pattern = "*" + new string('a', 200) + "b";
        var expensive = $"VLOOKUP(\"{pattern}\",A1:B2,2,FALSE)";
        using var workbook = CreateWorkbook([
            Scalar("A1", new string('a', 2_000), CellValues.String),
            Scalar("A2", "small", CellValues.String), Scalar("B2", "17"),
            Formula("C1", expensive, "99"), Formula("C2", "VLOOKUP(\"small\",A1:B2,2,FALSE)", "99")]);

        Assert.Equal(new BrowserCell("C1", "", "=" + expensive, false, RawType: "formula"), ReadCell(workbook, "C1"));
        Assert.Equal("17", ReadCell(workbook, "C2").Value);
    }

    [Fact]
    public void SavesRealFormulasAndCanOverwriteOrDeleteThem()
    {
        using var workbook = CreateWorkbook([
            Scalar("A1", "3"),
            Formula("B1", "A1*2", "222"),
            Formula("C1", "B1+1", "333")],
            withChain: true);
        using var revised = BrowserWorkbook.Apply(workbook, [
            new("Sheet1", "A1", "5"),
            new("Sheet1", "B1", "=A1*3", Formula: true),
            new("Sheet1", "C1", ""),
            new("Sheet1", "D1", "=SUM(A1:B1)", Formula: true),
            new("Sheet1", "E1", "=WEBSERVICE(\"https://example.test/\")")]);

        Assert.Equal(new BrowserCell("B1", "15", "=A1*3", false, true, RawType: "formula", ResultType: "number"), ReadCell(revised, "B1"));
        Assert.Equal(new BrowserCell("D1", "20", "=SUM(A1:B1)", false, true, RawType: "formula", ResultType: "number"), ReadCell(revised, "D1"));
        revised.Position = 0;
        using (var document = SpreadsheetDocument.Open(revised, false))
        {
            var part = document.WorkbookPart!;
            var cells = part.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .ToDictionary(cell => cell.CellReference!.Value!);
            Assert.Equal("A1*3", cells["B1"].CellFormula!.Text);
            Assert.Equal("SUM(A1:B1)", cells["D1"].CellFormula!.Text);
            Assert.Null(cells["D1"].CellValue);
            Assert.DoesNotContain("C1", cells.Keys);
            Assert.Null(cells["E1"].CellFormula);
            Assert.Equal("=WEBSERVICE(\"https://example.test/\")", cells["E1"].InlineString!.InnerText);
            Assert.Null(part.CalculationChainPart);
            Assert.True(part.Workbook!.CalculationProperties!.FullCalculationOnLoad!.Value);
        }

        revised.Position = 0;
        using var replaced = BrowserWorkbook.Apply(revised, [new("Sheet1", "B1", "11")]);
        Assert.Equal(new BrowserCell("B1", "11", null, false, RawType: "number"), ReadCell(replaced, "B1"));
        Assert.Equal("16", ReadCell(replaced, "D1").Value);
    }

    [Fact]
    public void CyclesAndUnsupportedDependenciesDoNotUseCachedResults()
    {
        using var workbook = CreateWorkbook([
            Formula("A1", "B1+1", "10"), Formula("B1", "A1+1", "11"),
            Formula("C1", "A1+2", "12"), Formula("D1", "D1", "13"),
            Formula("E1", "OtherSheet!A1", "14"), Formula("F1", "E1+1", "15"),
            Formula("G1", "SUM(A1:F1)", "16"), Formula("H1", "1+2", "17")]);

        var cells = BrowserWorkbook.Read(workbook).Single().Cells.ToDictionary(cell => cell.Address);
        foreach (var address in new[] { "A1", "B1", "C1", "D1", "F1", "G1" })
        {
            Assert.False(cells[address].Calculated);
            Assert.False(cells[address].ReadOnly);
            Assert.Empty(cells[address].Value);
        }
        Assert.True(cells["E1"].ReadOnly);
        Assert.False(cells["E1"].Calculated);
        Assert.Equal("3", cells["H1"].Value);
    }

    [Fact]
    public void AllowsSupportedSharedFormulasBesideProtectedArrayFormulasAndBlocksArrayDependencies()
    {
        var sharedMaster = new CellFormula("A1*3")
            { FormulaType = CellFormulaValues.Shared, SharedIndex = 0, Reference = "B1:B2" };
        var sharedFollower = new CellFormula { FormulaType = CellFormulaValues.Shared, SharedIndex = 0 };
        var array = new CellFormula("SUM(A1:A2)")
            { FormulaType = CellFormulaValues.Array, Reference = "C1:C2" };
        using var workbook = CreateWorkbook([
            Scalar("A1", "3"), Formula("B1", sharedMaster, "9"), Formula("C1", array, "4"),
            Formula("D1", "C2+1", "5"), Formula("E1", "B2+1", "4"),
            Scalar("A2", "1"), Formula("B2", sharedFollower, "3"), Scalar("C2", "4")]);

        var cells = BrowserWorkbook.Read(workbook).Single().Cells.ToDictionary(cell => cell.Address);
        foreach (var address in new[] { "B1", "B2" })
        {
            Assert.False(cells[address].ReadOnly);
            Assert.True(cells[address].Calculated);
        }
        foreach (var address in new[] { "C1", "C2" })
        {
            Assert.True(cells[address].ReadOnly);
            Assert.False(cells[address].Calculated);
            workbook.Position = 0;
            Assert.Throws<InvalidDataException>(() =>
                BrowserWorkbook.Apply(workbook, [new("Sheet1", address, "=1", Formula: true)]));
        }
        Assert.Empty(cells["D1"].Value);
        Assert.Equal("4", cells["E1"].Value);
    }

    [Fact]
    public void PreviewAndApplyRejectTheFirstFormulaBeyondTheParseDepthLimit()
    {
        // Parsing starts at depth zero and permits depths through 32.
        var formula = "=" + new string('(', 33) + "1" + new string(')', 33);
        using var workbook = CreateWorkbook([Scalar("A1", "3")]);
        BrowserChange[] changes = [new("Sheet1", "B1", formula, Formula: true)];
        var preview = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(workbook, changes));
        workbook.Position = 0;
        var apply = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, changes));
        Assert.Equal(preview.Message, apply.Message);
    }

    [Fact]
    public void CapsRepetitiveRangeWork()
    {
        var expensive = string.Join("+", Enumerable.Repeat("SUM(B1:Z1200)", 4));
        var stored = Enumerable.Range(1, 1200).SelectMany(row => Enumerable.Range('B', 25)
            .Select(column => Scalar($"{(char)column}{row}", "1")));
        using var workbook = CreateWorkbook([
            Formula("A1", expensive, "99"), Formula("A2", "SUM(B1:Z1200)", "99"), .. stored]);

        var cells = BrowserWorkbook.Read(workbook).Single().Cells;
        Assert.Equal(new BrowserCell("A1", "", "=" + expensive, false, RawType: "formula"), cells[0]);
        Assert.Equal(new BrowserCell("A2", "30000", "=SUM(B1:Z1200)", false, true, RawType: "formula", ResultType: "number"),
            Assert.Single(cells, cell => cell.Address == "A2"));
    }

    [Fact]
    public void CalculatesSparseRangesAndSavesTheFarCorner()
    {
        using var workbook = CreateWorkbook([Scalar("B2", "3"), Scalar("DX10000", "17")]);
        BrowserChange[] changes =
        [
            new("Sheet1", "A1", "=SUM(B2:DX10000)", Formula: true),
            new("Sheet1", "A2", "=COUNT(B2:DX10000)", Formula: true),
            new("Sheet1", "A3", "=AND(B2:DX10000)", Formula: true),
            new("Sheet1", "A4", "=COUNTIF(B1:DX10000,\"\")", Formula: true),
            new("Sheet1", "DX10000", "=B2+4", Formula: true)
        ];
        var preview = BrowserWorkbook.Preview(workbook, changes).Single().Cells;
        Assert.Equal(["10", "2", "TRUE", "1269998", "7"], preview.Where(cell => cell.Calculated).Select(cell => cell.Value));

        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        Assert.Equal(preview.Where(cell => cell.Calculated).Select(cell => (cell.Address, cell.Value)),
            BrowserWorkbook.Read(saved).Single().Cells.Where(cell => cell.Calculated).Select(cell => (cell.Address, cell.Value)));
    }

    [Fact]
    public void LimitsDependencyDepthAndStillCalculatesShorterDependencies()
    {
        var chain = Enumerable.Range(1, 100).Select(row =>
            row == 100 ? Scalar("A100", "3") : Formula($"A{row}", $"A{row + 1}+1", "99")).ToArray();
        using var workbook = CreateWorkbook(chain);

        var cells = BrowserWorkbook.Read(workbook).Single().Cells.ToDictionary(cell => cell.Address);
        Assert.False(cells["A1"].Calculated);
        Assert.Empty(cells["A1"].Value);
        Assert.True(cells["A99"].Calculated);
        Assert.Equal("4", cells["A99"].Value);
    }

    private static BrowserCell ReadCell(Stream workbook, string address)
    {
        workbook.Position = 0;
        return Assert.Single(BrowserWorkbook.Read(workbook).Single().Cells, cell => cell.Address == address);
    }

    private static MemoryStream CreateWorkbook(Cell[] cells, bool withChain = false)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            var worksheet = workbook.AddNewPart<WorksheetPart>();
            var rows = cells.GroupBy(cell => uint.Parse(
                    string.Concat(cell.CellReference!.Value!.SkipWhile(char.IsAsciiLetter)), CultureInfo.InvariantCulture))
                .Select(group => new Row(group) { RowIndex = group.Key });
            worksheet.Worksheet = new Worksheet(new SheetData(rows));
            workbook.Workbook = new Workbook(new Sheets(new Sheet { Id = workbook.GetIdOfPart(worksheet), SheetId = 1U, Name = "Sheet1" }));
            if (withChain)
            {
                var chain = workbook.AddNewPart<CalculationChainPart>();
                chain.CalculationChain = new CalculationChain(
                    new CalculationCell { CellReference = "B1", SheetId = 1 },
                    new CalculationCell { CellReference = "C1" });
            }
        }
        stream.Position = 0;
        return stream;
    }

    private static Cell Scalar(string address, string value, CellValues? type = null) =>
        new() { CellReference = address, CellValue = new CellValue(value), DataType = type is { } dataType ? new(dataType) : null };

    private static Cell Formula(string address, string formula, string cache) => Formula(address, new CellFormula(formula), cache);

    private static Cell Formula(string address, CellFormula formula, string cache) =>
        new() { CellReference = address, CellFormula = formula, CellValue = new CellValue(cache) };
}
