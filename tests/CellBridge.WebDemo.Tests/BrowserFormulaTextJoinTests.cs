using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserFormulaTextJoinTests
{
    [Theory]
    [InlineData("=IF(A2=\"\",\"\",TEXTJOIN(\",\",TRUE,A2,\"ARTISAN 1\"))", "", "text")]
    [InlineData("=IF(A3=\"\",\"\",TEXTJOIN(\",\",TRUE,A3,\"ARTISAN 1\"))", "crop,ARTISAN 1", "text")]
    [InlineData("=TEXTJOIN(C2,C3,'Data sheet'!B4:A2,\"\",7, FALSE)", "first|crop|2|TRUE|7|FALSE", "text")]
    [InlineData("=TEXTJOIN(C2,FALSE,A2:B4,\"\",A2)", "|first|crop|2||TRUE||", "text")]
    [InlineData("=TEXTJOIN(4,1,A2,B2,B3)", "first42", "text")]
    [InlineData("=TEXTJOIN(\"\",FALSE,B2:B3,\"!\")", "first2!", "text")]
    [InlineData("=TEXTJOIN(\",\",TRUE,A2,A4,\"\")", "", "text")]
    [InlineData("=TEXTJOIN(\",\",\"yes\",B2)", "#VALUE!", "error")]
    [InlineData("=TEXTJOIN(#REF!,TRUE,B2)", "#REF!", "error")]
    [InlineData("=TEXTJOIN(\",\",#REF!,B2)", "#REF!", "error")]
    [InlineData("=TEXTJOIN(\",\",TRUE,C2:C4)", "#DIV/0!", "error")]
    [InlineData("=IFERROR(TEXTJOIN(\",\",FALSE,B2,#REF!),\"missing\")", "missing", "text")]
    [InlineData("=IF($A43=\"\",\"\",IF(#REF!=TRUE,#REF!,\"\"))", "", "text")]
    [InlineData("=IF($A44=\"\",\"\",IF(#REF!=TRUE,#REF!,\"\"))", "#REF!", "error")]
    [InlineData("=IF(FALSE,#REF!,5)", "5", "number")]
    [InlineData("=IFERROR(42,#REF!)", "42", "number")]
    [InlineData("=IFERROR(1+#ref!,7)", "7", "number")]
    [InlineData("=ISERROR(#REF!)", "TRUE", "boolean")]
    [InlineData("=#REF!", "#REF!", "error")]
    [InlineData("=TEXTJOIN(\",\",TRUE,\"_xlfn.TEXTJOIN(\",\"#REF!\")", "_xlfn.TEXTJOIN(,#REF!", "text")]
    public void PreviewsAndReopensSupportedFormulas(string formula, string expected, string resultType)
    {
        using var workbook = CreateWorkbook();
        BrowserChange[] changes = [new("Data sheet", "E1", formula, Formula: true)];
        var preview = ReadResult(BrowserWorkbook.Preview(workbook, changes));
        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        var reopened = ReadResult(BrowserWorkbook.Read(saved));

        Assert.Equal(preview, reopened);
        Assert.Equal(expected, reopened.Value);
        Assert.Equal(resultType, reopened.ResultType);
        Assert.True(reopened.Calculated);
        Assert.False(reopened.ReadOnly);
    }

    [Theory]
    [InlineData("TEXTJOIN")]
    [InlineData("_xlfn.TEXTJOIN")]
    public void RecalculatesImportedFormulaInsteadOfUsingItsCache(string function)
    {
        var formula = $"IF(A3=\"\",\"\",{function}(\",\",TRUE,A3,\"ARTISAN 1\"))";
        using var workbook = CreateWorkbook(formula);
        var result = ReadResult(BrowserWorkbook.Read(workbook));

        Assert.Equal("=IF(A3=\"\",\"\",TEXTJOIN(\",\",TRUE,A3,\"ARTISAN 1\"))", result.Formula);
        Assert.Equal("crop,ARTISAN 1", result.Value);
        Assert.True(result.Calculated);
        Assert.False(result.ReadOnly);
    }

    [Fact]
    public void LeavesRangeUncalculatedWhenAReferencedResultIsUnavailable()
    {
        using var workbook = CreateWorkbook("TEXTJOIN(\",\",TRUE,C5:C6)");
        var result = ReadResult(BrowserWorkbook.Read(workbook));

        Assert.Empty(result.Value);
        Assert.False(result.Calculated);
        Assert.False(result.ReadOnly);
    }

    [Theory]
    [InlineData("=TEXTJOIN(\",\",TRUE)")]
    [InlineData("=TEXTJOIN(,TRUE,B2)")]
    [InlineData("=TEXTJOIN(\",\",,B2)")]
    [InlineData("=TEXTJOIN(\",\",TRUE,B2,)")]
    [InlineData("=TEXTJOIN(A2:B2,TRUE,B2)")]
    [InlineData("=TEXTJOIN(\",\",A2:B2,B2)")]
    [InlineData("=TEXTJOIN(\",\",TRUE,A:A)")]
    [InlineData("=TEXTJOIN(\",\",TRUE,A1:A10001)")]
    [InlineData("=TEXTJOIN(\",\",TRUE,[1]Sheet1!A1)")]
    [InlineData("=IF(TRUE,\"ok\",TEXTJOIN(\",\",TRUE,MissingSheet!A1))")]
    [InlineData("=IF(TRUE,\"ok\",'[1]Sheet1'!A1)")]
    [InlineData("=IF(TRUE,\"ok\",#REF!A1)")]
    [InlineData("=IF(TRUE,\"ok\",#REF! A1)")]
    [InlineData("=IF(TRUE,\"ok\",A1:#REF!)")]
    [InlineData("=IF(TRUE,\"ok\",#REF!:A1)")]
    [InlineData("=IF(TRUE,\"ok\",#REF)")]
    [InlineData("=__xludf.TEXTJOIN(\",\",TRUE,B2)")]
    public void RejectsUnsupportedSyntaxAndReferences(string formula)
    {
        using var workbook = CreateWorkbook();
        BrowserChange[] changes = [new("Data sheet", "E1", formula, Formula: true)];
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(workbook, changes));
        workbook.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, changes));
    }

    [Theory]
    [InlineData(32_765, "text")]
    [InlineData(32_766, "error")]
    public void EnforcesTheCellTextLimitIncludingTheDelimiter(int length, string resultType)
    {
        var text = new string('x', length);
        using var workbook = CreateWorkbook();
        BrowserChange[] changes =
        [
            new("Data sheet", "H1", text),
            new("Data sheet", "E1", "=TEXTJOIN(\",\",TRUE,H1,\"!\")", Formula: true)
        ];
        var result = ReadResult(BrowserWorkbook.Preview(workbook, changes));

        Assert.Equal(resultType, result.ResultType);
        Assert.Equal(resultType == "text" ? text + ",!" : "#VALUE!", result.Value);
    }

    [Fact]
    public void CountsMissingCellsAgainstTheStepLimitWhenTheyAreIncluded()
    {
        using var workbook = CreateWorkbook();
        BrowserChange[] changes =
        [
            new("Data sheet", "E1", "=TEXTJOIN(\"\",FALSE,J1:DX10000)", Formula: true),
            new("Data sheet", "F1", "=TEXTJOIN(\"\",TRUE,J1:DX10000,\"done\")", Formula: true)
        ];
        var cells = BrowserWorkbook.Preview(workbook, changes).Single().Cells;

        Assert.False(cells.Single(cell => cell.Address == "E1").Calculated);
        Assert.Equal("done", cells.Single(cell => cell.Address == "F1").Value);
    }

    [Theory]
    [InlineData("")]
    [InlineData("_XLFN.")]
    public void PersistsThePrefixOnlyOnRealCalls(string inputPrefix)
    {
        const string visible = "TEXTJOIN(\",\",TRUE,TEXTJOIN(\"\",TRUE,B2),\"TEXTJOIN( _xlfn.TEXTJOIN(\")";
        const string stored = "_xlfn.TEXTJOIN(\",\",TRUE,_xlfn.TEXTJOIN(\"\",TRUE,B2),\"TEXTJOIN( _xlfn.TEXTJOIN(\")";
        using var workbook = CreateWorkbook();
        BrowserChange[] changes = [new("Data sheet", "E1", "=" + inputPrefix + visible, Formula: true)];
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        Assert.Equal("=" + visible, ReadResult(BrowserWorkbook.Read(saved)).Formula);

        saved.Position = 0;
        using var document = SpreadsheetDocument.Open(saved, false);
        var worksheet = Assert.Single(document.WorkbookPart!.WorksheetParts).Worksheet!;
        var cell = worksheet.Descendants<Cell>().Single(cell => cell.CellReference?.Value == "E1");
        Assert.Equal(stored, cell.CellFormula!.Text);
        Assert.Null(cell.CellValue);
    }

    private static BrowserCell ReadResult(BrowserSheet[] sheets) =>
        sheets.Single().Cells.Single(cell => cell.Address == "E1");

    private static MemoryStream CreateWorkbook(string? formula = null)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            var sheet = workbook.AddNewPart<WorksheetPart>();
            var data = new SheetData(
                new Row(Value("B2", "first", CellValues.String), Value("C2", "|", CellValues.String)) { RowIndex = 2U },
                new Row(Value("A3", "crop", CellValues.String), Value("B3", "2", CellValues.Number),
                    Value("C3", "1", CellValues.Boolean)) { RowIndex = 3U },
                new Row(Formula("A4", "\"\""), Value("B4", "1", CellValues.Boolean),
                    Value("C4", "#DIV/0!", CellValues.Error)) { RowIndex = 4U },
                new Row(Formula("C5", "INDIRECT(\"B2\")")) { RowIndex = 5U },
                new Row(Value("A44", "crop", CellValues.String)) { RowIndex = 44U });
            if (formula is not null)
                data.PrependChild(new Row(Formula("E1", formula)) { RowIndex = 1U });
            sheet.Worksheet = new Worksheet(data);
            workbook.Workbook = new Workbook(new Sheets(new Sheet
                { Id = workbook.GetIdOfPart(sheet), SheetId = 1U, Name = "Data sheet" }));
        }
        stream.Position = 0;
        return stream;
    }

    private static Cell Value(string address, string value, CellValues type) =>
        new() { CellReference = address, CellValue = new CellValue(value), DataType = type };

    private static Cell Formula(string address, string formula) =>
        new() { CellReference = address, CellFormula = new CellFormula(formula), CellValue = new CellValue("123") };
}
