using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserFormulaLookupTests
{
    [Theory]
    [InlineData("=XLOOKUP(\"WIDGET\",ReadingTable[Key],LookupValues)", "first", "text")]
    [InlineData("=_xlfn.XLOOKUP(\"widget\",ReadingTable[Key],LookupValues,\"miss\",0,1)", "first", "text")]
    [InlineData("=XLOOKUP(7,ReadingTable[Key],LookupValues)", "42", "number")]
    [InlineData("=XLOOKUP(\"7\",ReadingTable[Key],LookupValues)", "text", "text")]
    [InlineData("=XLOOKUP(\"x?y\",ReadingTable[Key],LookupValues,\"miss\")", "miss", "text")]
    [InlineData("=XLOOKUP(\"x*y\",ReadingTable[Key],LookupValues)", "0", "number")]
    [InlineData("=XLOOKUP(\"x*y\",ReadingTable[Key],LookupValues)=\"\"", "TRUE", "boolean")]
    [InlineData("=XLOOKUP(,ReadingTable[Key],LookupValues)", "blank key", "text")]
    [InlineData("=XLOOKUP(\"\",ReadingTable[Key],LookupValues)", "empty text", "text")]
    [InlineData("=XLOOKUP(\"widget\",ReadingTable[Key],LookupValues,1/0)", "first", "text")]
    [InlineData("=XLOOKUP(\"absent\",ReadingTable[Key],LookupValues,,0,1)", "#N/A", "error")]
    [InlineData("=XLOOKUP(\"error\",ReadingTable[Key],LookupValues,\"miss\")", "#REF!", "error")]
    [InlineData("=XLOOKUP(1/0,ReadingTable[Key],LookupValues,\"miss\")", "#DIV/0!", "error")]
    [InlineData("=XLOOKUP(\"winner\",'Source data'!D1:E1,'Source data'!D2:E2)", "8", "number")]
    [InlineData("=XLOOKUP(\"widget\",ReadingTable[Key],LookupValues,,,-1)", "second", "text")]
    [InlineData("=XLOOKUP(\"wi*et\",ReadingTable[Key],LookupValues,,2)", "first", "text")]
    [InlineData("=XLOOKUP(\"w?dget*\",ReadingTable[Key],LookupValues,1/0,2,-1)", "second", "text")]
    [InlineData("=XLOOKUP(\"?\",'Source data'!A5:A6,'Source data'!B5:B6,,2)", "text", "text")]
    [InlineData("=XLOOKUP(\"x~*y\",ReadingTable[Key],LookupValues,,2)", "0", "number")]
    [InlineData("=XLOOKUP(\"x~?y\",'Source data'!D4:E4,'Source data'!D5:E5,,2)", "question mark", "text")]
    [InlineData("=XLOOKUP(\"x~~y\",'Source data'!D4:E4,'Source data'!D5:E5,,2,-1)", "tilde", "text")]
    [InlineData("=XLOOKUP(\"e*r\",ReadingTable[Key],LookupValues,\"miss\",2,-1)", "#REF!", "error")]
    [InlineData("=XLOOKUP(8,ReadingTable[Key],LookupValues,,-1)", "42", "number")]
    [InlineData("=XLOOKUP(0,'Source data'!H1:M1,'Source data'!H2:M2,,-1)", "first -2", "text")]
    [InlineData("=XLOOKUP(0,'Source data'!H1:M1,'Source data'!H2:M2,,-1,-1)", "last -2", "text")]
    [InlineData("=XLOOKUP(0,'Source data'!H1:M1,'Source data'!H2:M2,,1,+1)", "first 5", "text")]
    [InlineData("=XLOOKUP(0,'Source data'!H1:M1,'Source data'!H2:M2,,1,-1)", "last 5", "text")]
    [InlineData("=XLOOKUP(5,'Source data'!H1:M1,'Source data'!H2:M2,1/0,1,-1)", "last 5", "text")]
    [InlineData("=XLOOKUP(-11,'Source data'!H1:M1,'Source data'!H2:M2,\"below\",-1)", "below", "text")]
    [InlineData("=XLOOKUP(21,'Source data'!H1:M1,'Source data'!H2:M2,,1,-1)", "#N/A", "error")]
    [InlineData("=MONTH(XLOOKUP(DATE(2024,2,1),ReadingTable[Key],LookupValues))", "3", "number")]
    [InlineData("=MATCH(\"wi*et\",ReadingTable[Key],0)", "2", "number")]
    [InlineData("=MATCH(\"x~*y\",ReadingTable[Key],0)", "8", "number")]
    [InlineData("=MATCH(\"winner\",'Source data'!D1:E1,0)", "2", "number")]
    [InlineData("=MATCH(\"absent\",ReadingTable[Key],0)", "#N/A", "error")]
    [InlineData("=MATCH(0,'Source data'!H3:M3)", "3", "number")]
    [InlineData("=MATCH(-2,'Source data'!H3:M3,1)", "3", "number")]
    [InlineData("=MATCH(0,'Source data'!H4:M4,-1)", "3", "number")]
    [InlineData("=MATCH(-2,'Source data'!H4:M4,-1)", "5", "number")]
    [InlineData("=MATCH(-11,'Source data'!H3:M3,1)", "#N/A", "error")]
    [InlineData("=MATCH(21,'Source data'!H4:M4,-1)", "#N/A", "error")]
    [InlineData("=MATCH(1/0,'Source data'!H3:M3)", "#DIV/0!", "error")]
    [InlineData("=INDEX(LookupValues,MATCH(\"widget\",ReadingTable[Key],0))", "first", "text")]
    [InlineData("=INDEX('Source data'!D2:E2,2)", "8", "number")]
    [InlineData("=INDEX('Source data'!D2:E2,,2)", "8", "number")]
    [InlineData("=INDEX(LookupValues,2,)", "first", "text")]
    [InlineData("=INDEX('Source data'!D1:E2,2,2)", "8", "number")]
    [InlineData("=INDEX('Source data'!D1:E2,3,1)", "#REF!", "error")]
    [InlineData("=INDEX('Source data'!D1:E2,1/0,1)", "#DIV/0!", "error")]
    [InlineData("=INDEX(LookupValues,8)", "0", "number")]
    [InlineData("=SUM(INDEX(LookupValues,2))", "0", "number")]
    [InlineData("=AND('Source data'!D1:E2,NOT(0),TRUE)", "TRUE", "boolean")]
    [InlineData("=AND('Source data'!D1:E1)", "#VALUE!", "error")]
    [InlineData("=AND(FALSE,1/0)", "#DIV/0!", "error")]
    [InlineData("=OR(TRUE,1/0)", "#DIV/0!", "error")]
    [InlineData("=OR('Source data'!A12:A13,FALSE)", "FALSE", "boolean")]
    [InlineData("=NOT('Source data'!A12)", "TRUE", "boolean")]
    public void PreviewAndReopenCalculateSupportedFormulas(string formula, string expected, string resultType)
    {
        using var workbook = CreateWorkbook();
        BrowserChange[] changes = [new("Results", "A1", formula, Formula: true)];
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
    [InlineData("=XLOOKUP(7,ReadingTable[Key],LookupValues,,3)")]
    [InlineData("=XLOOKUP(7,ReadingTable[Key],LookupValues,,-2)")]
    [InlineData("=XLOOKUP(7,ReadingTable[Key],LookupValues,,0,2)")]
    [InlineData("=XLOOKUP(7,ReadingTable[Key],LookupValues,,0,-2)")]
    [InlineData("=XLOOKUP(7,ReadingTable[Key],LookupValues,,0,0)")]
    [InlineData("=XLOOKUP(7,ReadingTable[Key],LookupValues,,B1)")]
    [InlineData("=XLOOKUP(7,ReadingTable[Key],LookupValues,,0,1-2)")]
    [InlineData("=XLOOKUP(7,ReadingTable[Key],'Source data'!B2:C11)")]
    [InlineData("=XLOOKUP(7,ReadingTable[Key],'Source data'!B2:B10)")]
    [InlineData("=XLOOKUP(7,ReadingTable[Key],LookupValues,MissingSheet!A1)")]
    [InlineData("=MATCH(7,ReadingTable[Key],2)")]
    [InlineData("=MATCH(7,ReadingTable[Key],B1)")]
    [InlineData("=MATCH(7,'Source data'!A2:B11,0)")]
    [InlineData("=INDEX('Source data'!A2:B11,2)")]
    [InlineData("=INDEX('Source data'!A2:B11,2,)")]
    [InlineData("=INDEX('Source data'!A2:B11,,2)")]
    [InlineData("=INDEX('Source data'!A2:B11,0,1)")]
    [InlineData("=INDEX('Source data'!A2:B11,1,0)")]
    [InlineData("=NOT('Source data'!A2:B11)")]
    public void RejectsUnsupportedModesAndArrayResults(string formula)
    {
        using var workbook = CreateWorkbook();
        BrowserChange[] changes = [new("Results", "A1", formula, Formula: true)];
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(workbook, changes));
        workbook.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, changes));
    }

    [Theory]
    [InlineData("=MATCH(-4,'Source data'!H5:K5)")]
    [InlineData("=MATCH(0,'Source data'!H3:M3,-1)")]
    [InlineData("=MATCH(7,ReadingTable[Key],1)")]
    [InlineData("=MATCH(\"7\",'Source data'!H3:M3,1)")]
    [InlineData("=XLOOKUP(\"5\",'Source data'!H1:M1,'Source data'!H2:M2,\"miss\",1)")]
    public void LeavesUnsupportedApproximateInputsUncalculated(string formula)
    {
        using var workbook = CreateWorkbook();
        BrowserChange[] changes = [new("Results", "A1", formula, Formula: true)];
        var preview = ReadResult(BrowserWorkbook.Preview(workbook, changes));
        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        Assert.Equal(preview, ReadResult(BrowserWorkbook.Read(saved)));
        Assert.False(preview.Calculated);
        Assert.Empty(preview.Value);
    }

    [Fact]
    public void KeepsTheCacheForExistingBinarySearchFormulas()
    {
        const string formula = "_xlfn.XLOOKUP(7,ReadingTable[Key],LookupValues,,0,-2)";
        using var workbook = CreateWorkbook();
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            var sheet = document.WorkbookPart!.WorksheetParts.First().Worksheet!;
            sheet.GetFirstChild<SheetData>()!.Append(new Row(Formula("A1", formula)) { RowIndex = 1U });
        }
        workbook.Position = 0;
        var cell = ReadResult(BrowserWorkbook.Read(workbook));
        Assert.Equal("=" + formula, cell.Formula);
        Assert.Equal("123", cell.Value);
        Assert.False(cell.Calculated);
        Assert.True(cell.ReadOnly);
    }

    [Theory]
    [InlineData("")]
    [InlineData("_XLFN.")]
    public void SavesOnlyActualXlookupCallsWithTheFutureFunctionPrefix(string inputPrefix)
    {
        const string formula = "=xlookup(\"wi*et\",ReadingTable[Key],LookupValues,,2,-1)&\"_xlfn.XLOOKUP( xlookup(\"";
        const string persisted = "_xlfn.xlookup(\"wi*et\",ReadingTable[Key],LookupValues,,2,-1)&\"_xlfn.XLOOKUP( xlookup(\"";
        using var workbook = CreateWorkbook();
        BrowserChange[] changes = [new("Results", "A1", "=" + inputPrefix + formula[1..], Formula: true)];
        Assert.Equal(formula, ReadResult(BrowserWorkbook.Preview(workbook, changes)).Formula);
        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        Assert.Equal(formula, ReadResult(BrowserWorkbook.Read(saved)).Formula);
        saved.Position = 0;
        using (var document = SpreadsheetDocument.Open(saved, false))
        {
            var sheet = document.WorkbookPart!.WorksheetParts.First();
            var cell = Assert.Single(sheet.Worksheet!.Descendants<Cell>());
            Assert.Equal(persisted, cell.CellFormula!.Text);
            Assert.Null(cell.CellValue);
        }
        saved.Position = 0;
        using var unchanged = BrowserWorkbook.Apply(saved, changes);
        Assert.Equal(saved.ToArray(), unchanged.ToArray());
    }

    [Fact]
    public void ReopensXlookupThatGainsStorageCharactersAtTheFormulaLimit()
    {
        const string lookup = "XLOOKUP(7,ReadingTable[Key],LookupValues)";
        var formula = "=" + new string(' ', 1023 - lookup.Length) + lookup;
        using var workbook = CreateWorkbook();
        BrowserChange[] changes = [new("Results", "A1", formula, Formula: true)];
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        var cell = ReadResult(BrowserWorkbook.Read(saved));
        Assert.Equal("42", cell.Value);
        Assert.Equal(formula, cell.Formula);
    }

    [Fact]
    public void ReopensXlookupWithAnExpandedThisRowSelectorAtTheFormulaLimit()
    {
        const string lookup = "XLOOKUP(ReadingTable[@Key],ReadingTable[Key],LookupValues)";
        var formula = "=" + new string(' ', 1023 - lookup.Length) + lookup;
        using var workbook = CreateWorkbook();
        BrowserChange[] changes = [new("Source data", "C5", formula, Formula: true)];
        var preview = BrowserWorkbook.Preview(workbook, changes)[1].Cells.Single(cell => cell.Address == "C5");
        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        var reopened = BrowserWorkbook.Read(saved)[1].Cells.Single(cell => cell.Address == "C5");
        Assert.Equal("42", preview.Value);
        Assert.Equal(preview, reopened);
        saved.Position = 0;
        using var document = SpreadsheetDocument.Open(saved, false);
        var source = document.WorkbookPart!.WorksheetParts.Last().Worksheet!;
        var stored = Assert.Single(source.Descendants<Cell>(), cell => cell.CellReference?.Value == "C5");
        Assert.Contains("_xlfn.XLOOKUP(ReadingTable[[#This Row],[Key]]", stored.CellFormula!.Text);
    }

    [Theory]
    [InlineData("=XLOOKUP('Source data'!F1,'Source data'!F2:F5,'Source data'!F2:F5)")]
    [InlineData("=XLOOKUP(\"*z\",'Source data'!F2:F5,'Source data'!F2:F5,,2,-1)")]
    public void CapsLookupWorkAndStillCalculatesOtherCells(string formula)
    {
        var key = new string('x', 30_000);
        using var workbook = CreateWorkbook(key);
        BrowserChange[] changes =
        [
            new("Results", "A1", formula, Formula: true),
            new("Results", "B1", "=XLOOKUP(7,ReadingTable[Key],LookupValues)", Formula: true)
        ];
        var cells = BrowserWorkbook.Preview(workbook, changes).First().Cells;
        Assert.False(cells[0].Calculated);
        Assert.Empty(cells[0].Value);
        Assert.True(cells[1].Calculated);
        Assert.Equal("42", cells[1].Value);
    }

    [Fact]
    public void DoesNotReadUnselectedResultsOrUseAnUnsupportedDependencyCache()
    {
        using var workbook = CreateWorkbook();
        BrowserChange[] changes =
        [
            new("Results", "A1", "=XLOOKUP(\"widget\",'Source data'!A2:A3,'Source data'!G2:G3)", Formula: true),
            new("Results", "B1", "=XLOOKUP(9,'Source data'!G2:G3,'Source data'!G2:G3,,,-1)", Formula: true),
            new("Results", "C1", "=XLOOKUP(\"widget\",'Source data'!A3:A4,'Source data'!G2:G3,\"miss\")", Formula: true),
            new("Results", "D1", "=MATCH(9,'Source data'!G2:G3,0)", Formula: true),
            new("Results", "E1", "=XLOOKUP(10,'Source data'!G2:G3,'Source data'!G2:G3,\"miss\",-1,-1)", Formula: true)
        ];
        var cells = BrowserWorkbook.Preview(workbook, changes).First().Cells;
        Assert.All(cells.Take(2), cell =>
        {
            Assert.True(cell.Calculated);
            Assert.Equal("9", cell.Value);
        });
        Assert.All(cells.Skip(2), cell =>
        {
            Assert.False(cell.Calculated);
            Assert.Empty(cell.Value);
        });
    }

    private static BrowserCell ReadResult(BrowserSheet[] sheets) => Assert.Single(sheets.First().Cells);

    private static MemoryStream CreateWorkbook(string? longKey = null)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            var results = workbook.AddNewPart<WorksheetPart>();
            results.Worksheet = new Worksheet(new SheetData());
            var source = workbook.AddNewPart<WorksheetPart>();
            var table = source.AddNewPart<TableDefinitionPart>();
            var data = new SheetData(
                new Row(Text("A1", "Key"), Text("B1", "Result"), Text("D1", "other"), Text("E1", "winner"),
                    Value("H1", "5"), Value("I1", "-10"), Value("J1", "5"), Value("K1", "-2"), Value("L1", "20"),
                    Value("M1", "-2")) { RowIndex = 1U },
                new Row(Value("A2", "#DIV/0!", CellValues.Error), Text("B2", "ignored"), Value("D2", "4"), Value("E2", "8"),
                    Formula("G2", "INDIRECT(\"G3\")"), Text("H2", "first 5"), Text("I2", "-10"), Text("J2", "last 5"),
                    Text("K2", "first -2"), Text("L2", "20"), Text("M2", "last -2")) { RowIndex = 2U },
                new Row(Text("A3", "widget"), Text("B3", "first"), Value("G3", "9"),
                    Value("H3", "-10"), Value("I3", "-2"), Value("J3", "-2"), Value("K3", "5"), Value("L3", "5"),
                    Value("M3", "20")) { RowIndex = 3U },
                new Row(Text("A4", "WIDGET"), Text("B4", "second"), Text("D4", "x?y"), Text("E4", "x~y"),
                    Value("H4", "20"), Value("I4", "5"), Value("J4", "5"), Value("K4", "-2"), Value("L4", "-2"),
                    Value("M4", "-10")) { RowIndex = 4U },
                new Row(Value("A5", "7"), Value("B5", "42"), Text("D5", "question mark"), Text("E5", "tilde"),
                    Value("H5", "-10"), Value("I5", "-2"), Value("J5", "5"), Value("K5", "-2")) { RowIndex = 5U },
                new Row(Text("A6", "7"), Text("B6", "text")) { RowIndex = 6U },
                new Row(Text("B7", "blank key")) { RowIndex = 7U },
                new Row(Formula("A8", "\"\""), Text("B8", "empty text")) { RowIndex = 8U },
                new Row(Text("A9", "x*y")) { RowIndex = 9U },
                new Row(Text("A10", "error"), Value("B10", "#REF!", CellValues.Error)) { RowIndex = 10U },
                new Row(Formula("A11", "DATE(2024,2,1)"), Formula("B11", "DATE(2024,3,1)")) { RowIndex = 11U });
            if (longKey is not null)
                foreach (var row in data.Elements<Row>().Take(5))
                {
                    var value = Text($"F{row.RowIndex}", row.RowIndex!.Value == 1 ? longKey : new string('y', longKey.Length));
                    var following = row.Elements<Cell>().FirstOrDefault(cell => cell.CellReference!.Value![0] > 'F');
                    if (following is null)
                        row.Append(value);
                    else
                        row.InsertBefore(value, following);
                }

            source.Worksheet = new Worksheet(data, new TableParts(new TablePart { Id = source.GetIdOfPart(table) }));
            table.Table = new Table(new TableColumns(
                new TableColumn { Id = 1U, Name = "Key" },
                new TableColumn { Id = 2U, Name = "Result" }))
            {
                Id = 1U, Name = "ReadingTable", DisplayName = "ReadingTable", Reference = "A1:B11"
            };
            workbook.Workbook = new Workbook(new WorkbookProperties { Date1904 = true }, new Sheets(
                new Sheet { Id = workbook.GetIdOfPart(results), SheetId = 1U, Name = "Results" },
                new Sheet { Id = workbook.GetIdOfPart(source), SheetId = 2U, Name = "Source data" }),
                new DefinedNames(new DefinedName("'Source data'!$B$2:$B$11") { Name = "LookupValues" }));
        }
        stream.Position = 0;
        return stream;
    }

    private static Cell Value(string address, string value, CellValues? type = null) =>
        new() { CellReference = address, CellValue = new CellValue(value), DataType = type };

    private static Cell Text(string address, string value) => Value(address, value, CellValues.String);

    private static Cell Formula(string address, string formula) => new()
        { CellReference = address, CellFormula = new CellFormula(formula), CellValue = new CellValue("123") };
}
