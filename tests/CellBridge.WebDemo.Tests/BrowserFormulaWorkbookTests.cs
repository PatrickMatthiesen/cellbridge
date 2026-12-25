using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserFormulaWorkbookTests
{
    [Fact]
    public void RecalculatesDashboardAfterChangingNamedInputsAndInvalidatingCaches()
    {
        using var workbook = CreateWorkbook();
        var original = Read(workbook, "Dashboard");
        Verify(original, "B2", "2");
        Verify(original, "B3", "12");
        Verify(original, "B4", "15");
        Verify(original, "B5", "2");
        Verify(original, "B6", "45352");
        Verify(original, "B7", "1");
        Verify(original, "B14", "24");
        Verify(original, "B17", "13");
        Assert.False(original["B2"].ReadOnly);
        Assert.True(Read(workbook, "Data log")["D2"].ReadOnly);

        using var updated = BrowserWorkbook.Apply(workbook, [
            new("Dashboard", "A1", "Pier"), new("Dashboard", "A2", "15")]);
        var dashboard = Read(updated, "Dashboard");
        Verify(dashboard, "B2", "1");
        Verify(dashboard, "B3", "15");
        Verify(dashboard, "B4", "15");
        Verify(dashboard, "B5", "1");
        Verify(dashboard, "B7", "1");
        var log = Read(updated, "Data log");
        Verify(log, "D2", "Below");
        Verify(log, "D3", "Qualifies");
    }

    [Fact]
    public void DoesNotResolveHiddenOrUnsupportedReferencesAsIfErrorValues()
    {
        using var workbook = CreateWorkbook();
        var dashboard = Read(workbook, "Dashboard");
        foreach (var address in new[] { "B8", "B10", "B11", "B12", "B13", "B15", "B16" })
        {
            Assert.False(dashboard[address].Calculated);
            Assert.True(dashboard[address].ReadOnly);
            Assert.Empty(dashboard[address].Value);
        }
        Assert.False(dashboard["B9"].Calculated);
        Assert.Empty(dashboard["B9"].Value);
    }

    [Theory]
    [InlineData("=IF(TRUE,1,Hidden!A1)")]
    [InlineData("=IF(FALSE,Missing!A1,1)")]
    [InlineData("=IFERROR(Secret,0)")]
    [InlineData("=IF(FALSE,Shadowed,1)")]
    [InlineData("=SUM(OutsideGrid)")]
    [InlineData("=SUM(RelativeRange)")]
    [InlineData("=INDIRECT(\"A1\")")]
    [InlineData("=SUM(Observations[Unknown])")]
    [InlineData("=SUM(Observations[@Site])")]
    [InlineData("=SUM([@Site])")]
    [InlineData("=Observations[[#All],[Site]]")]
    [InlineData("=SUM(Observations[[#DATA],[#DATA],[Site]])")]
    [InlineData("=SUM(Observations[[#Headers],[#Totals],[Site]])")]
    [InlineData("=SUM(Observations[[Site]:[Missing]])")]
    [InlineData("=SUM(Observations[[Date]:[Site]])")]
    [InlineData("=SUM(Observations[[#Data],Site])")]
    [InlineData("=SUM(Observations[[#Data],[Site])")]
    [InlineData("=SUM(Observations[@])")]
    [InlineData("=SUM([1]!Observations[Site])")]
    [InlineData("=SUM('[other.xlsx]Data log'!Observations[Site])")]
    [InlineData("=IF(FALSE,Observations[[#This Row],[Site]],1)")]
    [InlineData("=SUM('Data log'!C2:DX10001)")]
    [InlineData("=SUM('Dashboard:Hidden'!A1)")]
    [InlineData("=IFERROR('[other.xlsx]Dashboard'!A1,0)")]
    [InlineData("=IF(TRUE,1,SUMIF(A1:A2,0,DX10000))")]
    [InlineData("=IF(FALSE,Readings,1)")]
    public void PreviewAndSaveRejectUnsafeOrUnsupportedReferences(string formula)
    {
        using var workbook = CreateWorkbook();
        BrowserChange[] changes = [new("Dashboard", "C1", formula, Formula: true)];
        var preview = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(workbook, changes));
        workbook.Position = 0;
        var save = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, changes));
        Assert.Equal(preview.Message, save.Message);
        Assert.Contains("Dashboard!C1", save.Message);
    }

    [Fact]
    public void IsolatedPreviewReportsRejectedFormulasOnlyOnTheirWorksheet()
    {
        using var workbook = CreateWorkbook();
        BrowserChange[] changes =
        [
            new("Dashboard", "H1", "=6", Formula: true),
            new("Dashboard", "H2", "=IFERROR('Data log'!H1,8)", Formula: true),
            new("Data log", "H1", "=SUM(A1", Formula: true),
            new("Data log", "H2", "=Dashboard!H1+1", Formula: true),
        ];

        var sheets = BrowserWorkbook.Preview(workbook, changes, isolateInvalidFormulas: true);
        var dashboard = Assert.Single(sheets, sheet => sheet.Name == "Dashboard");
        var log = Assert.Single(sheets, sheet => sheet.Name == "Data log");
        Assert.Null(dashboard.InvalidFormulas);
        Assert.NotNull(log.InvalidFormulas);
        Assert.Equal("H1", Assert.Single(log.InvalidFormulas));
        Verify(dashboard.Cells.ToDictionary(cell => cell.Address), "H2", "8");
        Verify(log.Cells.ToDictionary(cell => cell.Address), "H2", "7");
        var rejected = Assert.Single(log.Cells, cell => cell.Address == "H1");
        Assert.Equal("#VALUE!", rejected.Value);
        Assert.Equal("error", rejected.ResultType);
        Assert.Null(rejected.Formula);
    }

    [Fact]
    public void EditsWorkbookFormulasAndRecalculatesTheBatchInPreviewAndAfterSave()
    {
        using var workbook = CreateWorkbook();
        BrowserChange[] changes =
        [
            new("Dashboard", "A1", "Pier"),
            new("Dashboard", "B2", "=SUMIF(Observations[Site],SelectedSite,'Data log'!C2)", Formula: true),
            new("Dashboard", "C1", "=SUMIFS(Readings,Observations[Site],SelectedSite,Observations[Date],\">=\"&DATE(2024,2,2))", Formula: true),
            new("Dashboard", "C2", "=SUM('data log'!$C$2:$C$4)+Threshold+B2", Formula: true),
            new("Dashboard", "C3", "=CONCATENATE(TRIM(\"  Site:   \"),\" \",SelectedSite,\" \",DAY(DATE(2024,2,29)))", Formula: true),
            new("Dashboard", "C4", "=IFERROR(SUMIFS(Readings,'Data log'!A2:A3,SelectedSite),-1)", Formula: true),
            new("Dashboard", "C5", "=SUMIF(Readings,\">10\")", Formula: true),
            new("Dashboard", "C6", "=SUMIFS(Readings,Observations[Site],\"Missing\")", Formula: true),
            new("Dashboard", "C7", "=VLOOKUP(SelectedSite,'Data log'!A2:C4,3,FALSE)", Formula: true),
            new("Dashboard", "D1", "=TRUE", Formula: true),
            new("Dashboard", "D2", "=FALSE", Formula: true),
            new("Dashboard", "C8", "=SUMIFS(D1:D2,A1:A2,\"<>\")", Formula: true)
        ];
        var preview = BrowserWorkbook.Preview(workbook, changes)[0].Cells.ToDictionary(cell => cell.Address);
        workbook.Position = 0;
        using var edited = BrowserWorkbook.Apply(workbook, changes);
        var reopened = Read(edited, "Dashboard");
        foreach (var change in changes.Where(change => change.Formula))
        {
            var cell = reopened[change.Address];
            Assert.Equal(preview[change.Address], cell);
            Assert.Equal(change.Value, cell.Formula);
            Assert.False(cell.ReadOnly);
        }
        Verify(reopened, "B2", "30");
        Verify(reopened, "C1", "30");
        Verify(reopened, "C2", "76");
        Verify(reopened, "C3", "Site: Pier 29");
        Verify(reopened, "C4", "-1");
        Verify(reopened, "C5", "30");
        Verify(reopened, "C6", "0");
        Verify(reopened, "C7", "12");
        Verify(reopened, "C8", "1");
    }

    [Fact]
    public void StructuredReferencesUseTheSelectedRowsAndColumnsInPreviewAndAfterReopen()
    {
        using var workbook = CreateWorkbook();
        (string Address, string Formula, string Expected)[] formulas =
        [
            ("C1", "=SUM(observations[[#data],[Reading (dB)]])", "36"),
            ("C2", "=Observations[@Reading (dB)]", "12"),
            ("C3", "=Observations[@Reading (dB)]", "18"),
            ("C4", "=Observations[[#This Row],[Reading (dB)]]", "6"),
            ("C5", "=SUM(Observations[[#All],[Reading (dB)]])", "135"),
            ("C6", "=Observations[[#Headers],[Reading (dB)]]", "Reading (dB)"),
            ("C7", "=Observations[[#Totals],[Reading (dB)]]", "99"),
            ("C8", "=COUNT(Observations[ [Date]:[Reading (dB)] ])", "6"),
            ("C9", "=SUM(Observations[[#Data],[Date]:[Reading (dB)]])", "136046"),
            ("C10", "=SUM(Observations[[#Data],[#Totals],[Reading (dB)]])", "135"),
            ("C11", "=COUNT(Observations[#Headers])", "0"),
            ("C12", "=XLOOKUP(\"Cove\",Observations[Site],Observations[[#Data],[Reading (dB)]])", "6"),
            ("C13", "=SUM(Observations['#Net ']])", "6"),
            ("D2", "='Data log'!F3+SUM(Observations[@[Reading (dB)]:[Result]])", "30"),
            ("D3", "=\"[@Site]\"&Observations[@Site]&Observations[@Site]", "[@Site]PierPier")
        ];
        var changes = formulas.Select(item => new BrowserChange("Dashboard", item.Address, item.Formula, Formula: true)).ToArray();
        var preview = BrowserWorkbook.Preview(workbook, changes)[0].Cells.ToDictionary(cell => cell.Address);
        workbook.Position = 0;
        using var edited = BrowserWorkbook.Apply(workbook, changes);
        var reopened = Read(edited, "Dashboard");
        foreach (var (address, _, expected) in formulas)
        {
            Verify(reopened, address, expected);
            Assert.Equal(preview[address].Value, reopened[address].Value);
            Assert.Equal(preview[address].Formula, reopened[address].Formula);
        }

        using var package = SpreadsheetDocument.Open(edited, false);
        var saved = FindWorksheet(package, "Dashboard").Worksheet!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
        Assert.Equal("Observations[[#This Row],[Reading (dB)]]", saved["C2"].CellFormula!.Text);
        Assert.Equal("'Data log'!F3+SUM(Observations[[#This Row],[Reading (dB)]:[Result]])", saved["D2"].CellFormula!.Text);
        Assert.Equal("\"[@Site]\"&Observations[[#This Row],[Site]]&Observations[[#This Row],[Site]]", saved["D3"].CellFormula!.Text);
        Assert.StartsWith("_xlfn.XLOOKUP(", saved["C12"].CellFormula!.Text);
    }

    [Fact]
    public void ReopensLongCurrentRowFormulasAfterExpandingStoredSelectors()
    {
        using var workbook = CreateWorkbook();
        const string reference = "Observations[@Reading (dB)]";
        var formula = "=SUM(" + string.Join(',', Enumerable.Repeat(reference, 36)) + ")";
        BrowserChange[] changes = [new("Dashboard", "C2", formula, Formula: true)];
        var preview = BrowserWorkbook.Preview(workbook, changes)[0].Cells.Single(cell => cell.Address == "C2");
        Assert.True(preview.Calculated);
        Assert.Equal("432", preview.Value);

        workbook.Position = 0;
        using var edited = BrowserWorkbook.Apply(workbook, changes);
        var reopened = Read(edited, "Dashboard")["C2"];
        Assert.Equal(preview, reopened);
        Assert.False(reopened.ReadOnly);
        edited.Position = 0;
        using var replaced = BrowserWorkbook.Apply(edited, [new("Dashboard", "C2", "0")]);
        using var restored = BrowserWorkbook.Apply(replaced, [new("Dashboard", "C2", reopened.Formula!, Formula: true)]);
        Assert.Equal(reopened, Read(restored, "Dashboard")["C2"]);

        edited.Position = 0;
        using var package = SpreadsheetDocument.Open(edited, false);
        var stored = FindWorksheet(package, "Dashboard").Worksheet!.Descendants<Cell>()
            .Single(cell => cell.CellReference!.Value == "C2").CellFormula!.Text;
        Assert.True(stored.Length > 1_024);
        Assert.Contains("[#This Row]", stored);
    }

    [Fact]
    public void BindsImplicitSelectorsToEachContainingTableAndKeepsTableFormulasReadOnly()
    {
        using var workbook = CreateWorkbook();
        var log = Read(workbook, "Data log");
        Verify(log, "D2", "Qualifies");
        Verify(log, "D3", "Qualifies");
        Verify(log, "D4", "Below");
        Assert.True(log["D2"].ReadOnly);

        var dashboard = Read(workbook, "Dashboard");
        Verify(dashboard, "H2", "45324");
        Assert.False(dashboard["H5"].Calculated);
        Assert.True(dashboard["H5"].ReadOnly);
        Assert.Empty(dashboard["H5"].Value);
    }

    [Theory]
    [InlineData(1, "observations")]
    [InlineData(128, "Other")]
    public void RejectsDuplicateTableNamesAndExcessTableMetadata(int count, string firstName)
    {
        using var workbook = CreateWorkbook();
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            var hidden = FindWorksheet(document, "Hidden");
            for (var index = 0; index < count; index++)
            {
                var name = index == 0 ? firstName : "Other" + index;
                AddTable(hidden, (uint)index + 2, name, "A1:A2");
            }
        }
        workbook.Position = 0;
        BrowserChange[] changes = [new("Dashboard", "C1", "=COUNT(Observations[Site])", Formula: true)];
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(workbook, changes));
        workbook.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, changes));
    }

    [Fact]
    public void DoesNotResolveAnImplicitSelectorFromOverlappingTables()
    {
        using var workbook = CreateWorkbook();
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            AddTable(FindWorksheet(document, "Data log"), 2, "Overlaps", "D1:D3");
        }
        var log = Read(workbook, "Data log");
        Assert.False(log["D2"].Calculated);
        Assert.False(log["D3"].Calculated);
        Verify(log, "D4", "Below");
    }

    [Theory]
    [InlineData(true, "#Headers")]
    [InlineData(false, "#Totals")]
    public void RejectsSelectorsForRowsThatAreAbsent(bool removeHeaders, string section)
    {
        using var workbook = CreateWorkbook();
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            var table = FindWorksheet(document, "Data log").TableDefinitionParts.Single().Table!;
            if (removeHeaders)
                table.HeaderRowCount = 0;
            else
                table.TotalsRowCount = 0;
        }
        workbook.Position = 0;
        BrowserChange[] changes = [new("Dashboard", "C1", $"=SUM(Observations[{section}])", Formula: true)];
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(workbook, changes));
    }

    private static void AddTable(WorksheetPart sheet, uint id, string name, string reference)
    {
        var worksheet = sheet.Worksheet!;
        var parts = worksheet.GetFirstChild<TableParts>() ?? worksheet.AppendChild(new TableParts());
        var table = sheet.AddNewPart<TableDefinitionPart>();
        table.Table = new Table(new TableColumns(new TableColumn { Id = 1U, Name = "Site" }))
            { Id = id, Name = name, DisplayName = name, Reference = reference };
        parts.AppendChild(new TablePart { Id = sheet.GetIdOfPart(table) });
    }

    private static WorksheetPart FindWorksheet(SpreadsheetDocument document, string name)
    {
        var book = document.WorkbookPart!;
        var sheet = book.Workbook!.Descendants<Sheet>().Single(item => item.Name!.Value == name);
        return (WorksheetPart)book.GetPartById(sheet.Id!);
    }

    [Theory]
    [InlineData(false, "60", "1900", "2")]
    [InlineData(true, "60", "1904", "3")]
    public void UsesWorkbookDateSystem(bool date1904, string serial, string year, string month)
    {
        using var workbook = CreateWorkbook(date1904);
        var dashboard = Read(workbook, "Dashboard");
        Verify(dashboard, "E1", serial);
        Verify(dashboard, "E2", year);
        Verify(dashboard, "E3", month);
    }

    private static void Verify(Dictionary<string, BrowserCell> cells, string address, string expected)
    {
        Assert.True(cells[address].Calculated);
        Assert.Equal(expected, cells[address].Value);
    }

    private static Dictionary<string, BrowserCell> Read(Stream workbook, string name)
    {
        workbook.Position = 0;
        var cells = BrowserWorkbook.Read(workbook).Single(sheet => sheet.Name == name).Cells.ToDictionary(cell => cell.Address);
        workbook.Position = 0;
        return cells;
    }

    private static MemoryStream CreateWorkbook(bool date1904 = false)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            var dashboard = book.AddNewPart<WorksheetPart>();
            dashboard.Worksheet = new Worksheet(
                new Columns(new Column { Min = 5, Max = 5, Hidden = true }),
                new SheetData(
                    Row(1, Text("A1", "All"), Formula("E1", date1904 ? "DATE(1904,3,1)" : "DATE(1900,2,29)")),
                    Row(2, Number("A2", "10"), Formula("B2", "IF(SelectedSite=\"All\",COUNTIF(Observations[Result],\"Qualifies\"),COUNTIFS(Observations[Site],SelectedSite,Observations[Result],\"Qualifies\"))"), Formula("E2", "YEAR(E1)"), Formula("H2", "Observations[@Date]")),
                    Row(3, Formula("B3", "IFERROR(IF(SelectedSite=\"All\",AVERAGE(Observations[Reading (dB)]),AVERAGEIF(Observations[Site],SelectedSite,Observations[Reading (dB)])),0)"), Formula("E3", "MONTH(E1)")),
                    Row(4, Formula("B4", "AVERAGEIFS(Observations[Reading (dB)],Observations[Date],\">=\"&DATE(2024,2,1),Observations[Date],\"<\"&B6)")),
                    Row(5, Formula("B5", "COUNTIFS(Observations[Site],\"P*\",Observations[Result],\"Qualifies\")"), Formula("H5", "Observations[@Date]")),
                    Row(6, Formula("B6", "DATE(YEAR(A6),MONTH(A6)+1,1)"), Number("A6", "45323")),
                    Row(7, Formula("B7", "IFERROR(AVERAGEIF(Observations[Site],\"missing\"),1)")),
                    Row(8, Formula("B8", "IFERROR(Secret,0)")),
                    Row(9, Formula("B9", "IFERROR(Cyclic,0)")),
                    Row(10, Formula("B10", "IFERROR(Shadowed,0)")),
                    Row(11, Formula("B11", "IFERROR(AVERAGE(Observations[Unknown]),0)")),
                    Row(12, Formula("B12", "IFERROR(OutsideGrid,0)")),
                    Row(13, Formula("B13", "IFERROR(IndirectDefinition,0)")),
                    Row(14, Formula("B14", "'Data log'!C2*2")),
                    Row(15, Formula("B15", "IFERROR(Hidden!A1,0)")),
                    Row(16, Formula("B16", "IFERROR('[other.xlsx]Dashboard'!A1,0)")),
                    Row(17, Formula("B17", "Measured+1"))));

            var log = book.AddNewPart<WorksheetPart>();
            var table = log.AddNewPart<TableDefinitionPart>();
            const string rowFormula = "IF([@[Reading (dB)]]>=Threshold,\"Qualifies\",\"Below\")";
            log.Worksheet = new Worksheet(new SheetData(
                    Row(1, Text("A1", "Site"), Text("B1", "Date"), Text("C1", "Reading (dB)"), Text("D1", "Result"), Text("E1", "#Net ]")),
                    Row(2, Text("A2", "Pier"), Number("B2", "45324"), Number("C2", "12"), Formula("D2", rowFormula), Number("E2", "1")),
                    Row(3, Text("A3", "Pier"), Number("B3", "45332"), Number("C3", "18"), Formula("D3", rowFormula), Number("E3", "2"), Formula("F3", "Observations[@Reading (dB)]")),
                    Row(4, Text("A4", "Cove"), Number("B4", "45354"), Number("C4", "6"), Formula("D4", rowFormula), Number("E4", "3")),
                    Row(5, Text("A5", "Pier"), Number("B5", "45332"), Number("C5", "99"), Text("D5", "Qualifies"))),
                new TableParts(new TablePart { Id = log.GetIdOfPart(table) }));
            table.Table = new Table(new TableColumns(
                new TableColumn { Id = 1U, Name = "Site" },
                new TableColumn { Id = 2U, Name = "Date" },
                new TableColumn { Id = 3U, Name = "Reading (dB)" },
                new TableColumn { Id = 4U, Name = "Result" },
                new TableColumn { Id = 5U, Name = "#Net ]" }))
            {
                Id = 1U, Name = "Observations", DisplayName = "Observations", Reference = "A1:E5", TotalsRowCount = 1U
            };

            var hidden = book.AddNewPart<WorksheetPart>();
            hidden.Worksheet = new Worksheet(new SheetData(Row(1, Number("A1", "987"))));
            book.Workbook = new Workbook(new WorkbookProperties { Date1904 = date1904 },
                new Sheets(
                    new Sheet { Id = book.GetIdOfPart(dashboard), SheetId = 1U, Name = "Dashboard" },
                    new Sheet { Id = book.GetIdOfPart(log), SheetId = 2U, Name = "Data log" },
                    new Sheet { Id = book.GetIdOfPart(hidden), SheetId = 3U, Name = "Hidden", State = SheetStateValues.Hidden }),
                new DefinedNames(
                    new DefinedName("Dashboard!$A$1") { Name = "SelectedSite" },
                    new DefinedName("Dashboard!$A$2") { Name = "Threshold" },
                    new DefinedName("'Data log'!$C$2") { Name = "Measured" },
                    new DefinedName("'Data log'!$C$2:$C$4") { Name = "Readings" },
                    new DefinedName("'Data log'!$C$2:C4") { Name = "RelativeRange" },
                    new DefinedName("Hidden!$A$1") { Name = "Secret" },
                    new DefinedName("Dashboard!$B$9") { Name = "Cyclic" },
                    new DefinedName("Dashboard!$A$2") { Name = "Shadowed" },
                    new DefinedName("Dashboard!$A$2") { Name = "Shadowed", LocalSheetId = 0U, Hidden = true },
                    new DefinedName("Dashboard!$A$10001") { Name = "OutsideGrid" },
                    new DefinedName("OFFSET(Dashboard!$A$2,0,0)") { Name = "IndirectDefinition" }),
                new CalculationProperties { CalculationCompleted = false });
        }
        stream.Position = 0;
        return stream;
    }

    private static Row Row(uint index, params Cell[] cells) => new(cells.OrderBy(cell => cell.CellReference!.Value))
        { RowIndex = index };

    private static Cell Text(string address, string text) => new()
        { CellReference = address, CellValue = new CellValue(text), DataType = CellValues.String };

    private static Cell Number(string address, string value) => new()
        { CellReference = address, CellValue = new CellValue(value) };

    private static Cell Formula(string address, string formula) => new()
        { CellReference = address, CellFormula = new CellFormula(formula), CellValue = new CellValue("777") };
}
