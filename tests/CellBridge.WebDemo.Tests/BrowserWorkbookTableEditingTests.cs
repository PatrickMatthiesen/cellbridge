using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookTableEditingTests
{
    private const string TableName = "AdvancedSales";
    private const string SupportedFormula = "[[#This Row],[Amount]]*2";

    [Theory]
    [InlineData("QuarterSales")]
    [InlineData("advancedsales")]
    public void RenameReopensWithTheSameTableAndUpdatedWorksheetReferences(string newName)
    {
        using var source = CreateWorkbook((_, summary, _) =>
        {
            FindCell(summary, "A1").CellFormula = new CellFormula("SUM(AdVaNcEdSaLeS[Amount])");
            FindCell(summary, "A1").CellValue = new CellValue("12");
            FindCell(summary, "A2").CellFormula = new CellFormula(
                "CONCATENATE(\"Keep \"\"AdvancedSales[Amount]\"\"\",SUM(AdvancedSales[Amount],AdvancedSalesArchive[Amount]),AdvancedSalesTax)");
            FindCell(summary, "A3").CellFormula = new CellFormula("\"AdvancedSales[Amount]\"");
        });

        using var saved = BrowserWorkbook.Author(source, new("renameTable", "Data", "C4", Name: newName));
        var sheets = BrowserWorkbook.Read(saved);
        var data = Assert.Single(sheets, sheet => sheet.Name == "Data");
        Assert.Equal(newName, Assert.Single(data.Layout.Tables!).Name);
        var summary = Assert.Single(sheets, sheet => sheet.Name == "Summary");
        Assert.Equal("12", Assert.Single(summary.Cells, cell => cell.Address == "A1").Value);

        source.Position = saved.Position = 0;
        using var original = SpreadsheetDocument.Open(source, false);
        using var reopened = SpreadsheetDocument.Open(saved, false);
        AssertValid(reopened);
        var originalSheet = GetSheet(original, "Data");
        var nativeSheet = GetSheet(reopened, "Data");
        var originalPart = Assert.Single(originalSheet.TableDefinitionParts);
        var nativePart = Assert.Single(nativeSheet.TableDefinitionParts);
        Assert.Equal(originalPart.Uri, nativePart.Uri);
        Assert.Equal(originalSheet.GetIdOfPart(originalPart), nativeSheet.GetIdOfPart(nativePart));
        Assert.Equal(originalPart.Table!.Id!.Value, nativePart.Table!.Id!.Value);
        Assert.Equal(originalPart.Table.Reference!.Value, nativePart.Table.Reference!.Value);
        Assert.Equal(originalPart.Table.AutoFilter!.OuterXml, nativePart.Table.AutoFilter!.OuterXml);
        Assert.Equal(originalPart.Table.TableColumns!.OuterXml, nativePart.Table.TableColumns!.OuterXml);
        Assert.Equal(originalPart.Table.TableStyleInfo!.OuterXml, nativePart.Table.TableStyleInfo!.OuterXml);
        Assert.Equal(newName, nativePart.Table.Name!.Value);
        Assert.Equal(newName, nativePart.Table.DisplayName!.Value);
        var nativeSummary = GetSheet(reopened, "Summary");
        Assert.Equal($"SUM({newName}[Amount])", FindCell(nativeSummary, "A1").CellFormula!.Text);
        Assert.Equal("12", FindCell(nativeSummary, "A1").CellValue!.Text);
        Assert.Equal("CONCATENATE(\"Keep \"\"AdvancedSales[Amount]\"\"\",SUM(" + newName +
            "[Amount],AdvancedSalesArchive[Amount]),AdvancedSalesTax)", FindCell(nativeSummary, "A2").CellFormula!.Text);
        Assert.Equal("\"AdvancedSales[Amount]\"", FindCell(nativeSummary, "A3").CellFormula!.Text);
    }

    [Theory]
    [InlineData("C4", "A1")]
    [InlineData("C4", "R1C1")]
    [InlineData("C4", "Advanced Sales")]
    [InlineData("C4", "advancedsalesarchive")]
    [InlineData("C4", "advancedsalestax")]
    [InlineData("C4", "")]
    [InlineData("B2:C4", "QuarterSales")]
    public void RenameRejectsInvalidConflictingAndAmbiguousTargets(string range, string name)
    {
        using var source = CreateWorkbook();
        AssertRejected(source, new("renameTable", "Data", range, Name: name));
    }

    [Theory]
    [InlineData("SUM(AdvancedSales)")]
    [InlineData("SUM(AdvancedSales[Missing])")]
    [InlineData("SUM([1]!AdvancedSales[Amount])")]
    [InlineData("SUM(INDIRECT (\"Advanced\"&\"Sales[Amount]\"))")]
    public void RenameRejectsUnsupportedFormulaDependencies(string formula)
    {
        using var source = CreateWorkbook((_, summary, _) =>
        {
            FindCell(summary, "A1").CellFormula = new CellFormula("SUM(AdvancedSales[Amount])");
            FindCell(summary, "A2").CellFormula = new CellFormula(formula);
        });
        AssertRejected(source, new("renameTable", "Data", "B2", Name: "QuarterSales"));
    }

    [Theory]
    [InlineData("shared")]
    [InlineData("defined name")]
    [InlineData("protected sheet")]
    public void RenameRejectsDependenciesInUnsupportedNativeStructures(string restriction)
    {
        using var source = CreateWorkbook((_, summary, _) =>
        {
            const string text = "SUM(AdvancedSales[Amount])";
            if (restriction == "defined name")
            {
                var workbook = Assert.Single(summary.GetParentParts().OfType<WorkbookPart>()).Workbook!;
                workbook.DefinedNames!.Append(new DefinedName(text) { Name = "GrandTotal" });
                return;
            }
            var formula = new CellFormula(text);
            if (restriction == "shared")
            {
                formula.FormulaType = CellFormulaValues.Shared;
                formula.SharedIndex = 0U;
                formula.Reference = "A1:A1";
            }
            else
                summary.Worksheet!.AddChild(new SheetProtection { Sheet = true });
            FindCell(summary, "A1").CellFormula = formula;
        });
        AssertRejected(source, new("renameTable", "Data", "B2", Name: "QuarterSales"));
    }

    [Fact]
    public void BandingOnlyKeepsTheOriginalStyleAndOtherOptions()
    {
        using var source = CreateWorkbook();
        using var unbanded = BrowserWorkbook.Author(source, new("styleTable", "Data", "B3", BandedRows: false));
        using var switchedStyle = BrowserWorkbook.Author(unbanded, new("styleTable", "Data", "B3", Type: "TableStyleLight1"));
        using var rebanded = BrowserWorkbook.Author(switchedStyle, new("styleTable", "Data", "B3", BandedRows: true));

        CheckStyle(unbanded, "TableStyleMedium9", banded: false);
        CheckStyle(switchedStyle, "TableStyleLight1", banded: false);
        CheckStyle(rebanded, "TableStyleLight1", banded: true);

        static void CheckStyle(MemoryStream stream, string name, bool banded)
        {
            stream.Position = 0;
            var data = Assert.Single(BrowserWorkbook.Read(stream), sheet => sheet.Name == "Data");
            var layout = Assert.Single(data.Layout.Tables!);
            Assert.Equal(name, layout.Style);
            Assert.Equal(banded, layout.ShowRowStripes);
            stream.Position = 0;
            using var native = SpreadsheetDocument.Open(stream, false);
            AssertValid(native);
            var style = Assert.Single(GetSheet(native, "Data").TableDefinitionParts).Table!.TableStyleInfo!;
            Assert.Equal(name, style.Name!.Value);
            Assert.Equal(banded, style.ShowRowStripes!.Value);
            Assert.True(style.ShowFirstColumn!.Value);
            Assert.True(style.ShowColumnStripes!.Value);
        }
    }

    [Fact]
    public void ClearReopensAsEditableValuesAndKeepsFormatsTotalsAndDependents()
    {
        using var source = CreateWorkbook((data, summary, table) =>
        {
            AddCalculatedColumn(data, table, "10.0", "14");
            table.TotalsRowShown = true;
            table.TotalsRowCount = 1U;
            table.Reference = "B2:C5";
            var column = table.TableColumns!.Elements<TableColumn>().Last();
            column.TotalsRowFunction = TotalsRowFunctionValues.Custom;
            column.TotalsRowFormula = new TotalsRowFormula("SUM([Extension])");
            data.Worksheet!.GetFirstChild<SheetData>()!.Append(new Row(
                new Cell(new CellFormula("SUM([Extension])"), new CellValue("24")) { CellReference = "C5" }) { RowIndex = 5U });
            FindCell(summary, "A1").CellFormula = new CellFormula("SUM(AdvancedSales[Extension])");
        });
        var initial = Assert.Single(BrowserWorkbook.Read(source), sheet => sheet.Name == "Data");
        Assert.Equal([3], Assert.Single(initial.Layout.Tables!).CalculatedColumns!);
        Assert.True(Assert.Single(initial.Cells, cell => cell.Address == "C3").ReadOnly);

        source.Position = 0;
        using var saved = BrowserWorkbook.Author(source, new("clearTableColumnFormula", "Data", "C2"));
        var sheets = BrowserWorkbook.Read(saved);
        var projected = Assert.Single(sheets, sheet => sheet.Name == "Data");
        Assert.Null(Assert.Single(projected.Layout.Tables!).CalculatedColumns);
        var first = Assert.Single(projected.Cells, cell => cell.Address == "C3");
        Assert.False(first.ReadOnly);
        Assert.Null(first.Formula);
        Assert.Equal("24", Assert.Single(Assert.Single(sheets, sheet => sheet.Name == "Summary").Cells,
            cell => cell.Address == "A1").Value);

        saved.Position = 0;
        using var reopened = SpreadsheetDocument.Open(saved, false);
        AssertValid(reopened);
        var sheet = GetSheet(reopened, "Data");
        var table = Assert.Single(sheet.TableDefinitionParts).Table!;
        var column = table.TableColumns!.Elements<TableColumn>().Last();
        Assert.Null(column.CalculatedColumnFormula);
        Assert.Equal("SUM([Extension])", column.TotalsRowFormula!.Text);
        Assert.Equal("SUM([Extension])", FindCell(sheet, "C5").CellFormula!.Text);
        Assert.Equal("B2:C5", table.Reference!.Value);
        Assert.Equal("B2:C4", table.AutoFilter!.Reference!.Value);
        Assert.Equal("10.0", FindCell(sheet, "C3").CellValue!.Text);
        Assert.Equal("14", FindCell(sheet, "C4").CellValue!.Text);
        Assert.All(new[] { "C3", "C4" }, address =>
        {
            var cell = FindCell(sheet, address);
            Assert.Null(cell.CellFormula);
            Assert.Equal(1U, cell.StyleIndex!.Value);
        });
    }

    [Fact]
    public void ClearComputesFreshValuesForABrowserCreatedColumnWithoutCaches()
    {
        using var source = CreateWorkbook();
        using var calculated = BrowserWorkbook.Author(source,
            new("setTableColumnFormula", "Data", "C3", Name: "=[@Amount]*2"));
        using var saved = BrowserWorkbook.Author(calculated, new("clearTableColumnFormula", "Data", "C4"));
        using var reopened = SpreadsheetDocument.Open(saved, false);
        AssertValid(reopened);
        var sheet = GetSheet(reopened, "Data");
        Assert.Equal("10", FindCell(sheet, "C3").CellValue!.Text);
        Assert.Equal("14", FindCell(sheet, "C4").CellValue!.Text);
        Assert.DoesNotContain(sheet.Worksheet!.Descendants<CellFormula>(), formula => formula.Parent is Cell cell &&
            cell.CellReference?.Value is ("C3" or "C4"));
        Assert.Null(Assert.Single(sheet.TableDefinitionParts).Table!.TableColumns!.Elements<TableColumn>().Last().CalculatedColumnFormula);
    }

    [Theory]
    [InlineData("stale")]
    [InlineData("different formula")]
    [InlineData("missing formula")]
    [InlineData("unsupported formula")]
    [InlineData("error result")]
    public void ClearRejectsUnprovenResultsAndKeepsTheOriginal(string restriction)
    {
        using var source = CreateWorkbook((data, _, table) =>
        {
            var formula = restriction switch
            {
                "unsupported formula" => "B3*2",
                "error result" => "[[#This Row],[Amount]]/0",
                _ => SupportedFormula
            };
            AddCalculatedColumn(data, table, "10", restriction == "stale" ? "99" : "14", formula);
            if (restriction == "different formula")
                FindCell(data, "C4").CellFormula!.Text = formula + "+1";
            if (restriction == "missing formula")
                FindCell(data, "C4").CellFormula = null;
        });
        AssertRejected(source, new("clearTableColumnFormula", "Data", "C3"));
    }

    private static MemoryStream CreateWorkbook(Action<WorksheetPart, WorksheetPart, Table>? configure = null)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            book.Workbook = new Workbook(new Sheets(), new DefinedNames(new DefinedName("1") { Name = "AdvancedSalesTax" }));
            var styles = book.AddNewPart<WorkbookStylesPart>().Stylesheet = BrowserWorkbook.CreateDefaultStylesheet();
            var formats = styles.CellFormats!;
            formats.Append(new CellFormat { FormatId = 0U, NumberFormatId = 2U, ApplyNumberFormat = true });
            formats.Count = 2U;

            var data = AddSheet(book, "Data", 1U,
                new Row(TextCell("B2", "Amount"), TextCell("C2", "Extension")) { RowIndex = 2U },
                new Row(ValueCell("B3", "5"), new Cell { CellReference = "C3", StyleIndex = 1U }) { RowIndex = 3U },
                new Row(ValueCell("B4", "7"), new Cell { CellReference = "C4", StyleIndex = 1U }) { RowIndex = 4U });
            var table = AddTable(data, 1U, TableName, "B2:C4", "Amount", "Extension");
            table.TableStyleInfo = new TableStyleInfo
            {
                Name = "TableStyleMedium9", ShowFirstColumn = true, ShowRowStripes = true, ShowColumnStripes = true
            };
            var summary = AddSheet(book, "Summary", 2U,
                new Row(new Cell { CellReference = "A1" }) { RowIndex = 1U },
                new Row(new Cell { CellReference = "A2" }, TextCell("E2", "Amount")) { RowIndex = 2U },
                new Row(new Cell { CellReference = "A3" }, ValueCell("E3", "2")) { RowIndex = 3U });
            AddTable(summary, 2U, "AdvancedSalesArchive", "E2:E3", "Amount");
            configure?.Invoke(data, summary, table);
        }
        stream.Position = 0;
        return stream;
    }

    private static WorksheetPart AddSheet(WorkbookPart book, string name, uint id, params Row[] rows)
    {
        var sheet = book.AddNewPart<WorksheetPart>();
        sheet.Worksheet = new Worksheet(new SheetData(rows));
        book.Workbook!.Sheets!.Append(new Sheet { Name = name, SheetId = id, Id = book.GetIdOfPart(sheet) });
        return sheet;
    }

    private static Table AddTable(WorksheetPart sheet, uint id, string name, string range, params string[] headers)
    {
        var part = sheet.AddNewPart<TableDefinitionPart>();
        part.Table = new Table
        {
            Id = id, Name = name, DisplayName = name, Reference = range, TotalsRowShown = false,
            AutoFilter = new AutoFilter { Reference = range },
            TableColumns = new TableColumns(headers.Select((header, index) => new TableColumn
            {
                Id = (uint)index + 1, Name = header
            })) { Count = (uint)headers.Length }
        };
        sheet.Worksheet!.AddChild(new TableParts(new TablePart { Id = sheet.GetIdOfPart(part) }) { Count = 1U });
        return part.Table;
    }

    private static void AddCalculatedColumn(WorksheetPart sheet, Table table, string first, string second,
        string formula = SupportedFormula)
    {
        table.TableColumns!.Elements<TableColumn>().Last().CalculatedColumnFormula = new CalculatedColumnFormula(formula);
        var firstCell = FindCell(sheet, "C3");
        firstCell.CellFormula = new CellFormula(formula);
        firstCell.CellValue = new CellValue(first);
        var secondCell = FindCell(sheet, "C4");
        secondCell.CellFormula = new CellFormula(formula);
        secondCell.CellValue = new CellValue(second);
    }

    private static Cell TextCell(string address, string text) =>
        new(new InlineString(new Text(text))) { CellReference = address, DataType = CellValues.InlineString };

    private static Cell ValueCell(string address, string text) => new(new CellValue(text)) { CellReference = address };

    private static Cell FindCell(WorksheetPart sheet, string address) =>
        sheet.Worksheet!.Descendants<Cell>().Single(cell => cell.CellReference?.Value == address);

    private static WorksheetPart GetSheet(SpreadsheetDocument document, string name)
    {
        var book = document.WorkbookPart!;
        var sheet = Assert.Single(book.Workbook!.Sheets!.Elements<Sheet>(), entry => entry.Name!.Value == name);
        return (WorksheetPart)book.GetPartById(sheet.Id!);
    }

    private static void AssertRejected(MemoryStream source, BrowserWorkbookEdit edit)
    {
        var before = source.ToArray();
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Author(source, edit));
        Assert.Equal(before, source.ToArray());
    }

    private static void AssertValid(SpreadsheetDocument document) =>
        Assert.Empty(new OpenXmlValidator().Validate(document).Select(error => error.Description));
}
