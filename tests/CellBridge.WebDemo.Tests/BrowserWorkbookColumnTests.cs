using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookColumnTests
{
    private const string SheetName = "Data";

    [Fact]
    public void HeaderRenameUpdatesNativeDefinitionAndKeepsInlineProtection()
    {
        using var source = CreateWorkbook();
        using var saved = BrowserWorkbook.Author(source, new("renameTableHeader", SheetName, "A1", Name: "Unit price"));
        var sheet = Assert.Single(BrowserWorkbook.Read(saved));
        var header = Assert.Single(sheet.Cells, cell => cell.Address == "A1");
        Assert.Equal("Unit price", header.Value);
        Assert.True(header.ReadOnly);
        Assert.Equal("Sales", Assert.Single(sheet.Layout.Tables!).Name);

        saved.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(saved, [new(SheetName, "A1", "Inline")]));
        saved.Position = 0;
        using var native = SpreadsheetDocument.Open(saved, false);
        AssertValid(native);
        var worksheet = Assert.Single(native.WorkbookPart!.WorksheetParts);
        var table = Assert.Single(worksheet.TableDefinitionParts).Table!;
        Assert.Equal("Unit price", table.TableColumns!.Elements<TableColumn>().First().Name!.Value);
        Assert.Equal("Unit price", CellAt(worksheet, "A1").InlineString!.InnerText);
        Assert.Equal("A1:C3", table.Reference!.Value);
        Assert.Equal("A1:C3", table.AutoFilter!.Reference!.Value);
    }

    [Fact]
    public void AddsEditsAndReopensCalculatedColumnAlongsideTotals()
    {
        using var source = CreateWorkbook();
        using var calculated = BrowserWorkbook.Author(source,
            new("setTableColumnFormula", SheetName, "C2", Name: "=[@Price]*[@Quantity]"));
        var initial = Assert.Single(BrowserWorkbook.Read(calculated));
        Assert.False(initial.ReadOnly);
        Assert.Equal("10", Assert.Single(initial.Cells, cell => cell.Address == "C2").Value);
        Assert.Equal("21", Assert.Single(initial.Cells, cell => cell.Address == "C3").Value);
        Assert.True(Assert.Single(initial.Cells, cell => cell.Address == "C2").ReadOnly);

        calculated.Position = 0;
        using var added = BrowserWorkbook.Author(calculated, new("toggleTableTotals", SheetName, "C2"));
        var withTotal = Assert.Single(BrowserWorkbook.Read(added));
        Assert.Equal(4, Assert.Single(withTotal.Layout.TableInputs!).EndRow);
        var total = Assert.Single(withTotal.Cells, cell => cell.Address == "C4");
        Assert.Equal("31", total.Value);
        Assert.Equal("=SUM([Extension])", total.Formula);
        Assert.True(total.ReadOnly);

        added.Position = 0;
        using var updated = BrowserWorkbook.Author(added,
            new("setTableColumnFormula", SheetName, "C3", Name: "=[@Price]*[@Quantity]+1"));
        var view = Assert.Single(BrowserWorkbook.Read(updated));
        Assert.Equal("11", Assert.Single(view.Cells, cell => cell.Address == "C2").Value);
        Assert.Equal("33", Assert.Single(view.Cells, cell => cell.Address == "C4").Value);
        updated.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(updated, [new(SheetName, "C3", "50")]));
        updated.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(updated, [new(SheetName, "C4", "50")]));

        updated.Position = 0;
        using (var native = SpreadsheetDocument.Open(updated, false))
        {
            AssertValid(native);
            var worksheet = Assert.Single(native.WorkbookPart!.WorksheetParts);
            var table = Assert.Single(worksheet.TableDefinitionParts).Table!;
            Assert.Equal("A1:C4", table.Reference!.Value);
            Assert.Equal("A1:C3", table.AutoFilter!.Reference!.Value);
            Assert.Equal(1U, table.TotalsRowCount!.Value);
            var column = table.TableColumns!.Elements<TableColumn>().Last();
            const string calculation = "[[#This Row],[Price]]*[[#This Row],[Quantity]]+1";
            Assert.Equal(calculation, column.CalculatedColumnFormula!.Text);
            Assert.Equal(calculation, CellAt(worksheet, "C2").CellFormula!.Text);
            Assert.Equal(calculation, CellAt(worksheet, "C3").CellFormula!.Text);
            Assert.Equal(TotalsRowFunctionValues.Custom, column.TotalsRowFunction!.Value);
            Assert.Equal("SUM([Extension])", column.TotalsRowFormula!.Text);
            Assert.Equal(column.TotalsRowFormula!.Text, CellAt(worksheet, "C4").CellFormula!.Text);
        }

        updated.Position = 0;
        using var removed = BrowserWorkbook.Author(updated, new("toggleTableTotals", SheetName, "A1"));
        var withoutTotal = Assert.Single(BrowserWorkbook.Read(removed));
        Assert.Equal(3, Assert.Single(withoutTotal.Layout.TableInputs!).EndRow);
        Assert.DoesNotContain(withoutTotal.Cells, cell => cell.Address == "C4" && (cell.Value != "" || cell.Formula is not null));
        removed.Position = 0;
        using var reopened = SpreadsheetDocument.Open(removed, false);
        AssertValid(reopened);
        Assert.Equal("A1:C3", Assert.Single(Assert.Single(reopened.WorkbookPart!.WorksheetParts).TableDefinitionParts).Table!.Reference!.Value);
    }

    [Fact]
    public void HidesNativeSubtotalWithSumMetadata()
    {
        using var source = CreateWorkbook((worksheet, table) =>
        {
            table.Reference = "A1:C4";
            table.TotalsRowCount = 1U;
            table.TotalsRowShown = true;
            table.TableColumns!.Elements<TableColumn>().First().TotalsRowFunction = TotalsRowFunctionValues.Sum;
            table.TableColumns!.Elements<TableColumn>().Last().TotalsRowLabel = "Total";
            worksheet.Worksheet!.GetFirstChild<SheetData>()!.Append(
                new Row(new Cell(new CellFormula("SUBTOTAL(109,[Price])"), new CellValue("12")) { CellReference = "A4" },
                    TextCell("C4", "Total"))
                { RowIndex = 4 });
        });
        using var saved = BrowserWorkbook.Author(source, new("toggleTableTotals", SheetName, "A1"));
        using var reopened = SpreadsheetDocument.Open(saved, false);
        AssertValid(reopened);
        var worksheet = Assert.Single(reopened.WorkbookPart!.WorksheetParts);
        Assert.Null(CellAt(worksheet, "A4").CellFormula);
        Assert.Null(CellAt(worksheet, "C4").InlineString);
        Assert.Null(Assert.Single(worksheet.TableDefinitionParts).Table!.TotalsRowCount);
    }

    [Theory]
    [InlineData("renameTableHeader", "A1", "quantity")]
    [InlineData("renameTableHeader", "A2", "New price")]
    [InlineData("renameTableHeader", "A1:A2", "New price")]
    [InlineData("renameTableHeader", "A1", "_x0041_")]
    [InlineData("setTableColumnFormula", "A2", "=[@Quantity]*2")]
    [InlineData("setTableColumnFormula", "C2", "=[@Extension]*2")]
    [InlineData("setTableColumnFormula", "C2", "=[@Missing]*2")]
    [InlineData("setTableColumnFormula", "C2", "=A2*B2")]
    [InlineData("setTableColumnFormula", "C2", "=Other[@Price]*2")]
    public void RejectsConflictingTargetsAndUnsupportedFormulas(string kind, string range, string name)
    {
        using var source = CreateWorkbook();
        AssertRejected(source, new(kind, SheetName, range, Name: name));
    }

    [Fact]
    public void RejectsRenameWithStructuredDependenciesAndTotalsOverExistingData()
    {
        using var dependent = CreateWorkbook((sheet, _) =>
            AddFourthRow(sheet, new Cell(new CellFormula("SUM(Sales[Price])")) { CellReference = "D4" }));
        AssertRejected(dependent, new("renameTableHeader", SheetName, "A1", Name: "Net price"));

        using var occupied = CreateWorkbook((sheet, _) => AddFourthRow(sheet, NumberCell("B4", "8")));
        AssertRejected(occupied, new("toggleTableTotals", SheetName, "A1"));
    }

    [Theory]
    [InlineData("deleteTable", "A1")]
    [InlineData("resizeTable", "A1:C4")]
    [InlineData("renameTableHeader", "A1")]
    [InlineData("toggleTableTotals", "A1")]
    public void RejectsWorkbookEditsThatDependOnTheTableAlias(string kind, string range)
    {
        using var source = CreateWorkbook((sheet, table) =>
        {
            table.Name = "Sales.Internal";
            AddFourthRow(sheet, new Cell(new CellFormula("sales.internal[@Price]*2")) { CellReference = "D4" });
        });
        Assert.Contains("formulas or objects", Assert.Throws<InvalidDataException>(() =>
            BrowserWorkbook.Author(source, new(kind, SheetName, range, Name: "Net price"))).Message);
    }

    [Theory]
    [InlineData("[[#This Row],[Price]]*2", true)]
    [InlineData("SUM(Sales[Price])", false)]
    public void TotalsOnlyAllowSupportedStructuredFormulasInTheTargetDefinition(string formula, bool canToggle)
    {
        using var source = CreateWorkbook((_, table) =>
            table.TableColumns!.Elements<TableColumn>().Last().CalculatedColumnFormula = new(formula));

        Assert.Contains("change its structure", Assert.Throws<InvalidDataException>(() =>
            BrowserWorkbook.Author(source, new("deleteTable", SheetName, "A1"))).Message);
        source.Position = 0;
        Assert.Contains("formulas or objects", Assert.Throws<InvalidDataException>(() =>
            BrowserWorkbook.Author(source, new("renameTableHeader", SheetName, "A1", Name: "Net price"))).Message);
        source.Position = 0;
        var toggle = new BrowserWorkbookEdit("toggleTableTotals", SheetName, "A1");
        if (!canToggle)
        {
            Assert.Contains("formulas or objects", Assert.Throws<InvalidDataException>(() =>
                BrowserWorkbook.Author(source, toggle)).Message);
            return;
        }

        using var saved = BrowserWorkbook.Author(source, toggle);
        using var document = SpreadsheetDocument.Open(saved, false);
        var table = Assert.Single(Assert.Single(document.WorkbookPart!.WorksheetParts).TableDefinitionParts).Table!;
        Assert.Equal(1U, table.TotalsRowCount!.Value);
        Assert.Equal(formula, table.TableColumns!.Elements<TableColumn>().Last().CalculatedColumnFormula!.Text);
    }

    [Fact]
    public void RejectsFormulaChangeWithAnExistingRowOverride()
    {
        const string formula = "[[#This Row],[Price]]*[[#This Row],[Quantity]]";
        using var source = CreateWorkbook((sheet, table) =>
        {
            table.TableColumns!.Elements<TableColumn>().Last().CalculatedColumnFormula = new(formula);
            var rows = sheet.Worksheet!.GetFirstChild<SheetData>()!.Elements<Row>().ToArray();
            rows[1].Append(new Cell(new CellFormula(formula)) { CellReference = "C2" });
            rows[2].Append(NumberCell("C3", "50"));
        });
        AssertRejected(source, new("setTableColumnFormula", SheetName, "C2", Name: "=[@Price]*3"));
    }

    [Fact]
    public async Task StructureCommandRejectsStaleVersionAndKeepsPersistedWorkbook()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        const string subject = "table-column-owner";
        const string location = "/shared/TableColumns.xlsx";
        var actor = new CellBridgeActor(new(subject, subject, subject), CanCreate: true);
        using var source = CreateWorkbook();
        var created = await fixture.Service.CreateAsync(location, source.ToArray(), actor);
        Assert.NotNull(created);

        using var owner = await fixture.SignInAsync(subject);
        var path = $"/api/workbooks/{created.ResourceId:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var version = initial.GetProperty("version").GetString();
        using var accepted = await Post("Unit price");
        Assert.Equal(HttpStatusCode.OK, accepted.StatusCode);
        var firstBytes = await owner.GetByteArrayAsync(location + "?download=true");

        using var stale = await Post("Stale name");
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        Assert.Equal(firstBytes, await owner.GetByteArrayAsync(location + "?download=true"));
        using var persisted = new MemoryStream(firstBytes);
        var reopened = Assert.Single(BrowserWorkbook.Read(persisted));
        Assert.Equal("Unit price", Assert.Single(reopened.Cells, cell => cell.Address == "A1").Value);

        async Task<HttpResponseMessage> Post(string name)
        {
            using var request = new HttpRequestMessage(HttpMethod.Post, path)
            {
                Content = JsonContent.Create(new { version, edit = new { kind = "renameTableHeader", sheet = SheetName, range = "A1", name } })
            };
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, initial.GetProperty("csrfToken").GetString());
            return await owner.SendAsync(request);
        }
    }

    private static void AssertRejected(MemoryStream source, BrowserWorkbookEdit edit)
    {
        var before = source.ToArray();
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Author(source, edit));
        Assert.Equal(before, source.ToArray());
    }

    private static void AssertValid(SpreadsheetDocument document) =>
        Assert.Empty(new OpenXmlValidator().Validate(document).Select(error => error.Description));

    private static Cell CellAt(WorksheetPart sheet, string reference) =>
        Assert.Single(sheet.Worksheet!.Descendants<Cell>(), cell => cell.CellReference?.Value == reference);

    private static void AddFourthRow(WorksheetPart sheet, Cell cell) =>
        sheet.Worksheet!.GetFirstChild<SheetData>()!.Append(new Row(cell) { RowIndex = 4 });

    private static MemoryStream CreateWorkbook(Action<WorksheetPart, Table>? configure = null)
    {
        var output = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(output, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            var sheet = book.AddNewPart<WorksheetPart>();
            var part = sheet.AddNewPart<TableDefinitionPart>();
            part.Table = new Table
            {
                Id = 1U, Name = "Sales", DisplayName = "Sales", Reference = "A1:C3", TotalsRowShown = false,
                AutoFilter = new AutoFilter { Reference = "A1:C3" },
                TableColumns = new TableColumns(
                    new TableColumn { Id = 1U, Name = "Price" },
                    new TableColumn { Id = 2U, Name = "Quantity" },
                    new TableColumn { Id = 3U, Name = "Extension" }) { Count = 3U }
            };
            sheet.Worksheet = new Worksheet(new SheetData(
                    new Row(TextCell("A1", "Price"), TextCell("B1", "Quantity"), TextCell("C1", "Extension")) { RowIndex = 1U },
                    new Row(NumberCell("A2", "5"), NumberCell("B2", "2")) { RowIndex = 2U },
                    new Row(NumberCell("A3", "7"), NumberCell("B3", "3")) { RowIndex = 3U }),
                new TableParts(new TablePart { Id = sheet.GetIdOfPart(part) }) { Count = 1U });
            book.Workbook = new Workbook(new Sheets(new Sheet { Name = SheetName, SheetId = 1U, Id = book.GetIdOfPart(sheet) }));
            configure?.Invoke(sheet, part.Table);
        }
        output.Position = 0;
        return output;
    }

    private static Cell TextCell(string address, string text) =>
        new(new InlineString(new Text(text))) { CellReference = address, DataType = CellValues.InlineString };

    private static Cell NumberCell(string address, string number) => new(new CellValue(number)) { CellReference = address };
}
