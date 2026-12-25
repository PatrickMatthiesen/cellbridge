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
        var tableInfo = Assert.Single(sheet.Layout.Tables!);
        Assert.Equal("Sales", tableInfo.Name);
        Assert.Equal(["A1", "B1", "C1"], tableInfo.EditableHeaders!);
        Assert.Contains("\"editableHeaders\":[\"A1\",\"B1\",\"C1\"]",
            JsonSerializer.Serialize(BrowserWorkbookSheetResponse.Create(sheet), JsonSerializerOptions.Web));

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
    public void SavesTableEditsBesideValidationAndProjectsRenameCapability()
    {
        using var source = CreateWorkbook((sheet, _) => AddListValidation(sheet, "F3"));
        Assert.Equal(["A1", "B1", "C1"], Assert.Single(Assert.Single(BrowserWorkbook.Read(source)).Layout.Tables!).EditableHeaders!);
        source.Position = 0;
        using var renamed = BrowserWorkbook.Author(source, new("renameTableHeader", SheetName, "A1", Name: "Unit price"));
        using var resized = BrowserWorkbook.Author(renamed, new("resizeTable", SheetName, "A1:C4"));
        using var calculated = BrowserWorkbook.Author(resized, new("setTableColumnFormula", SheetName, "C2", Name: "=[@Quantity]*2"));
        using var total = BrowserWorkbook.Author(calculated, new("toggleTableTotals", SheetName, "C2"));
        using var removedTotal = BrowserWorkbook.Author(total, new("toggleTableTotals", SheetName, "C2"));
        var reopened = Assert.Single(BrowserWorkbook.Read(removedTotal));
        Assert.Equal(new BrowserReadOnlyRange(1, 1, 4, 3), Assert.Single(reopened.Layout.Tables!).Range);
        Assert.Equal("Unit price", Assert.Single(reopened.Cells, cell => cell.Address == "A1").Value);
        Assert.Equal("4", Assert.Single(reopened.Cells, cell => cell.Address == "C2").Value);
        total.Position = 0;
        Assert.Equal(5, Assert.Single(Assert.Single(BrowserWorkbook.Read(total)).Layout.Tables!).Range.EndRow);

        resized.Position = 0;
        using var converted = BrowserWorkbook.Author(resized, new("deleteTable", SheetName, "A1"));
        Assert.Null(Assert.Single(BrowserWorkbook.Read(converted)).Layout.Tables);

        source.Position = removedTotal.Position = converted.Position = 0;
        using var original = SpreadsheetDocument.Open(source, false);
        using var withTable = SpreadsheetDocument.Open(removedTotal, false);
        using var withoutTable = SpreadsheetDocument.Open(converted, false);
        foreach (var document in new[] { withTable, withoutTable })
        {
            AssertValid(document);
            Assert.Equal(ValidationXml(original), ValidationXml(document));
        }
    }

    [Theory]
    [InlineData("resizeTable", "A1:C2", "A3")]
    [InlineData("resizeTable", "A1:C4", "C4")]
    [InlineData("deleteTable", "A1", "B2")]
    [InlineData("renameTableHeader", "A1", "B2")]
    [InlineData("setTableColumnFormula", "C2", "A3")]
    [InlineData("toggleTableTotals", "A1", "B4")]
    public void RejectsOverlapWithExistingAndProposedTableFootprints(string kind, string selection, string validatedCell)
    {
        using var source = CreateWorkbook((sheet, _) => AddListValidation(sheet, validatedCell));
        var edit = new BrowserWorkbookEdit(kind, SheetName, selection,
            Name: kind == "setTableColumnFormula" ? "=[@Quantity]*2" : "Unit price");
        var error = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Author(source, edit));
        Assert.Contains("data validation", error.Message);
        source.Position = 0;
        using var styled = BrowserWorkbook.Author(source, new("styleTable", SheetName, "A1", Type: "TableStyleLight1"));
        Assert.Equal("TableStyleLight1", Assert.Single(Assert.Single(BrowserWorkbook.Read(styled)).Layout.Tables!).Style);
    }

    [Fact]
    public void OmitsHeaderRenameForDropdownSourceOnAnotherSheet()
    {
        using var source = CreateWorkbook((sheet, _) =>
        {
            var book = Assert.Single(sheet.GetParentParts().OfType<WorkbookPart>());
            var summary = AddDependencySheet(book, TextCell("A1", "Price"));
            book.Workbook!.DefinedNames = new DefinedNames(new DefinedName("Data!$A$1") { Name = "HeaderChoices" });
            book.Workbook.Sheets!.Elements<Sheet>().Last().State = SheetStateValues.Hidden;
            AddListValidation(summary, "A1", "HeaderChoices");
        });
        Assert.Null(Assert.Single(Assert.Single(BrowserWorkbook.Read(source)).Layout.Tables!).EditableHeaders);
        source.Position = 0;
        Assert.StartsWith("Choose cells outside", Assert.Throws<InvalidDataException>(() =>
            BrowserWorkbook.Author(source, new("renameTableHeader", SheetName, "A1", Name: "Unit price"))).Message);
    }

    [Theory]
    [InlineData("rich")]
    [InlineData("formula")]
    [InlineData("mismatch")]
    [InlineData("hyperlink")]
    public void ProjectsOnlyPlainUnambiguousHeaderCells(string restriction)
    {
        using var source = CreateWorkbook((sheet, _) =>
        {
            var book = Assert.Single(sheet.GetParentParts().OfType<WorkbookPart>());
            book.AddNewPart<SharedStringTablePart>().SharedStringTable =
                new SharedStringTable(new SharedStringItem(new Text("Quantity")));
            var shared = CellAt(sheet, "B1");
            shared.InlineString = null;
            shared.DataType = CellValues.SharedString;
            shared.CellValue = new CellValue("0");

            var header = CellAt(sheet, "A1");
            switch (restriction)
            {
                case "rich":
                    header.InlineString = new InlineString(new Run(new Text("Price")));
                    break;
                case "formula":
                    header.InlineString = null;
                    header.DataType = CellValues.String;
                    header.CellFormula = new CellFormula("\"Price\"");
                    header.CellValue = new CellValue("Price");
                    break;
                case "mismatch":
                    header.InlineString = new InlineString(new Text("Imported price"));
                    break;
                case "hyperlink":
                    sheet.Worksheet!.AddChild(new Hyperlinks(new Hyperlink { Reference = "A1", Location = "A2" }));
                    break;
            }
        });

        var projected = Assert.Single(BrowserWorkbook.Read(source));
        Assert.Equal(["B1", "C1"], Assert.Single(projected.Layout.Tables!).EditableHeaders!);
        Assert.All(projected.Cells.Where(cell => cell.Address is "A1" or "B1" or "C1"), cell => Assert.True(cell.ReadOnly));
        source.Position = 0;
        AssertRejected(source, new("renameTableHeader", SheetName, "A1", Name: "Net price"));
        source.Position = 0;
        using var renamed = BrowserWorkbook.Author(source, new("renameTableHeader", SheetName, "B1", Name: "Units"));
        Assert.Equal("Units", Assert.Single(Assert.Single(BrowserWorkbook.Read(renamed)).Cells, cell => cell.Address == "B1").Value);
    }

    [Theory]
    [InlineData("protected workbook")]
    [InlineData("protected sheet")]
    [InlineData("validation")]
    [InlineData("headerless")]
    [InlineData("duplicate names")]
    [InlineData("outside grid")]
    [InlineData("unsupported")]
    [InlineData("R1C1")]
    public void OmitsRenameCapabilityWhenTheTableCannotBeEdited(string restriction)
    {
        using var source = CreateWorkbook((sheet, table) =>
        {
            switch (restriction)
            {
                case "protected workbook":
                    Assert.Single(sheet.GetParentParts().OfType<WorkbookPart>()).Workbook!
                        .AddChild(new WorkbookProtection { LockStructure = true });
                    break;
                case "protected sheet":
                    sheet.Worksheet!.AddChild(new SheetProtection { Sheet = true });
                    break;
                case "validation":
                    sheet.Worksheet!.AddChild(new DataValidations(new DataValidation(new Formula1("\"5,7\""))
                    {
                        Type = DataValidationValues.List, SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2" }
                    }) { Count = 1U });
                    break;
                case "headerless":
                    table.HeaderRowCount = 0U;
                    table.AutoFilter = null;
                    break;
                case "duplicate names":
                    table.TableColumns!.Elements<TableColumn>().Last().Name = "price";
                    break;
                case "outside grid":
                    table.Reference = table.AutoFilter!.Reference = "A1:C10001";
                    break;
                case "unsupported":
                    table.Published = true;
                    break;
                case "R1C1":
                    Assert.Single(sheet.GetParentParts().OfType<WorkbookPart>()).Workbook!
                        .CalculationProperties = new CalculationProperties { ReferenceMode = ReferenceModeValues.R1C1 };
                    break;
            }
        });

        var projected = Assert.Single(BrowserWorkbook.Read(source));
        Assert.Null(Assert.Single(projected.Layout.Tables!).EditableHeaders);
        Assert.DoesNotContain("\"editableHeaders\"", JsonSerializer.Serialize(projected.Layout, JsonSerializerOptions.Web));
        source.Position = 0;
        AssertRejected(source, new("renameTableHeader", SheetName, "A1", Name: "Net price"));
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

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HidesNativeSubtotalWithSumMetadataWhenOutsideValidation(bool validateTotalsRow)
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
            if (validateTotalsRow)
                AddListValidation(worksheet, "B4");
        });
        var edit = new BrowserWorkbookEdit("toggleTableTotals", SheetName, "A1");
        if (validateTotalsRow)
        {
            Assert.Contains("data validation", Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Author(source, edit)).Message);
            return;
        }
        using var saved = BrowserWorkbook.Author(source, edit);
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
    public void RenamesHeadersReferencedByOrdinaryFormulasAndReopensTheWorkbook()
    {
        using var source = CreateWorkbook((sheet, _) =>
        {
            AddFourthRow(sheet,
                new Cell(new CellFormula("SUM(Sales[Price])"), new CellValue("12")) { CellReference = "D4" },
                new Cell(new CellFormula("CONCATENATE(\"Keep \"\"Sales[Price]\"\"\",SUM(Sales[Price],Sales[Quantity]),SalesTax)"))
                { CellReference = "E4" });
            var book = Assert.Single(sheet.GetParentParts().OfType<WorkbookPart>());
            book.Workbook!.AddChild(new DefinedNames(new DefinedName("1") { Name = "SalesTax" }));
            AddDependencySheet(book, new Cell(new CellFormula("SUM(sAlEs[[#Data],[pRiCe]:[Quantity]])"))
                { CellReference = "A1" });
        });
        var initial = Assert.Single(BrowserWorkbook.Read(source), sheet => sheet.Name == SheetName);
        Assert.Equal(["A1", "B1", "C1"], Assert.Single(initial.Layout.Tables!).EditableHeaders!);
        source.Position = 0;

        using var saved = BrowserWorkbook.Author(source, new("renameTableHeader", SheetName, "A1", Name: "Net price"));
        var sheets = BrowserWorkbook.Read(saved);
        var data = Assert.Single(sheets, sheet => sheet.Name == SheetName);
        var total = Assert.Single(data.Cells, cell => cell.Address == "D4");
        Assert.Equal("12", total.Value);
        Assert.Equal("=SUM(Sales[Net price])", total.Formula);
        Assert.Equal("17", Assert.Single(Assert.Single(sheets, sheet => sheet.Name == "Summary").Cells).Value);
        Assert.Equal(["A1", "B1", "C1"], Assert.Single(data.Layout.Tables!).EditableHeaders!);

        saved.Position = 0;
        using var native = SpreadsheetDocument.Open(saved, false);
        AssertValid(native);
        var book = native.WorkbookPart!;
        var worksheet = Assert.Single(book.WorksheetParts, part => part.TableDefinitionParts.Any());
        var table = Assert.Single(worksheet.TableDefinitionParts).Table!;
        Assert.Equal("Net price", table.TableColumns!.Elements<TableColumn>().First().Name!.Value);
        Assert.Equal("Net price", CellAt(worksheet, "A1").InlineString!.InnerText);
        Assert.Equal("SUM(Sales[Net price])", CellAt(worksheet, "D4").CellFormula!.Text);
        Assert.Null(CellAt(worksheet, "D4").CellValue);
        Assert.Equal("CONCATENATE(\"Keep \"\"Sales[Price]\"\"\",SUM(Sales[Net price],Sales[Quantity]),SalesTax)",
            CellAt(worksheet, "E4").CellFormula!.Text);
        var summary = Assert.Single(book.WorksheetParts, part => part != worksheet);
        Assert.Equal("SUM(sAlEs[[#Data],[Net price]:[Quantity]])", CellAt(summary, "A1").CellFormula!.Text);
        Assert.True(book.Workbook!.CalculationProperties!.FullCalculationOnLoad!.Value);
    }

    [Fact]
    public void EscapesNewLabelsAndPreservesSelectorsForOtherTables()
    {
        using var source = CreateWorkbook((sheet, _) =>
        {
            var book = Assert.Single(sheet.GetParentParts().OfType<WorkbookPart>());
            var summary = AddDependencySheet(book, new Cell(new CellFormula("SUM(Sales[Price],SalesArchive[Price])"))
                { CellReference = "A1" });
            AddArchiveTable(summary, "SalesArchive");
        });
        using var saved = BrowserWorkbook.Author(source, new("renameTableHeader", SheetName, "A1", Name: "Net [USD]"));
        var summary = Assert.Single(BrowserWorkbook.Read(saved), sheet => sheet.Name == "Summary");
        Assert.Equal("20", Assert.Single(summary.Cells, cell => cell.Address == "A1").Value);

        saved.Position = 0;
        using var native = SpreadsheetDocument.Open(saved, false);
        AssertValid(native);
        var worksheet = Assert.Single(native.WorkbookPart!.WorksheetParts, part => part.Worksheet!.Descendants<CellFormula>().Any());
        Assert.Equal("SUM(Sales[[Net '[USD']]],SalesArchive[Price])", CellAt(worksheet, "A1").CellFormula!.Text);
        Assert.Equal("Price", Assert.Single(worksheet.TableDefinitionParts).Table!.TableColumns!.GetFirstChild<TableColumn>()!.Name!.Value);
    }

    [Theory]
    [InlineData("SUM(Sales[Missing])")]
    [InlineData("SUM(Sales[[#Unknown],[Price]])")]
    [InlineData("SUM([1]!Sales[Price])")]
    [InlineData("SUM(INDIRECT (\"Sa\"&\"les[Price]\"))")]
    public void AtomicallyRejectsAnUnprovenReferenceAlongsideASupportedFormula(string unsupported)
    {
        using var source = CreateWorkbook((sheet, _) =>
            AddFourthRow(sheet,
                new Cell(new CellFormula("SUM(Sales[Price])")) { CellReference = "D4" },
                new Cell(new CellFormula(unsupported)) { CellReference = "E4" }));
        Assert.Null(Assert.Single(Assert.Single(BrowserWorkbook.Read(source)).Layout.Tables!).EditableHeaders);
        source.Position = 0;
        AssertRejected(source, new("renameTableHeader", SheetName, "A1", Name: "Net price"));
    }

    [Theory]
    [InlineData("shared")]
    [InlineData("array")]
    [InlineData("defined name")]
    [InlineData("protected sheet")]
    [InlineData("duplicate table alias")]
    public void RejectsReferencesInUnsupportedNativeStructures(string restriction)
    {
        using var source = CreateWorkbook((sheet, _) =>
        {
            var book = Assert.Single(sheet.GetParentParts().OfType<WorkbookPart>());
            const string text = "SUM(Sales[Price])";
            var formula = new CellFormula(text);
            switch (restriction)
            {
                case "shared":
                    formula.FormulaType = CellFormulaValues.Shared;
                    formula.SharedIndex = 0U;
                    formula.Reference = "D4:D4";
                    break;
                case "array":
                    formula.FormulaType = CellFormulaValues.Array;
                    formula.Reference = "D4:D4";
                    break;
                case "defined name":
                    book.Workbook!.AddChild(new DefinedNames(new DefinedName(text) { Name = "PriceTotal" }));
                    return;
                case "protected sheet":
                    var summary = AddDependencySheet(book, new Cell(formula) { CellReference = "A1" });
                    summary.Worksheet!.AddChild(new SheetProtection { Sheet = true });
                    return;
                case "duplicate table alias":
                    var other = AddDependencySheet(book, new Cell(formula) { CellReference = "A1" });
                    AddArchiveTable(other, "Sales");
                    return;
            }
            AddFourthRow(sheet, new Cell(formula) { CellReference = "D4" });
        });
        var data = Assert.Single(BrowserWorkbook.Read(source), sheet => sheet.Name == SheetName);
        Assert.Null(Assert.Single(data.Layout.Tables!).EditableHeaders);
        source.Position = 0;
        AssertRejected(source, new("renameTableHeader", SheetName, "A1", Name: "Net price"));
    }

    [Fact]
    public void RejectsTotalsOverExistingData()
    {
        using var occupied = CreateWorkbook((sheet, _) => AddFourthRow(sheet, NumberCell("B4", "8")));
        AssertRejected(occupied, new("toggleTableTotals", SheetName, "A1"));
    }

    [Fact]
    public void OmitsRenameCapabilityWhenAHiddenSheetUsesTheTableAlias()
    {
        using var source = CreateWorkbook((sheet, table) =>
        {
            table.Name = "Sales.Internal";
            var book = Assert.Single(sheet.GetParentParts().OfType<WorkbookPart>());
            var hidden = book.AddNewPart<WorksheetPart>();
            hidden.Worksheet = new Worksheet(new SheetData(new Row(
                new Cell(new CellFormula("SUM(sales.internal[Price])")) { CellReference = "A1" }) { RowIndex = 1U }));
            book.Workbook!.Sheets!.Append(new Sheet
            {
                Name = "Hidden", SheetId = 2U, Id = book.GetIdOfPart(hidden), State = SheetStateValues.Hidden
            });
        });
        Assert.Null(Assert.Single(Assert.Single(BrowserWorkbook.Read(source)).Layout.Tables!).EditableHeaders);
        source.Position = 0;
        AssertRejected(source, new("renameTableHeader", SheetName, "A1", Name: "Net price"));
    }

    [Fact]
    public void RejectsRenameWithStructuredReferencesInNativeTotalsMetadata()
    {
        using var source = CreateWorkbook((_, table) =>
        {
            table.Reference = "A1:C4";
            table.TotalsRowCount = 1U;
            table.TotalsRowShown = true;
            var column = table.TableColumns!.Elements<TableColumn>().Last();
            column.TotalsRowFunction = TotalsRowFunctionValues.Custom;
            column.TotalsRowFormula = new TotalsRowFormula("SUM([Price])");
        });
        Assert.Null(Assert.Single(Assert.Single(BrowserWorkbook.Read(source)).Layout.Tables!).EditableHeaders);
        source.Position = 0;
        AssertRejected(source, new("renameTableHeader", SheetName, "A1", Name: "Net price"));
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
        using var source = CreateWorkbook((sheet, _) =>
            AddFourthRow(sheet, new Cell(new CellFormula("SUM(Sales[Price])")) { CellReference = "D4" }));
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
        Assert.Equal("=SUM(Sales[Unit price])", Assert.Single(reopened.Cells, cell => cell.Address == "D4").Formula);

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

    private static void AddListValidation(WorksheetPart sheet, string range, string formula = "\"5,7\"") =>
        sheet.Worksheet!.AddChild(new DataValidations(new DataValidation(new Formula1(formula))
        {
            Type = DataValidationValues.List,
            AllowBlank = true,
            SequenceOfReferences = new ListValue<StringValue> { InnerText = range }
        }) { Count = 1U });

    private static string ValidationXml(SpreadsheetDocument document) =>
        Assert.Single(document.WorkbookPart!.WorksheetParts).Worksheet!.GetFirstChild<DataValidations>()!.OuterXml;

    private static Cell CellAt(WorksheetPart sheet, string reference) =>
        Assert.Single(sheet.Worksheet!.Descendants<Cell>(), cell => cell.CellReference?.Value == reference);

    private static void AddFourthRow(WorksheetPart sheet, params Cell[] cells) =>
        sheet.Worksheet!.GetFirstChild<SheetData>()!.Append(new Row(cells) { RowIndex = 4 });

    private static WorksheetPart AddDependencySheet(WorkbookPart book, Cell formula)
    {
        var sheet = book.AddNewPart<WorksheetPart>();
        sheet.Worksheet = new Worksheet(new SheetData(new Row(formula) { RowIndex = 1U }));
        book.Workbook!.Sheets!.Append(new Sheet { Name = "Summary", SheetId = 2U, Id = book.GetIdOfPart(sheet) });
        return sheet;
    }

    private static void AddArchiveTable(WorksheetPart sheet, string name)
    {
        const string range = "B1:B3";
        var data = sheet.Worksheet!.GetFirstChild<SheetData>()!;
        data.GetFirstChild<Row>()!.Append(TextCell("B1", "Price"));
        data.Append(new Row(NumberCell("B2", "3")) { RowIndex = 2 }, new Row(NumberCell("B3", "5")) { RowIndex = 3 });
        var part = sheet.AddNewPart<TableDefinitionPart>();
        part.Table = new Table(new TableColumns(new TableColumn { Id = 1U, Name = "Price" }) { Count = 1U })
        { Id = 2U, Name = name, DisplayName = name, Reference = range, TotalsRowShown = false };
        sheet.Worksheet.AddChild(new TableParts(new TablePart { Id = sheet.GetIdOfPart(part) }) { Count = 1U });
    }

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
