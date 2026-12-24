using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using Ap = DocumentFormat.OpenXml.ExtendedProperties;
using Vt = DocumentFormat.OpenXml.VariantTypes;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorksheetManagementTests
{
    [Fact]
    public void AddAppendsAnEditableWorksheetAndPreservesTabAndTitles()
    {
        using var source = CreateWorkbook(["Inputs", "Hidden"], (document, book, parts) =>
        {
            book.Workbook!.Sheets!.Elements<Sheet>().Last().State = SheetStateValues.Hidden;
            AddCell(parts[0], "A1", "3");
            AddProperties(document, "Inputs", "Hidden");
        });

        using var added = Edit(source, "addSheet", "Inputs", "Forecast");
        using var saved = BrowserWorkbook.Apply(added, [new("Forecast", "A1", "=Inputs!A1*2", Formula: true)]);
        var projected = BrowserWorkbook.Read(saved);
        Assert.Equal(["Inputs", "Forecast"], projected.Select(sheet => sheet.Name));
        Assert.Equal("6", Assert.Single(projected[1].Cells, cell => cell.Address == "A1").Value);

        using var reopened = Open(saved);
        AssertValid(reopened);
        var book = reopened.WorkbookPart!;
        Assert.Equal(["Inputs", "Hidden", "Forecast"], book.Workbook!.Sheets!.Elements<Sheet>().Select(sheet => sheet.Name!.Value));
        Assert.Equal([1U, 2U, 3U], book.Workbook.Sheets.Elements<Sheet>().Select(sheet => sheet.SheetId!.Value));
        Assert.Equal(0U, book.Workbook.BookViews!.GetFirstChild<WorkbookView>()!.ActiveTab!.Value);
        Assert.Equal(["Inputs", "Hidden", "Forecast"], Titles(reopened));
    }

    [Fact]
    public void RenameRewritesReferencesAndPreservesFormulaStrings()
    {
        const string oldName = "Owner's notes!";
        const string newName = "Finance's notes";
        const string oldReference = "'Owner''s notes!'!";
        const string newReference = "'Finance''s notes'!";
        using var source = CreateWorkbook([oldName, "Summary", "Hidden"], (document, book, parts) =>
        {
            book.Workbook!.Sheets!.Elements<Sheet>().Last().State = SheetStateValues.VeryHidden;
            AddCell(parts[0], "A1", "7");
            AddCell(parts[1], "A1", formula: $"IF(\"{oldReference}A1\"=\"{oldReference}A1\",{oldReference}$A$1,0)");
            AddCell(parts[1], "A2", formula: $"{oldReference}LocalValue");
            AddCell(parts[2], "A1", formula: $"SUM({oldReference}A1:A2)");
            book.Workbook.AddChild(new DefinedNames(
                new DefinedName($"{oldReference}$A$1") { Name = "Input" },
                new DefinedName($"{oldReference}$A$1") { Name = "LocalValue", LocalSheetId = 0U }));
            parts[1].Worksheet!.AddChild(new Hyperlinks(new Hyperlink { Reference = "B1", Location = $"{oldReference}$A$1" }));
            AddProperties(document, oldName, "Summary", "Hidden");
        });

        using var renamed = Edit(source, "renameSheet", oldName, newName);
        var projected = BrowserWorkbook.Read(renamed);
        Assert.Equal([newName, "Summary"], projected.Select(sheet => sheet.Name));
        Assert.Equal("7", Assert.Single(projected[1].Cells, cell => cell.Address == "A1").Value);
        Assert.Equal(newName, Assert.Single(projected[1].Layout.InternalLinks!).TargetSheet);

        using var reopened = Open(renamed);
        AssertValid(reopened);
        var book = reopened.WorkbookPart!;
        Assert.Equal(1U, book.Workbook!.Sheets!.GetFirstChild<Sheet>()!.SheetId!.Value);
        Assert.Equal($"IF(\"{oldReference}A1\"=\"{oldReference}A1\",{newReference}$A$1,0)", FormulaAt(book, 1, "A1"));
        Assert.Equal($"{newReference}LocalValue", FormulaAt(book, 1, "A2"));
        Assert.Equal($"SUM({newReference}A1:A2)", FormulaAt(book, 2, "A1"));
        Assert.All(book.Workbook.DefinedNames!.Elements<DefinedName>(), name => Assert.Equal($"{newReference}$A$1", name.Text));
        Assert.Equal([newName, "Summary", "Hidden"], Titles(reopened));
    }

    [Fact]
    public void DeleteRemovesThePartAndUpdatesNamesAndViews()
    {
        using var source = CreateWorkbook(["Inputs", "Discard", "Hidden", "Summary"], (document, book, parts) =>
        {
            book.Workbook!.Sheets!.Elements<Sheet>().ElementAt(2).State = SheetStateValues.Hidden;
            var view = book.Workbook.BookViews!.GetFirstChild<WorkbookView>()!;
            view.ActiveTab = 1U;
            view.FirstSheet = 3U;
            parts[1].Worksheet!.AddChild(new SheetViews(new SheetView { WorkbookViewId = 0U, TabSelected = true }));
            book.Workbook.AddChild(new DefinedNames(
                new DefinedName("Discard!$A$1") { Name = "Discarded", LocalSheetId = 1U },
                new DefinedName("Summary!$A$1") { Name = "Survives", LocalSheetId = 3U }));
            AddCell(parts[0], "A1", "3");
            AddCell(parts[1], "A1", "12");
            AddCell(parts[3], "A1", formula: "Inputs!A1+2");
            AddProperties(document, "Inputs", "Discard", "Hidden", "Summary");
            var properties = document.ExtendedFilePropertiesPart!.Properties!;
            var headings = properties.HeadingPairs!.GetFirstChild<Vt.VTVector>()!;
            headings.Append(new Vt.Variant(new Vt.VTLPSTR("Navngivne områder")), new Vt.Variant(new Vt.VTInt32("2")));
            headings.Size = 4U;
            var titles = properties.TitlesOfParts!.VTVector!;
            titles.Append(new Vt.VTLPSTR("Discard!Discarded"), new Vt.VTLPSTR("Summary!Survives"));
            titles.Size = 6U;
        });
        string removedRelationship;
        using (var original = Open(source))
            removedRelationship = original.WorkbookPart!.Workbook!.Sheets!.Elements<Sheet>().ElementAt(1).Id!.Value!;

        using var saved = Edit(source, "deleteSheet", "Discard");
        var projected = BrowserWorkbook.Read(saved);
        Assert.Equal(["Inputs", "Summary"], projected.Select(sheet => sheet.Name));
        Assert.Equal("5", Assert.Single(projected[1].Cells, cell => cell.Address == "A1").Value);
        using var reopened = Open(saved);
        AssertValid(reopened);
        var book = reopened.WorkbookPart!;
        Assert.False(book.TryGetPartById(removedRelationship, out _));
        Assert.Equal([1U, 3U, 4U], book.Workbook!.Sheets!.Elements<Sheet>().Select(sheet => sheet.SheetId!.Value));
        Assert.Equal(2U, Assert.Single(book.Workbook.DefinedNames!.Elements<DefinedName>()).LocalSheetId!.Value);
        var view = book.Workbook.BookViews!.GetFirstChild<WorkbookView>()!;
        Assert.Equal(2U, view.ActiveTab!.Value);
        Assert.Equal(2U, view.FirstSheet!.Value);
        Assert.True(WorksheetAt(book, 2).GetFirstChild<SheetViews>()!.GetFirstChild<SheetView>()!.TabSelected!.Value);
        Assert.Equal("Inputs!A1+2", FormulaAt(book, 2, "A1"));
        Assert.Equal(["Inputs", "Hidden", "Summary", "Summary!Survives"], Titles(reopened));
    }

    [Theory]
    [InlineData("Inputs", "right", 2, 0, 1)]
    [InlineData("Summary", "left", 1, 2, 0)]
    public void MoveCrossesTheAdjacentVisibleTabAndKeepsWorksheetIdentities(
        string target, string direction, int inputIndex, int hiddenIndex, int summaryIndex)
    {
        using var source = CreateWorkbook(["Inputs", "Hidden", "Summary", "Last"], (document, book, parts) =>
        {
            book.Workbook!.Sheets!.Elements<Sheet>().ElementAt(1).State = SheetStateValues.VeryHidden;
            var view = book.Workbook.BookViews!.GetFirstChild<WorkbookView>()!;
            view.ActiveTab = 2U;
            parts[2].Worksheet!.AddChild(new SheetViews(new SheetView { WorkbookViewId = 0U, TabSelected = true }));
            book.Workbook.AddChild(new DefinedNames(
                new DefinedName("Inputs!$A$1") { Name = "Input", LocalSheetId = 0U },
                new DefinedName("Hidden!$A$1") { Name = "HiddenValue", LocalSheetId = 1U },
                new DefinedName("Summary!$A$1") { Name = "Result", LocalSheetId = 2U }));
            AddCell(parts[0], "A1", "3");
            AddCell(parts[2], "A1", formula: "Inputs!A1+2");
            var external = parts[0].AddHyperlinkRelationship(new Uri("https://example.com"), isExternal: true);
            parts[0].Worksheet!.AddChild(new Hyperlinks(new Hyperlink { Reference = "B1", Id = external.Id }));
            AddProperties(document, "Inputs", "Hidden", "Summary", "Last");
        });
        Dictionary<string, (uint SheetId, string RelationshipId, Uri Path)> originals;
        (string Id, Uri Uri) originalLink;
        using (var original = Open(source))
        {
            var originalBook = original.WorkbookPart!;
            originals = originalBook.Workbook!.Sheets!.Elements<Sheet>().ToDictionary(sheet => sheet.Name!.Value!,
                sheet => (sheet.SheetId!.Value, sheet.Id!.Value!, originalBook.GetPartById(sheet.Id.Value!).Uri));
            var relationship = Assert.Single(((WorksheetPart)originalBook.GetPartById(originals["Inputs"].RelationshipId))
                .HyperlinkRelationships);
            originalLink = (relationship.Id, relationship.Uri);
        }

        using var moved = Edit(source, "moveSheet", target, type: direction);
        var projected = BrowserWorkbook.Read(moved);
        Assert.Equal(["Summary", "Inputs", "Last"], projected.Select(sheet => sheet.Name));
        Assert.Equal("5", Assert.Single(projected[0].Cells, cell => cell.Address == "A1").Value);

        using var reopened = Open(moved);
        AssertValid(reopened);
        var book = reopened.WorkbookPart!;
        var sheets = book.Workbook!.Sheets!.Elements<Sheet>().ToArray();
        Assert.Equal("Inputs", sheets[inputIndex].Name!.Value);
        Assert.Equal("Hidden", sheets[hiddenIndex].Name!.Value);
        Assert.Equal(SheetStateValues.VeryHidden, sheets[hiddenIndex].State!.Value);
        Assert.Equal("Summary", sheets[summaryIndex].Name!.Value);
        Assert.Equal("Last", sheets[3].Name!.Value);
        foreach (var sheet in sheets)
            Assert.Equal(originals[sheet.Name!.Value!],
                (sheet.SheetId!.Value, sheet.Id!.Value!, book.GetPartById(sheet.Id.Value!).Uri));
        Assert.Equal(sheets.Select(sheet => sheet.Name!.Value), Titles(reopened));
        Assert.Equal(new[] { (uint)inputIndex, (uint)hiddenIndex, (uint)summaryIndex },
            book.Workbook.DefinedNames!.Elements<DefinedName>().Select(name => name.LocalSheetId!.Value));
        var movedView = book.Workbook.BookViews!.GetFirstChild<WorkbookView>()!;
        Assert.Equal((uint)summaryIndex, movedView.ActiveTab!.Value);
        Assert.Equal((uint)inputIndex, movedView.FirstSheet!.Value);
        Assert.True(WorksheetAt(book, summaryIndex).Descendants<SheetView>().Single().TabSelected!.Value);
        Assert.Equal("Inputs!A1+2", FormulaAt(book, summaryIndex, "A1"));
        var inputPart = (WorksheetPart)book.GetPartById(sheets[inputIndex].Id!.Value!);
        var link = Assert.Single(inputPart.HyperlinkRelationships);
        Assert.Equal(originalLink.Id, link.Id);
        Assert.Equal(originalLink.Uri, link.Uri);
        Assert.Equal(link.Id, inputPart.Worksheet!.Descendants<Hyperlink>().Single().Id!.Value);
    }

    [Fact]
    public void MovePreservesTheImplicitActiveWorksheetWhenTheFirstTabMoves()
    {
        using var source = CreateWorkbook(["Inputs", "Summary"], (_, book, _) => book.Workbook!.BookViews!.Remove());
        using var moved = Edit(source, "moveSheet", "Inputs", type: "right");
        using var reopened = Open(moved);
        AssertValid(reopened);
        var view = Assert.Single(reopened.WorkbookPart!.Workbook!.BookViews!.Elements<WorkbookView>());
        Assert.Equal(1U, view.ActiveTab!.Value);
        Assert.Equal(1U, view.FirstSheet!.Value);
    }

    [Fact]
    public void DuplicateInsertsAnIndependentWorksheetAndPreservesTabAndNameScopes()
    {
        using var source = CreateWorkbook(["Inputs", "Hidden", "Summary"], (document, book, parts) =>
        {
            book.Workbook!.Sheets!.Elements<Sheet>().ElementAt(1).State = SheetStateValues.Hidden;
            var view = book.Workbook.BookViews!.GetFirstChild<WorkbookView>()!;
            view.ActiveTab = 2U;
            view.FirstSheet = 2U;
            parts[2].Worksheet!.AddChild(new SheetViews(new SheetView { WorkbookViewId = 0U, TabSelected = true }));
            parts[0].Worksheet!.AddChild(new SheetViews(new SheetView
                { WorkbookViewId = 0U, TabSelected = true, ShowGridLines = false }));
            parts[0].Worksheet!.AddChild(new MergeCells(new MergeCell { Reference = "B2:C2" }) { Count = 1U });
            book.Workbook.AddChild(new DefinedNames(
                new DefinedName("Summary!$A$1") { Name = "LocalInput", LocalSheetId = 2U }));
            book.AddNewPart<SharedStringTablePart>().SharedStringTable =
                new SharedStringTable(new SharedStringItem(new Text("Label"))) { Count = 1U, UniqueCount = 1U };
            AddCell(parts[0], "A1", "3");
            AddCell(parts[0], "A2", formula: "A1+Inputs!A1");
            AddCell(parts[0], "A3", "0");
            parts[0].Worksheet!.Descendants<Cell>().Last().DataType = CellValues.SharedString;
            AddCell(parts[2], "A1", formula: "Inputs!A2");
            AddProperties(document, "Inputs", "Hidden", "Summary");
        });

        using var duplicated = Edit(source, "duplicateSheet", "Inputs", "Scenario");
        using var reopened = Open(duplicated);
        AssertValid(reopened);
        var book = reopened.WorkbookPart!;
        var sheets = book.Workbook!.Sheets!.Elements<Sheet>().ToArray();
        Assert.Equal(["Inputs", "Scenario", "Hidden", "Summary"], sheets.Select(sheet => sheet.Name!.Value));
        Assert.Equal([1U, 4U, 2U, 3U], sheets.Select(sheet => sheet.SheetId!.Value));
        Assert.Equal(4, sheets.Select(sheet => sheet.Id!.Value).Distinct().Count());
        Assert.Equal(4, book.WorksheetParts.Select(part => part.Uri).Distinct().Count());
        Assert.Equal(SheetStateValues.Hidden, sheets[2].State!.Value);
        Assert.Equal(["Inputs", "Scenario", "Hidden", "Summary"], Titles(reopened));
        var view = book.Workbook.BookViews!.GetFirstChild<WorkbookView>()!;
        Assert.Equal(3U, view.ActiveTab!.Value);
        Assert.Equal(3U, view.FirstSheet!.Value);
        Assert.Equal(3U, Assert.Single(book.Workbook.DefinedNames!.Elements<DefinedName>()).LocalSheetId!.Value);
        Assert.True(WorksheetAt(book, 0).Descendants<SheetView>().Single().TabSelected!.Value);
        var copy = WorksheetAt(book, 1);
        Assert.Null(copy.Descendants<SheetView>().Single().TabSelected);
        Assert.False(copy.Descendants<SheetView>().Single().ShowGridLines!.Value);
        Assert.Equal("B2:C2", Assert.Single(copy.Descendants<MergeCell>()).Reference!.Value);
        Assert.Equal("A1+Inputs!A1", FormulaAt(book, 1, "A2"));
        Assert.Equal("Inputs!A2", FormulaAt(book, 3, "A1"));
        Assert.Equal(2U, book.SharedStringTablePart!.SharedStringTable!.Count!.Value);
        Assert.Equal(1U, book.SharedStringTablePart.SharedStringTable.UniqueCount!.Value);

        duplicated.Position = 0;
        using var saved = BrowserWorkbook.Apply(duplicated, [new("Scenario", "A1", "9")]);
        var projected = BrowserWorkbook.Read(saved);
        Assert.Equal(["Inputs", "Scenario", "Summary"], projected.Select(sheet => sheet.Name));
        Assert.Equal("3", Assert.Single(projected[0].Cells, cell => cell.Address == "A1").Value);
        Assert.Equal("12", Assert.Single(projected[1].Cells, cell => cell.Address == "A2").Value);
        Assert.Equal("Label", Assert.Single(projected[1].Cells, cell => cell.Address == "A3").Value);
        Assert.Equal("6", Assert.Single(projected[2].Cells, cell => cell.Address == "A1").Value);
    }

    [Theory]
    [InlineData("Inputs", "left", "no visible worksheet")]
    [InlineData("Summary", "right", "no visible worksheet")]
    [InlineData("Inputs", null, "Choose left or right")]
    [InlineData("Inputs", "up", "Choose left or right")]
    [InlineData("Hidden", "right", "Choose a visible worksheet")]
    public void RejectsInvalidMoves(string target, string? direction, string message)
    {
        using var source = CreateWorkbook(["Inputs", "Hidden", "Summary"], (_, book, _) =>
            book.Workbook!.Sheets!.Elements<Sheet>().ElementAt(1).State = SheetStateValues.Hidden);
        Assert.Contains(message, AssertRejected(source, "moveSheet", target, type: direction).Message);
    }

    [Theory]
    [InlineData("moveSheet", "SUM(Keep:Last!A1)")]
    [InlineData("duplicateSheet", "SUM('Keep:Last'!A1)")]
    [InlineData("duplicateSheet", "SUM(Keep : Last!A1)")]
    public void RejectsTabEditsThatCouldChangeAThreeDimensionalReference(string operation, string formula)
    {
        using var source = CreateWorkbook(["Keep", "Inputs", "Last"], (_, _, parts) =>
            AddCell(parts[2], "A1", formula: formula));
        Assert.Contains("complex worksheet references",
            AssertRejected(source, operation, "Inputs", name: "Copy", type: "right").Message);
    }

    [Fact]
    public void RejectsDuplicatingWorksheetsWithLinksOrLocalNames()
    {
        using var linked = CreateWorkbook(["Inputs", "Summary"], (_, _, parts) =>
        {
            var link = parts[0].AddHyperlinkRelationship(new Uri("https://example.com"), isExternal: true);
            parts[0].Worksheet!.AddChild(new Hyperlinks(new Hyperlink { Reference = "A1", Id = link.Id }));
        });
        Assert.Contains("linked parts", AssertRejected(linked, "duplicateSheet", "Inputs", "Copy").Message);

        using var named = CreateWorkbook(["Inputs", "Summary"], (_, book, _) =>
            book.Workbook!.AddChild(new DefinedNames(
                new DefinedName("Inputs!$A$1") { Name = "LocalInput", LocalSheetId = 0U })));
        Assert.Contains("local defined names", AssertRejected(named, "duplicateSheet", "Inputs", "Copy").Message);
    }

    [Theory]
    [InlineData("deleteSheet", "Discard!A1")]
    [InlineData("deleteSheet", "SUM(Keep:Last!A1)")]
    [InlineData("deleteSheet", "SUM(Keep : Last!A1)")]
    [InlineData("renameSheet", "SUM(Keep:Last!A1)")]
    [InlineData("renameSheet", "INDIRECT(\"Discard!A1\")")]
    [InlineData("renameSheet", "HYPERLINK(\"#Discard!A1\",\"Jump\")")]
    [InlineData("renameSheet", "[1]Discard!A1")]
    public void RejectsReferencedDeletionOrUnsafeFormulaWithoutMutatingSource(string operation, string formula)
    {
        using var source = CreateWorkbook(["Keep", "Discard", "Last"], (_, _, parts) =>
            AddCell(parts[0], "A1", formula: formula));
        AssertRejected(source, operation, "Discard", operation == "renameSheet" ? "New" : null);
    }

    [Fact]
    public void RejectsDeletionReferencedByAnInternalLinkOrWorkbookName()
    {
        using var linked = CreateWorkbook(["Keep", "Discard"], (_, _, parts) =>
            parts[0].Worksheet!.AddChild(new Hyperlinks(new Hyperlink { Reference = "A1", Location = "Discard!A1" })));
        AssertRejected(linked, "deleteSheet", "Discard");

        using var named = CreateWorkbook(["Keep", "Discard"], (_, book, _) =>
            book.Workbook!.AddChild(new DefinedNames(new DefinedName("Discard!$A$1") { Name = "Used" })));
        AssertRejected(named, "deleteSheet", "Discard");
    }

    [Fact]
    public void AllowsCaseOnlyRenameAndRewritesAnUnquotedReference()
    {
        using var source = CreateWorkbook(["Inputs", "Notes"], (_, _, parts) =>
            AddCell(parts[1], "A1", formula: "INPUTS!A1"));

        using var renamed = Edit(source, "renameSheet", "Inputs", "inputs");
        using var reopened = Open(renamed);
        AssertValid(reopened);
        var book = reopened.WorkbookPart!;
        Assert.Equal("inputs", book.Workbook!.Sheets!.GetFirstChild<Sheet>()!.Name!.Value);
        Assert.Equal("'inputs'!A1", FormulaAt(book, 1, "A1"));
    }

    [Fact]
    public void RenamingAWorksheetUpdatesSharedFormulaAnchorsWithoutExpandingTheirGroups()
    {
        using var source = CreateWorkbook(["Inputs", "Summary"], (_, _, parts) =>
        {
            AddCell(parts[0], "A1", "12");
            AddCell(parts[0], "A2", "42");
            var anchor = new CellFormula("Inputs!A1*2")
                { FormulaType = CellFormulaValues.Shared, SharedIndex = 0U, Reference = "C2:C3" };
            var member = new CellFormula { FormulaType = CellFormulaValues.Shared, SharedIndex = 0U };
            parts[1].Worksheet!.GetFirstChild<SheetData>()!.Append(
                new Row(new Cell(anchor) { CellReference = "C2" }) { RowIndex = 2U },
                new Row(new Cell(member) { CellReference = "C3" }) { RowIndex = 3U });
        });
        AssertRejected(source, "deleteSheet", "Inputs");
        using var renamed = Edit(source, "renameSheet", "Inputs", "Game stats");
        using var reopened = Open(renamed);
        AssertValid(reopened);
        var formulas = WorksheetAt(reopened.WorkbookPart!, 1).Descendants<CellFormula>().ToArray();
        Assert.Equal("'Game stats'!A1*2", formulas[0].Text);
        Assert.Equal("C2:C3", formulas[0].Reference!.Value);
        Assert.Equal("", formulas[1].Text);
        Assert.All(formulas, formula => Assert.Equal(0U, formula.SharedIndex!.Value));
    }

    [Theory]
    [InlineData("")]
    [InlineData("Other / data")]
    [InlineData("hIdDeN")]
    [InlineData("History")]
    [InlineData("'Start")]
    [InlineData("12345678901234567890123456789012")]
    public void RejectsInvalidAndHiddenDuplicateNames(string name)
    {
        using var source = CreateWorkbook(["Inputs", "Hidden"], (_, book, _) =>
            book.Workbook!.Sheets!.Elements<Sheet>().Last().State = SheetStateValues.Hidden);
        AssertRejected(source, "addSheet", "Inputs", name);
        AssertRejected(source, "renameSheet", "Inputs", name);
        AssertRejected(source, "duplicateSheet", "Inputs", name);
        AssertRejected(source, "renameSheet", "Hidden", "Other");
        AssertRejected(source, "deleteSheet", "Inputs");
    }

    [Fact]
    public void RejectsProtectedAndOversizedSheetLists()
    {
        using var protectedBook = CreateWorkbook(["Inputs", "Notes"], (_, book, _) =>
            book.Workbook!.AddChild(new WorkbookProtection { LockStructure = true }));
        AssertRejected(protectedBook, "addSheet", "Inputs", "New");
        AssertRejected(protectedBook, "renameSheet", "Inputs", "New");
        AssertRejected(protectedBook, "deleteSheet", "Inputs");
        AssertRejected(protectedBook, "moveSheet", "Inputs", type: "right");
        AssertRejected(protectedBook, "duplicateSheet", "Inputs", "New");

        using var protectedSheet = CreateWorkbook(["Inputs", "Notes"], (_, _, parts) =>
            parts[0].Worksheet!.AddChild(new SheetProtection { Sheet = true }));
        AssertRejected(protectedSheet, "renameSheet", "Inputs", "New");
        AssertRejected(protectedSheet, "deleteSheet", "Inputs");
        AssertRejected(protectedSheet, "moveSheet", "Inputs", type: "right");
        AssertRejected(protectedSheet, "duplicateSheet", "Inputs", "New");

        using var full = CreateWorkbook(Enumerable.Range(1, 128).Select(index => $"Sheet{index}").ToArray());
        AssertRejected(full, "addSheet", "Sheet1", "Extra");
        AssertRejected(full, "duplicateSheet", "Sheet1", "Extra");
    }

    private static InvalidDataException AssertRejected(MemoryStream source, string kind, string target,
        string? name = null, string? type = null)
    {
        var before = source.ToArray();
        var error = Assert.Throws<InvalidDataException>(() => Edit(source, kind, target, name, type));
        Assert.Equal(before, source.ToArray());
        return error;
    }

    private static MemoryStream Edit(Stream input, string kind, string target, string? name = null, string? type = null)
    {
        input.Position = 0;
        return BrowserWorkbook.Author(input, new BrowserWorkbookEdit(kind, target, "A1", Name: name, Type: type));
    }

    private static SpreadsheetDocument Open(Stream stream)
    {
        stream.Position = 0;
        return SpreadsheetDocument.Open(stream, isEditable: false);
    }

    private static void AssertValid(SpreadsheetDocument document) =>
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document).Select(error => error.Description));

    private static Worksheet WorksheetAt(WorkbookPart book, int index) =>
        ((WorksheetPart)book.GetPartById(book.Workbook!.Sheets!.Elements<Sheet>().ElementAt(index).Id!.Value!)).Worksheet!;

    private static string FormulaAt(WorkbookPart book, int index, string address) =>
        WorksheetAt(book, index).Descendants<Cell>().Single(cell => cell.CellReference?.Value == address).CellFormula!.Text;

    private static IEnumerable<string> Titles(SpreadsheetDocument document) =>
        document.ExtendedFilePropertiesPart!.Properties!.TitlesOfParts!.VTVector!.Elements<Vt.VTLPSTR>().Select(title => title.Text);

    private static void AddProperties(SpreadsheetDocument document, params string[] names)
    {
        var headings = new Vt.VTVector(new Vt.Variant(new Vt.VTLPSTR("Regneark")),
            new Vt.Variant(new Vt.VTInt32(names.Length.ToString(System.Globalization.CultureInfo.InvariantCulture))))
            { BaseType = Vt.VectorBaseValues.Variant, Size = 2U };
        var titles = new Vt.VTVector(names.Select(name => new Vt.VTLPSTR(name)))
            { BaseType = Vt.VectorBaseValues.Lpstr, Size = (uint)names.Length };
        document.AddExtendedFilePropertiesPart().Properties = new Ap.Properties(new Ap.HeadingPairs(headings),
            new Ap.TitlesOfParts(titles));
    }

    private static void AddCell(WorksheetPart part, string address, string? value = null, string? formula = null)
    {
        var cell = new Cell { CellReference = address };
        if (value is not null)
            cell.CellValue = new CellValue(value);
        if (formula is not null)
            cell.CellFormula = new CellFormula(formula);
        part.Worksheet!.GetFirstChild<SheetData>()!.Append(new Row(cell) { RowIndex = uint.Parse(address[1..]) });
    }

    private static MemoryStream CreateWorkbook(string[] names,
        Action<SpreadsheetDocument, WorkbookPart, WorksheetPart[]>? setup = null)
    {
        var source = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(source, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            var sheets = new Sheets();
            book.Workbook = new Workbook(new BookViews(new WorkbookView { ActiveTab = 0U, FirstSheet = 0U }), sheets);
            var parts = new WorksheetPart[names.Length];
            for (var index = 0; index < names.Length; index++)
            {
                var part = book.AddNewPart<WorksheetPart>();
                part.Worksheet = new Worksheet(new SheetData());
                sheets.Append(new Sheet { Name = names[index], SheetId = (uint)index + 1U, Id = book.GetIdOfPart(part) });
                parts[index] = part;
            }
            setup?.Invoke(document, book, parts);
        }
        source.Position = 0;
        return source;
    }
}
