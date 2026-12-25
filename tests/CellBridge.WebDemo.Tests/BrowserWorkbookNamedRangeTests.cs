using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookNamedRangeTests
{
    private const string DataSheet = "Field log's!";

    [Fact]
    public void DefinesNativeAbsoluteRangeAndCalculatesItAfterReopening()
    {
        using var source = CreateWorkbook();
        Assert.All(Read(source), sheet => Assert.Null(sheet.Layout.NamedRanges));

        using var named = Edit(source, "defineName", "Quarter.Total", "b2:c2");
        var sheets = Read(named);
        Assert.Null(sheets.Single(sheet => sheet.Name == "Summary").Layout.NamedRanges);
        Assert.Equal(new KeyValuePair<string, string>("Quarter.Total", "B2:C2"),
            Assert.Single(sheets.Single(sheet => sheet.Name == DataSheet).Layout.NamedRanges!));

        named.Position = 0;
        using var saved = BrowserWorkbook.Apply(named, [new("Summary", "A1", "=SUM(qUaRtEr.ToTaL)", Formula: true)]);
        var total = Assert.Single(Read(saved).Single(sheet => sheet.Name == "Summary").Cells, cell => cell.Address == "A1");
        Assert.True(total.Calculated);
        Assert.Equal("8", total.Value);
        AssertRejected(saved, "removeName", "quarter.total", "B2:C2");

        using var document = Open(saved);
        var workbook = document.WorkbookPart!.Workbook!;
        var name = Assert.Single(workbook.DefinedNames!.Elements<DefinedName>());
        Assert.Equal("Quarter.Total", name.Name!.Value);
        Assert.Equal("'Field log''s!'!$B$2:$C$2", name.Text);
        Assert.Null(name.LocalSheetId);
        Assert.True(workbook.CalculationProperties!.FullCalculationOnLoad!.Value);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document));
    }

    [Fact]
    public void RemovesOnlyTheMatchingUnusedGlobalName()
    {
        using var source = CreateWorkbook((book, summary, _) =>
        {
            book.Workbook!.AddChild(new DefinedNames(
                new DefinedName("'Field log''s!'!$B$2") { Name = "KeepGlobal", Comment = "Keep this metadata" },
                new DefinedName("Summary!$A$2") { Name = "KeepLocal", LocalSheetId = 0U, Hidden = true }));
            summary.Worksheet!.GetFirstChild<SheetData>()!.Append(new Row(new Cell
            {
                CellReference = "A1", CellFormula = new CellFormula("IF(\"Summary\"=\"Summary\",SUM(Summary!A2,KeepGlobal),0)")
            }) { RowIndex = 1U });
        });
        using var named = Edit(source, "defineName", "Summary", "B2");
        AssertRejected(named, "removeName", "Summary", "C2");
        AssertRejected(named, "removeName", "Summary", "B2", "Summary");
        AssertRejected(named, "removeName", "KeepLocal", "A2", "Summary");

        using var removed = Edit(named, "removeName", "sUMMARY", "B2");
        var navigation = Read(removed).Single(sheet => sheet.Name == DataSheet).Layout.NamedRanges!;
        Assert.Equal(new KeyValuePair<string, string>("KeepGlobal", "B2"), Assert.Single(navigation));
        using var before = Open(source);
        using var after = Open(removed);
        Assert.Equal(before.WorkbookPart!.Workbook!.DefinedNames!.OuterXml, after.WorkbookPart!.Workbook!.DefinedNames!.OuterXml);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(after));
    }

    [Fact]
    public void EditsAnUnusedWorkbookNameAndPreservesNativeMetadata()
    {
        using var source = CreateWorkbook((book, _, _) => book.Workbook!.AddChild(new DefinedNames(
            new DefinedName("'Field log''s!'!$B$2") { Name = "OriginalTotal", Comment = "Budget inputs" })));
        AssertRejected(source, "editName", "RevisedTotal", "B2:C2", previousName: "OriginalTotal", previousRange: "C2");

        using var edited = Edit(source, "editName", "RevisedTotal", "B2:C2",
            previousName: "originaltotal", previousRange: "b2");
        var navigation = Read(edited).Single(sheet => sheet.Name == DataSheet).Layout.NamedRanges!;
        Assert.Equal(new KeyValuePair<string, string>("RevisedTotal", "B2:C2"), Assert.Single(navigation));

        using var document = Open(edited);
        var workbook = document.WorkbookPart!.Workbook!;
        var definition = Assert.Single(workbook.DefinedNames!.Elements<DefinedName>());
        Assert.Equal("RevisedTotal", definition.Name!.Value);
        Assert.Equal("Budget inputs", definition.Comment!.Value);
        Assert.Null(definition.LocalSheetId);
        Assert.Equal("'Field log''s!'!$B$2:$C$2", definition.Text);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document));
    }

    [Fact]
    public void RenamingAUsedNameUpdatesItsOrdinaryFormulasWithoutChangingTheirValues()
    {
        using var source = CreateWorkbook((book, summary, _) =>
        {
            book.Workbook!.AddChild(new DefinedNames(new DefinedName("'Field log''s!'!$B$2:$C$2") { Name = "OriginalTotal" }));
            summary.Worksheet!.GetFirstChild<SheetData>()!.Append(new Row(
                new Cell
                {
                    CellReference = "A1", CellFormula = new CellFormula("IF(\"OriginalTotal\"=\"OriginalTotal\",SUM(originaltotal),0)"),
                    CellValue = new CellValue("8")
                },
                new Cell
                {
                    CellReference = "B1", CellFormula = new CellFormula("A1*2"), CellValue = new CellValue("16")
                }) { RowIndex = 1U });
        });

        using var renamed = Edit(source, "editName", "RevisedTotal", "B2:C2",
            previousName: "OriginalTotal", previousRange: "B2:C2");
        var summary = Read(renamed).Single(sheet => sheet.Name == "Summary");
        Assert.Equal("8", summary.Cells.Single(cell => cell.Address == "A1").Value);
        Assert.Equal("16", summary.Cells.Single(cell => cell.Address == "B1").Value);
        using var document = Open(renamed);
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name?.Value == "Summary");
        var part = (WorksheetPart)workbook.GetPartById(sheet.Id!.Value!);
        var cells = part.Worksheet!.Descendants<Cell>().ToArray();
        Assert.Equal("IF(\"OriginalTotal\"=\"OriginalTotal\",SUM(RevisedTotal),0)", cells[0].CellFormula!.Text);
        Assert.Equal("8", cells[0].CellValue!.Text);
        Assert.Equal("A1*2", cells[1].CellFormula!.Text);
        Assert.Equal("16", cells[1].CellValue!.Text);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document));
    }

    [Fact]
    public void CreatesRenamesAndRemovesWorksheetNamesWithoutChangingOtherWorksheetLookups()
    {
        using var source = CreateWorkbook((book, summary, _) =>
        {
            book.Workbook!.AddChild(new DefinedNames(new DefinedName("Summary!$A$2") { Name = "LocalAmount", LocalSheetId = 0U }));
            summary.Worksheet!.GetFirstChild<SheetData>()!.Append(
                new Row(new Cell { CellReference = "A1", CellFormula = new CellFormula("SUM(LocalAmount)") }) { RowIndex = 1U },
                new Row(new Cell { CellReference = "A2", CellValue = new CellValue("11") }) { RowIndex = 2U });
        });
        using var named = Edit(source, "defineName", "localamount", "B2", scope: "sheet");
        var result = Read(named);
        Assert.All(result, sheet => Assert.Null(sheet.Layout.NamedRanges));
        Assert.Equal(new KeyValuePair<string, string>("LocalAmount", "A2"),
            Assert.Single(result.Single(sheet => sheet.Name == "Summary").Layout.LocalNamedRanges!));
        Assert.Equal(new KeyValuePair<string, string>("localamount", "B2"),
            Assert.Single(result.Single(sheet => sheet.Name == DataSheet).Layout.LocalNamedRanges!));
        AssertRejected(named, "removeName", "LocalAmount", "B2");
        AssertRejected(named, "defineName", "LocalAmount", "B2");

        using var edited = Edit(named, "editName", "NewAmount", "C2", scope: "sheet",
            previousName: "localamount", previousRange: "B2");
        result = Read(edited);
        Assert.Equal("11", result.Single(sheet => sheet.Name == "Summary").Cells.Single(cell => cell.Address == "A1").Value);
        Assert.Equal(new KeyValuePair<string, string>("NewAmount", "C2"),
            Assert.Single(result.Single(sheet => sheet.Name == DataSheet).Layout.LocalNamedRanges!));

        edited.Position = 0;
        using var calculated = BrowserWorkbook.Apply(edited, [new(DataSheet, "A1", "=SUM(NewAmount)", Formula: true)]);
        Assert.Equal("5", Read(calculated).Single(sheet => sheet.Name == DataSheet).Cells.Single(cell => cell.Address == "A1").Value);
        using var renamed = Edit(calculated, "editName", "FinalAmount", "C2", scope: "sheet",
            previousName: "NewAmount", previousRange: "C2");
        using (var document = Open(calculated))
        {
            var definition = document.WorkbookPart!.Workbook!.DefinedNames!.Elements<DefinedName>()
                .Single(name => name.Name?.Value == "NewAmount");
            Assert.Equal(1U, definition.LocalSheetId!.Value);
            Assert.Equal("'Field log''s!'!$C$2", definition.Text);
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document));
        }

        result = Read(renamed);
        var formula = result.Single(sheet => sheet.Name == DataSheet).Cells.Single(cell => cell.Address == "A1");
        Assert.Equal("5", formula.Value);
        Assert.Equal("=SUM(FinalAmount)", formula.Formula);
        Assert.Equal("11", result.Single(sheet => sheet.Name == "Summary").Cells.Single(cell => cell.Address == "A1").Value);

        using var removed = Edit(edited, "removeName", "NewAmount", "C2", scope: "sheet");
        result = Read(removed);
        Assert.Null(result.Single(sheet => sheet.Name == DataSheet).Layout.LocalNamedRanges);
        Assert.Equal("11", result.Single(sheet => sheet.Name == "Summary").Cells.Single(cell => cell.Address == "A1").Value);
    }

    [Fact]
    public void RejectsRetargetingUsedNamesAndRenamingToAnUnresolvedFormulaName()
    {
        using var source = CreateWorkbook((book, summary, _) =>
        {
            book.Workbook!.AddChild(new DefinedNames(
                new DefinedName("'Field log''s!'!$B$2") { Name = "UsedAmount" },
                new DefinedName("'Field log''s!'!$B$2") { Name = "UnusedAmount" }));
            summary.Worksheet!.GetFirstChild<SheetData>()!.Append(new Row(
                new Cell { CellReference = "A1", CellFormula = new CellFormula("SUM(UsedAmount)"), CellValue = new CellValue("3") },
                new Cell { CellReference = "B1", CellFormula = new CellFormula("SUM(MissingAmount)") }) { RowIndex = 1U });
        });

        AssertRejected(source, "editName", "UsedAmount", "C2", previousName: "UsedAmount", previousRange: "B2");
        AssertRejected(source, "editName", "MissingAmount", "B2", previousName: "UnusedAmount", previousRange: "B2");
    }

    [Fact]
    public void ProtectsWorksheetNamesReferencedWithExplicitSheetQualification()
    {
        using var source = CreateWorkbook((book, summary, _) =>
        {
            book.Workbook!.AddChild(new DefinedNames(
                new DefinedName("'Field log''s!'!$B$2") { Name = "LocalAmount", LocalSheetId = 1U }));
            summary.Worksheet!.GetFirstChild<SheetData>()!.Append(new Row(new Cell
            {
                CellReference = "A1", CellFormula = new CellFormula("SUM('Field log''s!'!LocalAmount)"), CellValue = new CellValue("3")
            }) { RowIndex = 1U });
        });

        AssertRejected(source, "removeName", "LocalAmount", "B2", scope: "sheet");
        AssertRejected(source, "editName", "NewAmount", "B2", scope: "sheet",
            previousName: "LocalAmount", previousRange: "B2");
    }

    [Fact]
    public void OmitsAmbiguousHiddenOrUnsupportedDefinedNamesFromNavigation()
    {
        using var source = CreateWorkbook((book, _, _) => book.Workbook!.AddChild(new DefinedNames(
            new DefinedName("Summary!$A$1") { Name = "VisibleRange" },
            new DefinedName("Summary!$A$1") { Name = "HiddenRange", Hidden = true },
            new DefinedName("Hidden!$A$1") { Name = "HiddenTarget" },
            new DefinedName("Summary!A$1") { Name = "RelativeRange" },
            new DefinedName("Summary!$DX$10001") { Name = "OutOfGrid" },
            new DefinedName("Summary!$A$1,Summary!$C$1") { Name = "MultiArea" },
            new DefinedName("Summary!$A$1") { Name = "_xlnm.Print_Area" },
            new DefinedName("Summary!$A$1") { Name = "Shadowed" },
            new DefinedName("Summary!$A$2") { Name = "SHADOWED", LocalSheetId = 1U },
            new DefinedName("Summary!$A$1") { Name = "Duplicate" },
            new DefinedName("Summary!$A$2") { Name = "DUPLICATE" },
            new DefinedName("Summary!$A$1") { Name = "CrossSheetLocal", LocalSheetId = 1U },
            new DefinedName("Summary!$A$1") { Name = "DuplicateLocal", LocalSheetId = 0U },
            new DefinedName("Summary!$A$2") { Name = "DUPLICATELOCAL", LocalSheetId = 0U },
            new DefinedName("Summary!$A$1") { Name = "HiddenLocal", LocalSheetId = 0U, Hidden = true },
            new DefinedName("Hidden!$A$1") { Name = "HiddenOwner", LocalSheetId = 2U })));

        var navigation = Read(source).Single(sheet => sheet.Name == "Summary").Layout.NamedRanges!;
        Assert.Equal(new KeyValuePair<string, string>("VisibleRange", "A1"), Assert.Single(navigation));
        AssertRejected(source, "removeName", "HiddenRange", "A1", "Summary");
        AssertRejected(source, "removeName", "Shadowed", "A1", "Summary");
        AssertRejected(source, "removeName", "Duplicate", "A1", "Summary");
        Assert.All(Read(source), sheet => Assert.Null(sheet.Layout.LocalNamedRanges));
        AssertRejected(source, "removeName", "CrossSheetLocal", "A1", "Summary", "sheet");
        AssertRejected(source, "removeName", "DuplicateLocal", "A1", "Summary", "sheet");
        AssertRejected(source, "removeName", "HiddenLocal", "A1", "Summary", "sheet");
    }

    [Theory]
    [InlineData("XFD1048576")]
    [InlineData("R12C3")]
    [InlineData("rc")]
    [InlineData("C")]
    [InlineData("TRUE")]
    [InlineData("_xlnm.Print_Area")]
    [InlineData("_XLFN.SUM")]
    [InlineData("With space")]
    [InlineData("9Orders")]
    public void RejectsReservedOrNonAddressableNames(string name)
    {
        using var source = CreateWorkbook();
        AssertRejected(source, "defineName", name, "B2");
    }

    [Fact]
    public void RejectsCaseInsensitiveWorkbookLocalAndTableCollisionsAndInvalidRanges()
    {
        using var source = CreateWorkbook((book, summary, _) =>
        {
            book.Workbook!.AddChild(new DefinedNames(
                new DefinedName("Summary!$B$2") { Name = "GlobalRange" },
                new DefinedName("Summary!$A$1") { Name = "LocalRange", LocalSheetId = 0U }));
            var table = summary.AddNewPart<TableDefinitionPart>();
            table.Table = new Table(new TableColumns(new TableColumn { Id = 1U, Name = "Amount" }) { Count = 1U })
            {
                Id = 1U, Name = "InternalTableName", DisplayName = "OrdersTable", Reference = "A1:A2"
            };
            summary.Worksheet!.AddChild(new TableParts(new TablePart { Id = summary.GetIdOfPart(table) }) { Count = 1U });
        });

        foreach (var name in new[] { "GLOBALRange", "localrange", "orderstable", "internaltablename" })
        {
            AssertRejected(source, "defineName", name, "B2");
            AssertRejected(source, "defineName", name, "B2", "Summary", "sheet");
        }
        AssertRejected(source, "defineName", "NewRange", "C3:B2");
        AssertRejected(source, "defineName", "NewRange", "A1:DY2");
    }

    [Theory]
    [InlineData("formula")]
    [InlineData("validation")]
    [InlineData("link")]
    [InlineData("calculated link")]
    [InlineData("dynamic formula")]
    [InlineData("alias")]
    public void RejectsRemovalWhenAWorkbookObjectCanUseTheName(string dependency)
    {
        using var source = CreateWorkbook((book, summary, _) =>
        {
            var names = new DefinedNames(new DefinedName("'Field log''s!'!$B$2:$C$2") { Name = "Choices" });
            book.Workbook!.AddChild(names);
            switch (dependency)
            {
                case "validation":
                    summary.Worksheet!.AddChild(new DataValidations(new DataValidation(new Formula1("cHOICES"))
                    {
                        Type = DataValidationValues.List, SequenceOfReferences = new() { InnerText = "A1" }
                    }));
                    break;
                case "link":
                    summary.Worksheet!.AddChild(new Hyperlinks(new Hyperlink { Reference = "A1", Location = "#Choices" }));
                    break;
                case "alias":
                    names.Append(new DefinedName("Choices") { Name = "AnotherChoice" });
                    break;
                default:
                    var formula = dependency switch
                    {
                        "dynamic formula" => "SUM(INDIRECT (\"Choi\"&\"ces\"))",
                        "calculated link" => "HYPERLINK(\"#\"&\"Choices\",\"Open\")",
                        _ => "SUM(cHOICES)"
                    };
                    summary.Worksheet!.GetFirstChild<SheetData>()!.Append(new Row(new Cell
                    {
                        CellReference = "A1", CellFormula = new CellFormula(formula)
                    }) { RowIndex = 1U });
                    break;
            }
        });

        AssertRejected(source, "removeName", "Choices", "B2:C2");
        if (dependency != "formula")
            AssertRejected(source, "editName", "NewChoices", "B2:C2", previousName: "Choices", previousRange: "B2:C2");
    }

    private static BrowserSheet[] Read(Stream stream)
    {
        stream.Position = 0;
        return BrowserWorkbook.Read(stream);
    }

    private static MemoryStream Edit(Stream stream, string kind, string name, string range, string sheet = DataSheet,
        string? scope = null, string? previousName = null, string? previousRange = null)
    {
        stream.Position = 0;
        return BrowserWorkbook.Author(stream, new(kind, sheet, range, Name: name, Type: scope,
            PreviousName: previousName, PreviousRange: previousRange));
    }

    private static void AssertRejected(MemoryStream source, string kind, string name, string range, string sheet = DataSheet,
        string? scope = null, string? previousName = null, string? previousRange = null)
    {
        var before = source.ToArray();
        Assert.Throws<InvalidDataException>(() => Edit(source, kind, name, range, sheet, scope, previousName, previousRange));
        Assert.Equal(before, source.ToArray());
    }

    private static SpreadsheetDocument Open(Stream stream)
    {
        stream.Position = 0;
        return SpreadsheetDocument.Open(stream, false);
    }

    private static MemoryStream CreateWorkbook(Action<WorkbookPart, WorksheetPart, WorksheetPart>? configure = null)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            book.Workbook = new Workbook(new Sheets());
            var summary = AddSheet(book, "Summary", 1U);
            var data = AddSheet(book, DataSheet, 5U);
            AddSheet(book, "Hidden", 8U, SheetStateValues.Hidden);
            data.Worksheet!.GetFirstChild<SheetData>()!.Append(new Row(
                new Cell { CellReference = "B2", CellValue = new CellValue("3") },
                new Cell { CellReference = "C2", CellValue = new CellValue("5") }) { RowIndex = 2U });
            configure?.Invoke(book, summary, data);
        }
        stream.Position = 0;
        return stream;
    }

    private static WorksheetPart AddSheet(WorkbookPart book, string name, uint id, SheetStateValues? state = null)
    {
        var part = book.AddNewPart<WorksheetPart>();
        part.Worksheet = new Worksheet(new SheetData());
        var sheet = new Sheet { Name = name, SheetId = id, Id = book.GetIdOfPart(part) };
        if (state is { } visibility)
            sheet.State = visibility;
        book.Workbook!.Sheets!.Append(sheet);
        return part;
    }
}
