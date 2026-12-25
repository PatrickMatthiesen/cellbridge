using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookStructurePaneFormulaTests
{
    [Fact]
    public void FrozenPaneTracksItsBoundaryScrollAndSelections()
    {
        using var source = CreateWorkbook((input, _) =>
        {
            var view = new SheetView(
                new Pane { HorizontalSplit = 2, VerticalSplit = 2, State = PaneStateValues.Frozen,
                    TopLeftCell = "E6", ActivePane = PaneValues.BottomRight },
                new Selection { Pane = PaneValues.TopRight },
                new Selection { Pane = PaneValues.BottomLeft },
                new Selection { Pane = PaneValues.BottomRight, ActiveCell = "F6", ActiveCellId = 1U,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "D5 F6:G7" } })
                { WorkbookViewId = 0 };
            input.AddChild(new SheetViews(view));
        });

        using var inserted = Author(source, "insertRow", "A2");
        using var deleted = Author(inserted, "deleteColumn", "D1");
        using var saved = Author(deleted, "deleteRow", "A1");
        using var document = Open(saved);
        AssertValid(document);
        var view = Assert.Single(WorksheetAt(document.WorkbookPart!, 0).Descendants<SheetView>());
        var pane = Assert.Single(view.Elements<Pane>());
        Assert.Equal(PaneStateValues.Frozen, pane.State!.Value);
        Assert.Equal(2, pane.HorizontalSplit!.Value);
        Assert.Equal(2, pane.VerticalSplit!.Value);
        Assert.Equal("D6", pane.TopLeftCell!.Value);
        Assert.Equal(PaneValues.BottomRight, pane.ActivePane!.Value);
        var selection = Assert.Single(view.Elements<Selection>(), item => item.Pane?.Value == PaneValues.BottomRight);
        Assert.Equal("E6", selection.ActiveCell!.Value);
        Assert.Null(selection.ActiveCellId);
        Assert.Equal("E6:F7", selection.SequenceOfReferences!.InnerText);
        Assert.Null(Assert.Single(view.Elements<Selection>(), item => item.Pane?.Value == PaneValues.TopRight).ActiveCell);
    }

    [Theory]
    [InlineData(true, "split panes")]
    [InlineData(false, "removes a frozen axis")]
    public void SplitPanesAndDeletionOfTheLastFrozenRowAreRefused(bool split, string reason)
    {
        using var source = CreateWorkbook((input, _) => input.AddChild(new SheetViews(new SheetView(
            new Pane { VerticalSplit = split ? 100 : 1, State = split ? PaneStateValues.Split : PaneStateValues.Frozen,
                TopLeftCell = "A2", ActivePane = PaneValues.BottomLeft }) { WorkbookViewId = 0 })));
        var original = source.ToArray();

        var error = Assert.Throws<InvalidDataException>(() => Author(source, "deleteRow", "A1"));
        Assert.Contains(reason, error.Message);
        Assert.Equal(original, source.ToArray());
    }

    [Fact]
    public void DeletingTheSelectedFrozenColumnKeepsTheCursorInTheFrozenPane()
    {
        using var source = CreateWorkbook((input, _) => input.AddChild(new SheetViews(new SheetView(
            new Pane { HorizontalSplit = 2, State = PaneStateValues.FrozenSplit, TopLeftCell = "C1" },
            new Selection { ActiveCell = "B1", SequenceOfReferences = new ListValue<StringValue> { InnerText = "B1" } })
            { WorkbookViewId = 0 })));

        using var saved = Author(source, "deleteColumn", "B1");
        using var document = Open(saved);
        AssertValid(document);
        var view = Assert.Single(WorksheetAt(document.WorkbookPart!, 0).Descendants<SheetView>());
        var pane = Assert.Single(view.Elements<Pane>());
        Assert.Equal(PaneStateValues.FrozenSplit, pane.State!.Value);
        Assert.Equal(1, pane.HorizontalSplit!.Value);
        Assert.Equal("B1", pane.TopLeftCell!.Value);
        var selection = Assert.Single(view.Elements<Selection>());
        Assert.Equal("A1", selection.ActiveCell!.Value);
        Assert.Equal("A1", selection.SequenceOfReferences!.InnerText);
    }

    [Fact]
    public void SharedFollowersSurviveDeletionOfTheirMaster()
    {
        using var source = CreateWorkbook((input, _) => Data(input).Append(
            RowAt(2, Value("A2", "10"), Shared("B2", 7, "B2:B4", "A2+$A2+A$1+$A$1+LEN(\"A2\")")),
            RowAt(3, Value("A3", "20"), Shared("B3", 7)),
            RowAt(4, Value("A4", "30"), Formula("B4", new CellFormula("A4*2")))));

        using var saved = Author(source, "deleteRow", "A2");
        using var document = Open(saved);
        AssertValid(document);
        var input = WorksheetAt(document.WorkbookPart!, 0);
        var follower = CellAt(input, "B2");
        Assert.Equal("A2+$A2+A$1+$A$1+LEN(\"A2\")", follower.CellFormula!.Text);
        Assert.Null(follower.CellFormula.FormulaType);
        Assert.Null(follower.CellFormula.Reference);
        Assert.Null(follower.CellFormula.SharedIndex);
        Assert.Null(follower.CellValue);
        Assert.Equal("20", CellAt(input, "A2").CellValue!.Text);
        Assert.Equal("A3*2", CellAt(input, "B3").CellFormula!.Text);
    }

    [Fact]
    public void SharedFormulasTranslateBothAxesBeforeRewritingReferencesToTheEditedSheet()
    {
        using var source = CreateWorkbook((_, summary) => Data(summary).Append(
            RowAt(2, Shared("B2", 0, "B2:C3", "'Input data'!A1+$A1+A$1+$A$1+SUM(A:B)+SUM(1:2)")),
            RowAt(3, Shared("C3", 0))));

        using var saved = Author(source, "insertColumn", "B1");
        using var document = Open(saved);
        AssertValid(document);
        var summary = WorksheetAt(document.WorkbookPart!, 1);
        Assert.Equal("'Input data'!A1+$A1+A$1+$A$1+SUM(A:B)+SUM(1:2)", CellAt(summary, "B2").CellFormula!.Text);
        Assert.Equal("'Input data'!C2+$A2+B$1+$A$1+SUM(B:C)+SUM(2:3)", CellAt(summary, "C3").CellFormula!.Text);
        Assert.DoesNotContain(summary.Descendants<Cell>(), cell => cell.CellReference?.Value is "B3" or "C2");
    }

    [Fact]
    public void StructuralEditRejectsAnOversizedSharedTemplate()
    {
        var formula = "\"" + new string('a', 8191) + "\"";
        using var source = CreateWorkbook((_, summary) => Data(summary).Append(
            RowAt(2, Shared("B2", 0, "B2:C2", formula), Shared("C2", 0))));

        var error = Assert.Throws<InvalidDataException>(() => Author(source, "insertColumn", "B1"));
        Assert.Contains("longer than Excel's formula limit", error.Message);
    }

    [Theory]
    [InlineData("XFD1", "references beyond the worksheet")]
    [InlineData("SUM(XFD:A)", "references beyond the worksheet")]
    [InlineData("[1]Summary!A1", "copies with complex references")]
    [InlineData("'[1]Summary'!A1", "copies with external or 3-D references")]
    [InlineData("Sheet1:Sheet2!A1", "copies with complex references")]
    [InlineData("SUM(A1:INDEX(C1:C10,2))", "copies with complex references")]
    [InlineData("SUM(#REF!:A1)", "copies with complex references")]
    public void StructuralEditRejectsUnsupportedRelativeSharedCopies(string formula, string reason)
    {
        using var source = CreateWorkbook((_, summary) => Data(summary).Append(
            RowAt(2, Shared("B2", 0, "B2:C2", formula), Shared("C2", 0))));
        var original = source.ToArray();

        var error = Assert.Throws<InvalidDataException>(() => Author(source, "insertColumn", "B1"));
        Assert.Contains(reason, error.Message);
        Assert.Equal(original, source.ToArray());
    }

    [Fact]
    public void RejectsSharedFollowersOutsideTheirMasterRange()
    {
        using var source = CreateWorkbook((input, _) => Data(input).Append(
            RowAt(2, Shared("B2", 0, "B2:B3", "A2")),
            RowAt(4, Shared("B4", 0))));
        var original = source.ToArray();

        var error = Assert.Throws<InvalidDataException>(() => Author(source, "insertColumn", "B1"));
        Assert.Contains("invalid followers", error.Message);
        Assert.Equal(original, source.ToArray());
    }

    [Fact]
    public void IntactArrayMovesWithItsAnchorAndInvalidatesOnlyItsOutputCache()
    {
        using var source = CreateWorkbook((input, summary) =>
        {
            Data(input).Append(
                RowAt(2, Value("A2", "3"), ArrayAt("B2", "B2:B3", "A2:A3*2"), Value("C2", "8")),
                RowAt(3, Value("A3", "4"), Value("B3", "8"), Value("C3", "9")));
            Data(summary).Append(RowAt(1, ArrayAt("A1", "A1:A2", "'Input data'!A2:A3*3")),
                RowAt(2, Value("A2", "12")));
        });

        using var rows = Author(source, "insertRow", "A2");
        using var saved = Author(rows, "insertColumn", "A1");
        using var document = Open(saved);
        AssertValid(document);
        var input = WorksheetAt(document.WorkbookPart!, 0);
        var anchor = CellAt(input, "C3");
        Assert.Equal("C3:C4", anchor.CellFormula!.Reference!.Value);
        Assert.Equal("B3:B4*2", anchor.CellFormula.Text);
        Assert.Equal(CellFormulaValues.Array, anchor.CellFormula.FormulaType!.Value);
        Assert.Null(anchor.CellValue);
        Assert.Null(CellAt(input, "C4").CellValue);
        Assert.Equal("8", CellAt(input, "D3").CellValue!.Text);
        Assert.Equal("4", CellAt(input, "B4").CellValue!.Text);
        var summary = WorksheetAt(document.WorkbookPart!, 1);
        Assert.Equal("A1:A2", CellAt(summary, "A1").CellFormula!.Reference!.Value);
        Assert.Equal("'Input data'!B3:B4*3", CellAt(summary, "A1").CellFormula!.Text);
        Assert.Null(CellAt(summary, "A2").CellValue);
        Assert.True(document.WorkbookPart!.Workbook!.CalculationProperties!.ForceFullCalculation!.Value);
    }

    [Theory]
    [InlineData("insertRow", "A3")]
    [InlineData("deleteRow", "A2")]
    [InlineData("deleteRow", "A3")]
    [InlineData("deleteColumn", "B1")]
    public void RefusesAnyEditThatCutsThroughAnArray(string kind, string range)
    {
        using var source = CreateWorkbook((input, _) => Data(input).Append(
            RowAt(2, ArrayAt("B2", "B2:B3", "A2:A3*2")),
            RowAt(3, Value("B3", "8"))));
        var original = source.ToArray();

        var error = Assert.Throws<InvalidDataException>(() => Author(source, kind, range));
        Assert.Contains("legacy array formula", error.Message);
        Assert.Equal(original, source.ToArray());
    }

    private static MemoryStream CreateWorkbook(Action<Worksheet, Worksheet> configure)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            var sheets = new Sheets();
            book.Workbook = new Workbook(new BookViews(new WorkbookView()), sheets);
            foreach (var name in new[] { "Input data", "Summary" })
            {
                var part = book.AddNewPart<WorksheetPart>();
                part.Worksheet = new Worksheet(new SheetData());
                sheets.Append(new Sheet { Id = book.GetIdOfPart(part), SheetId = (uint)sheets.ChildElements.Count + 1, Name = name });
            }
            configure(WorksheetAt(book, 0), WorksheetAt(book, 1));
        }
        return stream;
    }

    private static Worksheet WorksheetAt(WorkbookPart book, int index) =>
        ((WorksheetPart)book.GetPartById(book.Workbook!.Sheets!.Elements<Sheet>().ElementAt(index).Id!.Value!)).Worksheet!;

    private static SheetData Data(Worksheet sheet) => sheet.GetFirstChild<SheetData>()!;

    private static Row RowAt(uint index, params Cell[] cells) => new(cells) { RowIndex = index };

    private static Cell Value(string address, string value) =>
        new() { CellReference = address, CellValue = new CellValue(value) };

    private static Cell Formula(string address, CellFormula formula) =>
        new() { CellReference = address, CellFormula = formula, CellValue = new CellValue("0") };

    private static Cell Shared(string address, uint index, string? range = null, string text = "") =>
        Formula(address, new CellFormula(text)
        {
            FormulaType = CellFormulaValues.Shared, SharedIndex = index, Reference = range is null ? null : new StringValue(range)
        });

    private static Cell ArrayAt(string address, string range, string text) =>
        Formula(address, new CellFormula(text) { FormulaType = CellFormulaValues.Array, Reference = range });

    private static Cell CellAt(Worksheet sheet, string address) =>
        Assert.Single(sheet.Descendants<Cell>(), cell => cell.CellReference?.Value == address);

    private static MemoryStream Author(Stream source, string kind, string range)
    {
        source.Position = 0;
        return BrowserWorkbook.Author(source, new BrowserWorkbookEdit(kind, "Input data", range));
    }

    private static SpreadsheetDocument Open(Stream stream)
    {
        stream.Position = 0;
        return SpreadsheetDocument.Open(stream, false);
    }

    private static void AssertValid(SpreadsheetDocument document) =>
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document)
            .Select(error => $"{error.Part?.Uri} {error.Path?.XPath} {error.Description}"));
}
