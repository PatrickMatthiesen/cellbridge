using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookViewTests
{
    [Theory]
    [InlineData("A2", 1, 0, "bottomLeft")]
    [InlineData("B1", 0, 1, "topRight")]
    [InlineData("B3", 2, 1, "bottomRight")]
    public void FreezeCreatesNativePanesAndProjectsBrowserCounts(string address, int rows, int columns, string active)
    {
        using var source = CreateWorkbook();
        using var saved = Edit(source, "freezePanes", address);
        var projected = Project(saved);
        Assert.Equal(rows, projected.Layout.FrozenRows);
        Assert.Equal(columns, projected.Layout.FrozenColumns);
        Assert.True(projected.Layout.ShowGridLines);
        var response = JsonSerializer.SerializeToElement(BrowserWorkbookSheetResponse.Create(projected), JsonSerializerOptions.Web);
        var layout = response.GetProperty("layout");
        Assert.Equal(rows, layout.TryGetProperty("frozenRows", out var rowCount) ? rowCount.GetInt32() : 0);
        Assert.Equal(columns, layout.TryGetProperty("frozenColumns", out var columnCount) ? columnCount.GetInt32() : 0);

        using var document = Open(saved);
        AssertValid(document);
        Assert.Single(document.WorkbookPart!.Workbook!.BookViews!.Elements<WorkbookView>());
        var view = View(document);
        Assert.Equal(0U, view.WorkbookViewId!.Value);
        var pane = Assert.Single(view.Elements<Pane>());
        Assert.Equal(PaneStateValues.Frozen, pane.State!.Value);
        Assert.Equal((double)rows, pane.VerticalSplit?.Value ?? 0);
        Assert.Equal((double)columns, pane.HorizontalSplit?.Value ?? 0);
        Assert.Equal(address, pane.TopLeftCell!.Value);
        Assert.Equal(active, pane.ActivePane!.InnerText);
        var selected = Assert.Single(view.Elements<Selection>(), item => item.Pane?.InnerText == active);
        Assert.Equal(address, selected.ActiveCell!.Value);
        Assert.Equal(address, selected.SequenceOfReferences!.InnerText);
    }

    [Fact]
    public void GridlineEditsPreserveFrozenSplitAndUnfreezeKeepsOtherViewAndCalculationSettings()
    {
        using var source = CreateWorkbook(new SheetView(
            new Pane
            {
                State = PaneStateValues.FrozenSplit, VerticalSplit = 2, HorizontalSplit = 1,
                TopLeftCell = "C5", ActivePane = PaneValues.BottomRight,
            },
            new Selection { Pane = PaneValues.BottomRight, ActiveCell = "D5", SequenceOfReferences = new() { InnerText = "D5" } })
            { WorkbookViewId = 0U, ZoomScale = 125U, ShowRowColHeaders = false, TabSelected = true },
            includeFormula: true);
        var layout = Project(source).Layout;
        Assert.Equal(2, layout.FrozenRows);
        Assert.Equal(1, layout.FrozenColumns);

        using var hidden = Edit(source, "hideGridlines");
        Assert.False(Project(hidden).Layout.ShowGridLines);
        using var shown = Edit(hidden, "showGridlines");
        Assert.True(Project(shown).Layout.ShowGridLines);
        using var saved = Edit(hidden, "freezePanes");
        var unfrozen = Project(saved).Layout;
        Assert.Equal(0, unfrozen.FrozenRows);
        Assert.Equal(0, unfrozen.FrozenColumns);
        Assert.False(unfrozen.ShowGridLines);

        using var original = Open(source);
        using var hiddenDocument = Open(hidden);
        Assert.Equal(View(original).Pane!.OuterXml, View(hiddenDocument).Pane!.OuterXml);
        Assert.Equal(View(original).GetFirstChild<Selection>()!.OuterXml,
            View(hiddenDocument).GetFirstChild<Selection>()!.OuterXml);
        using var document = Open(saved);
        AssertValid(document);
        var view = View(document);
        Assert.Null(view.Pane);
        Assert.Equal(125U, view.ZoomScale!.Value);
        Assert.False(view.ShowRowColHeaders!.Value);
        Assert.True(view.TabSelected!.Value);
        Assert.False(view.ShowGridLines!.Value);
        var selection = Assert.Single(view.Elements<Selection>());
        Assert.Null(selection.Pane);
        Assert.Equal("D5", selection.ActiveCell!.Value);
        Assert.Equal("D5", selection.SequenceOfReferences!.InnerText);
        var before = original.WorkbookPart!;
        var after = document.WorkbookPart!;
        Assert.Equal(before.Workbook!.CalculationProperties!.OuterXml, after.Workbook!.CalculationProperties!.OuterXml);
        Assert.Equal(before.CalculationChainPart!.CalculationChain!.OuterXml, after.CalculationChainPart!.CalculationChain!.OuterXml);
        Assert.Equal(GetWorksheet(original).GetFirstChild<SheetData>()!.OuterXml,
            GetWorksheet(document).GetFirstChild<SheetData>()!.OuterXml);
    }

    [Fact]
    public void StructuralEditsShiftNewFrozenPanesAndTheirSelection()
    {
        using var source = CreateWorkbook();
        using var frozen = Edit(source, "freezePanes", "B2");
        using var row = Edit(frozen, "insertRow");
        using var saved = Edit(row, "insertColumn");
        var layout = Project(saved).Layout;
        Assert.Equal(2, layout.FrozenRows);
        Assert.Equal(2, layout.FrozenColumns);

        using var document = Open(saved);
        AssertValid(document);
        var view = View(document);
        Assert.Equal("C3", view.Pane!.TopLeftCell!.Value);
        var selected = Assert.Single(view.Elements<Selection>(), selection => selection.Pane?.Value == PaneValues.BottomRight);
        Assert.Equal("C3", selected.ActiveCell!.Value);
        Assert.Equal("C3", selected.SequenceOfReferences!.InnerText);
    }

    [Theory]
    [InlineData(false, 1D, false)]
    [InlineData(true, 0.5D, false)]
    [InlineData(true, 1D, true)]
    public void UnsupportedPanesRemainReadableAndPermitGridlineChanges(bool frozen, double split, bool rightToLeft)
    {
        using var source = CreateWorkbook(new SheetView(new Pane
        {
            State = frozen ? PaneStateValues.Frozen : PaneStateValues.Split,
            VerticalSplit = split,
            TopLeftCell = "A2",
            ActivePane = PaneValues.BottomLeft,
        }) { WorkbookViewId = 0U, RightToLeft = rightToLeft });
        var projected = Project(source);
        Assert.Equal(0, projected.Layout.FrozenRows);
        Assert.Equal(0, projected.Layout.FrozenColumns);
        Assert.Equal("4", Assert.Single(projected.Cells, cell => cell.Address == "A1").Value);
        AssertRejected(source, "freezePanes", "B2");
        AssertRejected(source, "freezePanes", "A1");

        using var hidden = Edit(source, "hideGridlines");
        Assert.False(Project(hidden).Layout.ShowGridLines);
        using var original = Open(source);
        using var edited = Open(hidden);
        Assert.Equal(View(original).Pane!.OuterXml, View(edited).Pane!.OuterXml);
    }

    [Fact]
    public void MultipleWorksheetViewsRemainReadableAndCannotBeEdited()
    {
        using var source = CreateWorkbook(new SheetView(new Pane
        {
            State = PaneStateValues.Frozen, VerticalSplit = 1, TopLeftCell = "A2", ActivePane = PaneValues.BottomLeft,
        }) { WorkbookViewId = 0U }, multipleViews: true);
        Assert.Equal(0, Project(source).Layout.FrozenRows);
        AssertRejected(source, "freezePanes", "A2");
        AssertRejected(source, "hideGridlines", "A1");
    }

    [Theory]
    [InlineData("freezePanes", "A1:B2")]
    [InlineData("freezePanes", "DY1")]
    [InlineData("freezePanes", "A10001")]
    [InlineData("hideGridlines", "B1")]
    [InlineData("showGridlines", "A1:A1")]
    public void ViewEditsValidateTheirCell(string kind, string range)
    {
        using var source = CreateWorkbook();
        AssertRejected(source, kind, range);
    }

    private static void AssertRejected(MemoryStream source, string kind, string address)
    {
        var original = source.ToArray();
        Assert.Throws<InvalidDataException>(() => Edit(source, kind, address));
        Assert.Equal(original, source.ToArray());
    }

    private static BrowserSheet Project(Stream stream)
    {
        stream.Position = 0;
        return Assert.Single(BrowserWorkbook.Read(stream));
    }

    private static MemoryStream Edit(Stream stream, string kind, string address = "A1")
    {
        stream.Position = 0;
        return BrowserWorkbook.Author(stream, new BrowserWorkbookEdit(kind, "Inputs", address));
    }

    private static SpreadsheetDocument Open(Stream stream)
    {
        stream.Position = 0;
        return SpreadsheetDocument.Open(stream, isEditable: false);
    }

    private static Worksheet GetWorksheet(SpreadsheetDocument document) =>
        document.WorkbookPart!.WorksheetParts.Single().Worksheet!;

    private static SheetView View(SpreadsheetDocument document) => GetWorksheet(document).SheetViews!.Elements<SheetView>().Single();

    private static void AssertValid(SpreadsheetDocument document) =>
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document)
            .Select(error => $"{error.Part?.Uri} {error.Path?.XPath} {error.Description}"));

    private static MemoryStream CreateWorkbook(SheetView? view = null, bool includeFormula = false, bool multipleViews = false)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            var part = book.AddNewPart<WorksheetPart>();
            book.Workbook = new Workbook(new Sheets(new Sheet { Name = "Inputs", SheetId = 1U, Id = book.GetIdOfPart(part) }));
            var row = new Row(new Cell { CellReference = "A1", CellValue = new CellValue("4") }) { RowIndex = 1U };
            part.Worksheet = new Worksheet(new SheetData(row));
            if (view is not null)
            {
                var workbookViews = new BookViews(new WorkbookView());
                var worksheetViews = new SheetViews(view);
                if (multipleViews)
                {
                    workbookViews.Append(new WorkbookView());
                    worksheetViews.Append(new SheetView { WorkbookViewId = 1U });
                }
                book.Workbook.AddChild(workbookViews);
                part.Worksheet.AddChild(worksheetViews);
            }
            if (includeFormula)
            {
                row.Append(new Cell { CellReference = "B1", CellFormula = new CellFormula("A1*2"), CellValue = new CellValue("8") });
                book.Workbook.AddChild(new CalculationProperties
                {
                    CalculationId = 191029U, CalculationMode = CalculateModeValues.Manual, CalculationCompleted = true,
                });
                book.AddNewPart<CalculationChainPart>().CalculationChain =
                    new CalculationChain(new CalculationCell { CellReference = "B1", SheetId = 1 });
            }
        }
        return stream;
    }
}
