using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed partial class BrowserWorkbookVisualAuthoringTests
{
    private const string SheetName = "Data O'Brien";

    [Theory]
    [InlineData("column")]
    [InlineData("line")]
    [InlineData("pie")]
    public void AddsNativeChartWithLiveReferencesAndReopensBrowserProjection(string type)
    {
        using var source = CreateWorkbook();
        using var saved = BrowserWorkbook.Author(source, new("addChart", SheetName, "A1:B4", Name: "Sales & cost", Type: type));
        var chart = Assert.Single(BrowserWorkbook.Read(saved)[0].Charts!);
        Assert.Equal(type, chart.Kind);
        Assert.Equal("Sales & cost", chart.Title);
        Assert.Equal(["Jan", "Feb", "Mar"], chart.Labels);
        var series = Assert.Single(chart.Series);
        Assert.Equal("Sales", series.Name);
        Assert.Equal(new double?[] { 5, null, 9 }, series.Values);
        Assert.False(chart.UsesSavedData);

        saved.Position = 0;
        using var updated = BrowserWorkbook.Apply(saved, [new(SheetName, "B2", "7")]);
        var refreshed = Assert.Single(BrowserWorkbook.Read(updated)[0].Charts!);
        Assert.Equal(7, refreshed.Series[0].Values[0]);
        Assert.Equal(7, refreshed.Saved!.Series[0].Values[0]);

        updated.Position = 0;
        using var native = SpreadsheetDocument.Open(updated, false);
        AssertValid(native);
        var part = Assert.Single(native.WorkbookPart!.WorksheetParts.First().DrawingsPart!.ChartParts);
        Assert.False(part.ChartSpace!.GetFirstChild<DocumentFormat.OpenXml.Drawing.Charts.Chart>()!
            .Title!.Overlay!.Val!.Value);
        var formulas = part.ChartSpace!.Descendants<DocumentFormat.OpenXml.Drawing.Charts.Formula>().Select(formula => formula.Text);
        Assert.Equal(["'Data O''Brien'!$B$1", "'Data O''Brien'!$A$2:$A$4", "'Data O''Brien'!$B$2:$B$4"], formulas);
    }

    [Fact]
    public void AddsNativeChartFromUncachedFormulasAfterBrowserSave()
    {
        using var source = CreateWorkbook();
        using var saved = BrowserWorkbook.Apply(source,
        [
            new(SheetName, "D2", "12"),
            new(SheetName, "D3", "42"),
            new(SheetName, "E1", "Region"),
            new(SheetName, "E2", "=\"North\"", Formula: true),
            new(SheetName, "E3", "=\"South\"", Formula: true),
            new(SheetName, "F1", "=\"Double\"", Formula: true),
            new(SheetName, "F2", "=D2*2", Formula: true),
            new(SheetName, "F3", "=D3*2", Formula: true)
        ]);
        using var chartWorkbook = BrowserWorkbook.Author(saved, new("addChart", SheetName, "E1:F3", Type: "column"));

        using var native = SpreadsheetDocument.Open(chartWorkbook, false);
        AssertValid(native);
        var worksheet = Assert.Single(native.WorkbookPart!.WorksheetParts);
        var formulaCells = worksheet.Worksheet!.Descendants<Cell>().Where(cell => cell.CellFormula is not null).ToArray();
        Assert.Equal(5, formulaCells.Length);
        Assert.All(formulaCells, cell => Assert.Null(cell.CellValue));
        var chart = Assert.Single(worksheet.DrawingsPart!.ChartParts).ChartSpace!;
        Assert.Equal(["24", "84"], chart.Descendants<C.NumberingCache>().Single()
            .Elements<C.NumericPoint>().Select(point => point.NumericValue!.Text));
        Assert.Equal(["Double", "North", "South"], chart.Descendants<C.StringCache>()
            .SelectMany(cache => cache.Elements<C.StringPoint>()).Select(point => point.NumericValue!.Text));
        Assert.Equal(["'Data O''Brien'!$F$1", "'Data O''Brien'!$E$2:$E$3", "'Data O''Brien'!$F$2:$F$3"],
            chart.Descendants<C.Formula>().Select(formula => formula.Text));
    }

    [Fact]
    public void AddsNativeChartUsingSavedResultsForUnsupportedFormulas()
    {
        var data = new SheetData(
            new Row(TextCell("A1", "Month"), TextCell("B1", "Sales")) { RowIndex = 1 },
            new Row(new Cell(new CellFormula("PROPER(\"jan\")"), new CellValue("Jan"))
                { CellReference = "A2", DataType = CellValues.String },
                new Cell(new CellFormula("MEDIAN(3,5,7)"), new CellValue("5")) { CellReference = "B2" }) { RowIndex = 2 });
        using var source = CreateWorkbook(data: data);
        using var saved = BrowserWorkbook.Author(source, new("addChart", SheetName, "A1:B2", Type: "column"));

        using var native = SpreadsheetDocument.Open(saved, false);
        var chart = Assert.Single(native.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts).ChartSpace!;
        Assert.Equal("5", Assert.Single(chart.Descendants<C.NumericPoint>()).NumericValue!.Text);
        Assert.Equal(["Sales", "Jan"], chart.Descendants<C.StringPoint>().Select(point => point.NumericValue!.Text));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void UsesSavedChartPointsForUnresolvedFormulasOnlyWhenCalculationIsComplete(bool calculationCompleted)
    {
        var data = new SheetData(
            new Row(TextCell("E1", "Region"), TextCell("F1", "Double")) { RowIndex = 1 },
            new Row(new Cell(new CellFormula("MEDIAN(10,12,14)"), new CellValue("12")) { CellReference = "D2" },
                TextCell("E2", "North"),
                new Cell(new CellFormula("D2*2"), new CellValue("24")) { CellReference = "F2" }) { RowIndex = 2 },
            new Row(NumberCell("D3", "42"), TextCell("E3", "South"),
                new Cell(new CellFormula("D3*2"), new CellValue("99")) { CellReference = "F3" }) { RowIndex = 3 });
        using var source = CreateWorkbook(data: data, calculationCompleted: calculationCompleted);
        using var saved = BrowserWorkbook.Author(source, new("addChart", SheetName, "E1:F3", Type: "column"));

        using var native = SpreadsheetDocument.Open(saved, false);
        var chart = Assert.Single(native.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts).ChartSpace!;
        var points = chart.Descendants<C.NumericPoint>().Select(point => (point.Index!.Value, point.NumericValue!.Text));
        Assert.Equal(calculationCompleted ? [(0u, "24"), (1u, "84")] : [(1u, "84")], points);
    }

    [Fact]
    public void RejectsCalculatedChartErrorsWithSavedNumbers()
    {
        var data = new SheetData(
            new Row(TextCell("A1", "Month"), TextCell("B1", "Sales")) { RowIndex = 1 },
            new Row(TextCell("A2", "Jan"),
                new Cell(new CellFormula("5/0"), new CellValue("5")) { CellReference = "B2" }) { RowIndex = 2 });
        using var source = CreateWorkbook(data: data, calculationCompleted: true);

        var error = Assert.Throws<InvalidDataException>(() =>
            BrowserWorkbook.Author(source, new("addChart", SheetName, "A1:B2", Type: "column")));
        Assert.Equal("Chart values must contain numbers or blanks.", error.Message);
    }

    [Fact]
    public void DeletesOnlyTheNamedChartAndKeepsOtherChartRelationships()
    {
        using var source = CreateWorkbook(withShape: true);
        using var first = BrowserWorkbook.Author(source, new("addChart", SheetName, "A1:B4", Name: "First", Type: "line"));
        using var second = BrowserWorkbook.Author(first, new("addChart", SheetName, "A1:C4", Name: "Second", Type: "column"));
        using var final = BrowserWorkbook.Author(second, new("deleteChart", SheetName, "", Name: "first"));
        var remaining = Assert.Single(BrowserWorkbook.Read(final)[0].Charts!);
        Assert.Equal("Second", remaining.Title);
        Assert.Equal(2, remaining.Series.Length);

        final.Position = 0;
        using (var native = SpreadsheetDocument.Open(final, false))
        {
            AssertValid(native);
            Assert.Single(native.WorkbookPart!.WorksheetParts.First().DrawingsPart!.ChartParts);
        }

        final.Position = 0;
        using var empty = BrowserWorkbook.Author(final, new("deleteChart", SheetName, "", Name: "Second"));
        Assert.Null(BrowserWorkbook.Read(empty)[0].Charts);
        empty.Position = 0;
        using var reopened = SpreadsheetDocument.Open(empty, false);
        AssertValid(reopened);
        var drawings = reopened.WorkbookPart!.WorksheetParts.First().DrawingsPart!;
        Assert.Empty(drawings.ChartParts);
        source.Position = 0;
        using var original = SpreadsheetDocument.Open(source, false);
        var originalShape = Assert.Single(original.WorkbookPart!.WorksheetParts.First().DrawingsPart!
            .WorksheetDrawing!.Descendants<Xdr.Shape>());
        var preserved = Assert.Single(drawings.WorksheetDrawing!.Descendants<Xdr.Shape>());
        Assert.Equal(originalShape.OuterXml, preserved.OuterXml);
    }

    [Fact]
    public void AddsNativeConditionalRulesAndClearsOnlyFullySelectedGroups()
    {
        using var source = CreateWorkbook();
        using var comparison = BrowserWorkbook.Author(source,
            new("addRule", SheetName, "B2:B4", Color: "#c0aa01", Type: "comparison", Operator: "greaterThan", Value: 7.5));
        using var scale = BrowserWorkbook.Author(comparison, new("addRule", SheetName, "C2:C4", Type: "colorScale"));
        using var bar = BrowserWorkbook.Author(scale, new("addRule", SheetName, "B2:B4", Color: "#123456", Type: "dataBar"));
        Assert.Collection(BrowserWorkbook.Read(bar)[0].Layout.ConditionalFormats!,
            rule =>
            {
                Assert.Equal(1u, rule.Priority);
                Assert.Equal(new("greaterThan", 7.5), rule.Comparison);
                Assert.Equal("#C0AA01", rule.Fill);
            },
            rule =>
            {
                Assert.Equal(2u, rule.Priority);
                Assert.Equal(new("min", "#F8696B"), rule.ColorScale?.Minimum);
                Assert.Equal(new("max", "#63BE7B"), rule.ColorScale?.Maximum);
            },
            rule =>
            {
                Assert.Equal(3u, rule.Priority);
                Assert.Equal(new("#123456", 10, 90), rule.DataBar);
            });

        bar.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Author(bar, new("clearRules", SheetName, "B2")));
        bar.Position = 0;
        using var cleared = BrowserWorkbook.Author(bar, new("clearRules", SheetName, "A1:B4"));
        var remaining = Assert.Single(BrowserWorkbook.Read(cleared)[0].Layout.ConditionalFormats!);
        Assert.Equal(2u, remaining.Priority);
        Assert.NotNull(remaining.ColorScale);
        bar.Position = cleared.Position = 0;
        using var before = SpreadsheetDocument.Open(bar, false);
        using var after = SpreadsheetDocument.Open(cleared, false);
        AssertValid(before);
        AssertValid(after);
        Assert.Equal(before.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.OuterXml,
            after.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.OuterXml);
        var rule = Assert.Single(after.WorkbookPart.WorksheetParts.First().Worksheet!.Elements<ConditionalFormatting>());
        Assert.Equal("C2:C4", rule.SequenceOfReferences!.InnerText);
    }

    [Theory]
    [InlineData("addChart", "A1:C4", "pie", null, null)]
    [InlineData("addChart", "A1:B130", "column", null, null)]
    [InlineData("addChart", "A1:B4", "scatter", null, null)]
    [InlineData("addRule", "A1:AZ500", "colorScale", null, null)]
    [InlineData("addRule", "A1:B4", "comparison", "between", "#123456")]
    [InlineData("addRule", "A1:B4", "comparison", "equal", "#123XYZ")]
    [InlineData("addRule", "A1 B2", "dataBar", null, null)]
    [InlineData("clearRules", "A0:B4", null, null, null)]
    public void RejectsUnsupportedEdits(string kind, string range, string? type, string? operation, string? color)
    {
        using var source = CreateWorkbook();
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Author(source,
            new(kind, SheetName, range, Color: color, Type: type, Operator: operation, Value: 2)));
    }

    private static void AssertValid(SpreadsheetDocument document) =>
        Assert.Empty(new OpenXmlValidator().Validate(document).Select(error => $"{error.Path?.XPath}: {error.Description}"));

    private static MemoryStream CreateWorkbook(bool withShape = false, SheetData? data = null, bool? calculationCompleted = null)
    {
        var output = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(output, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            var sheet = book.AddNewPart<WorksheetPart>();
            sheet.Worksheet = new Worksheet(data ?? new SheetData(
                new Row(TextCell("A1", "Month"), TextCell("B1", "Sales"), TextCell("C1", "Cost")) { RowIndex = 1 },
                new Row(TextCell("A2", "Jan"), NumberCell("B2", "5"), NumberCell("C2", "4")) { RowIndex = 2 },
                new Row(TextCell("A3", "Feb"), NumberCell("C3", "6")) { RowIndex = 3 },
                new Row(TextCell("A4", "Mar"), NumberCell("B4", "9"), NumberCell("C4", "7")) { RowIndex = 4 }));
            if (withShape)
            {
                var part = sheet.AddNewPart<DrawingsPart>();
                part.WorksheetDrawing = new Xdr.WorksheetDrawing("""
                    <xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">
                      <xdr:twoCellAnchor>
                        <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                        <xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
                        <xdr:sp>
                          <xdr:nvSpPr><xdr:cNvPr id="1" name="Existing shape"/><xdr:cNvSpPr/></xdr:nvSpPr>
                          <xdr:spPr/>
                        </xdr:sp>
                        <xdr:clientData/>
                      </xdr:twoCellAnchor>
                    </xdr:wsDr>
                    """);
                sheet.Worksheet.Append(new Drawing { Id = sheet.GetIdOfPart(part) });
            }
            book.Workbook = new Workbook(new Sheets(new Sheet { Name = SheetName, SheetId = 1, Id = book.GetIdOfPart(sheet) }));
            if (calculationCompleted is { } completed)
                book.Workbook.CalculationProperties = new CalculationProperties { CalculationCompleted = completed };
        }
        output.Position = 0;
        return output;
    }

    private static Cell TextCell(string address, string text) =>
        new(new InlineString(new Text(text))) { CellReference = address, DataType = CellValues.InlineString };

    private static Cell NumberCell(string address, string number) => new(new CellValue(number)) { CellReference = address };
}
