using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookVisualShiftTests
{
    private const string SheetName = "Data O'Brien";

    [Fact]
    public void ShiftsChartRangesCachesAnchorsAndValueRulesTogether()
    {
        using var source = CreateWorkbook();
        using var chart = Author(source, new("addChart", SheetName, "A1:C4", Type: "column", Name: "Results"));
        using var comparison = Author(chart, new("addRule", SheetName, "B2:C4", Type: "comparison",
            Operator: "greaterThan", Value: 6, Color: "#ABCDEF"));
        using var scale = Author(comparison, new("addRule", SheetName, "A2:A4", Type: "colorScale"));
        using var bar = Author(scale, new("addRule", SheetName, "C3", Type: "dataBar"));
        using var insertedRow = Author(bar, new("insertRow", SheetName, "A3"));
        using var insertedColumn = Author(insertedRow, new("insertColumn", SheetName, "B1"));

        AssertVisuals(insertedColumn, ["C2:D5", "A2:A5", "D4"],
            ["'Data O''Brien'!$C$1", "'Data O''Brien'!$A$2:$A$5", "'Data O''Brien'!$C$2:$C$5",
             "'Data O''Brien'!$D$1", "'Data O''Brien'!$A$2:$A$5", "'Data O''Brien'!$D$2:$D$5"],
            ["Jan", "", "Feb", "Mar"], [5, null, 7, 9], [4, null, 6, 8], (0, 5), (14, 11));

        using var deletedRow = Author(insertedColumn, new("deleteRow", SheetName, "A4"));
        using var deletedColumn = Author(deletedRow, new("deleteColumn", SheetName, "B1"));
        AssertVisuals(deletedColumn, ["B2:C4", "A2:A4"],
            ["'Data O''Brien'!$B$1", "'Data O''Brien'!$A$2:$A$4", "'Data O''Brien'!$B$2:$B$4",
             "'Data O''Brien'!$C$1", "'Data O''Brien'!$A$2:$A$4", "'Data O''Brien'!$C$2:$C$4"],
            ["Jan", "", "Mar"], [5, null, 9], [4, null, 8], (0, 4), (13, 10));

        static void AssertVisuals(MemoryStream output, string[] ruleRanges, string[] formulas, string[] labels,
            double?[] first, double?[] second, (int, int) from, (int, int) to)
        {
            output.Position = 0;
            var projection = Assert.Single(BrowserWorkbook.Read(output));
            var chart = Assert.Single(projection.Charts!);
            Assert.Equal(labels, chart.Labels);
            Assert.Equal(first, chart.Series[0].Values);
            Assert.Equal(second, chart.Series[1].Values);
            Assert.Equal(labels, chart.Saved!.Labels);
            Assert.Equal(first, chart.Saved.Series[0].Values);
            Assert.Equal(second, chart.Saved.Series[1].Values);
            Assert.Equal(from, (chart.Start.Row, chart.Start.Column));
            Assert.Equal(to, (chart.End.Row, chart.End.Column));

            output.Position = 0;
            using var native = SpreadsheetDocument.Open(output, false);
            var sheet = Assert.Single(native.WorkbookPart!.WorksheetParts);
            var rules = sheet.Worksheet!.Elements<ConditionalFormatting>().ToArray();
            Assert.Equal(ruleRanges, rules.Select(rule => rule.SequenceOfReferences!.InnerText));
            Assert.Equal("6", Assert.Single(rules[0].Descendants<Formula>()).Text);
            Assert.Equal(1, Assert.Single(rules[0].Elements<ConditionalFormattingRule>()).Priority!.Value);
            var chartPart = Assert.Single(sheet.DrawingsPart!.ChartParts);
            Assert.Equal(formulas, chartPart.ChartSpace!.Descendants<C.Formula>().Select(formula => formula.Text));
            AssertValid(native);
        }
    }

    [Theory]
    [InlineData("line")]
    [InlineData("pie")]
    public void MovesChartAndItsSinglePointSourceWhenAddingRowsBeforeIt(string kind)
    {
        using var source = CreateWorkbook();
        using var chart = Author(source, new("addChart", SheetName, "A1:B2", Type: kind, Name: "January"));
        chart.Position = 0;
        using (var document = SpreadsheetDocument.Open(chart, true))
        {
            var original = document.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts.Single();
            foreach (var overlay in original.ChartSpace!.Descendants<C.Overlay>().ToArray())
                overlay.Remove();
        }
        using var shifted = Author(chart, new("insertRow", SheetName, "A1"));
        var model = Assert.Single(BrowserWorkbook.Read(shifted)[0].Charts!);
        Assert.Equal(kind, model.Kind);
        Assert.Equal(1, model.Start.Row);
        Assert.Equal(["Jan"], model.Labels);
        Assert.Equal(new double?[] { 5 }, Assert.Single(model.Series).Values);
        shifted.Position = 0;
        using var native = SpreadsheetDocument.Open(shifted, false);
        var sheet = Assert.Single(native.WorkbookPart!.WorksheetParts);
        var part = Assert.Single(sheet.DrawingsPart!.ChartParts);
        Assert.Equal(["'Data O''Brien'!$B$2", "'Data O''Brien'!$A$3:$A$3", "'Data O''Brien'!$B$3:$B$3"],
            part.ChartSpace!.Descendants<C.Formula>().Select(formula => formula.Text));
        AssertValid(native);
    }

    [Theory]
    [InlineData("deleteRow", "A1")]
    [InlineData("deleteRow", "A2")]
    [InlineData("deleteColumn", "A1")]
    [InlineData("deleteColumn", "B1")]
    public void RejectsDeletingRequiredChartSourcesAndPreservesInput(string kind, string range)
    {
        using var source = CreateWorkbook();
        using var chart = Author(source, new("addChart", SheetName, "A1:B2", Type: "pie"));
        var before = chart.ToArray();

        var error = Assert.Throws<InvalidDataException>(() => Author(chart, new(kind, SheetName, range)));

        Assert.Contains("removes a chart source", error.Message);
        Assert.Equal(before, chart.ToArray());
    }

    [Fact]
    public void RejectsFormulaBasedConditionalFormatting()
    {
        using var source = CreateWorkbook();
        using var rule = Author(source, new("addRule", SheetName, "B2:B4", Type: "comparison",
            Operator: "equal", Value: 6, Color: "#ABCDEF"));
        using (var native = SpreadsheetDocument.Open(rule, true))
        {
            var sheet = Assert.Single(native.WorkbookPart!.WorksheetParts);
            Assert.Single(sheet.Worksheet!.Descendants<Formula>()).Text = "$C2";
        }

        Assert.Throws<InvalidDataException>(() => Author(rule, new("insertColumn", SheetName, "B1")));
    }

    [Fact]
    public void RejectsUnrecognizedDrawingAnchors()
    {
        using var source = CreateWorkbook();
        using var chart = Author(source, new("addChart", SheetName, "A1:B4", Type: "line"));
        using (var native = SpreadsheetDocument.Open(chart, true))
        {
            var sheet = Assert.Single(native.WorkbookPart!.WorksheetParts);
            var anchor = Assert.Single(sheet.DrawingsPart!.WorksheetDrawing!.Elements<Xdr.TwoCellAnchor>());
            anchor.EditAs = Xdr.EditAsValues.Absolute;
            AssertValid(native);
        }

        Assert.Throws<InvalidDataException>(() => Author(chart, new("insertRow", SheetName, "A2")));
    }

    private static MemoryStream Author(MemoryStream source, BrowserWorkbookEdit edit)
    {
        source.Position = 0;
        return BrowserWorkbook.Author(source, edit);
    }

    private static MemoryStream CreateWorkbook()
    {
        var output = new MemoryStream();
        using (var native = SpreadsheetDocument.Create(output, SpreadsheetDocumentType.Workbook))
        {
            var book = native.AddWorkbookPart();
            var sheet = book.AddNewPart<WorksheetPart>();
            sheet.Worksheet = new Worksheet(new SheetData(
                new Row(Text("A1", "Month"), Text("B1", "Sales"), Text("C1", "Cost")) { RowIndex = 1 },
                new Row(Text("A2", "Jan"), Number("B2", "5"), Number("C2", "4")) { RowIndex = 2 },
                new Row(Text("A3", "Feb"), Number("B3", "7"), Number("C3", "6")) { RowIndex = 3 },
                new Row(Text("A4", "Mar"), Number("B4", "9"), Number("C4", "8")) { RowIndex = 4 }));
            book.Workbook = new Workbook(new Sheets(new Sheet { Name = SheetName, SheetId = 1, Id = book.GetIdOfPart(sheet) }));
        }
        return output;

        static Cell Text(string address, string value) =>
            new(new InlineString(new Text(value))) { CellReference = address, DataType = CellValues.InlineString };
        static Cell Number(string address, string value) => new(new CellValue(value)) { CellReference = address };
    }

    private static void AssertValid(SpreadsheetDocument document) =>
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document)
            .Select(error => $"{error.Path?.XPath}: {error.Description}"));
}
