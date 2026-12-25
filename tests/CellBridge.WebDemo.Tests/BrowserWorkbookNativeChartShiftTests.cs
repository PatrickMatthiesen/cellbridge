using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookNativeChartShiftTests
{
    private static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    private static readonly string[] Labels = ["Foundry", "Loomhouse", "Kiln", "Bench hall"];

    [Fact]
    public void MovesNativeChartAnchorsAndPreservesOffsetsAndFormatting()
    {
        using var source = CreateNativeChart();
        var (originalDrawing, originalChart) = ReadVisuals(source);
        using var row = Shift(source, "insertRow", "Overview", "B9");
        using var column = Shift(row, "insertColumn", "Overview", "B9");
        var (drawing, chart) = ReadVisuals(column);

        Assert.Equal([8, 0, 26, 0], ReadMarker(drawing, "from"));
        Assert.Equal([14, 533400, 37, 47625], ReadMarker(drawing, "to"));
        foreach (var marker in new[] { "from", "to" })
            drawing.Descendants(Xdr + marker).Single().ReplaceWith(originalDrawing.Descendants(Xdr + marker).Single());
        Assert.True(XNode.DeepEquals(originalDrawing, drawing));
        Assert.True(XNode.DeepEquals(originalChart, chart));
        AssertValid(column);
    }

    [Fact]
    public void RebasesNativeCrossSheetSourcesAndRecalculatesCachesAfterRowAndColumnShifts()
    {
        using var source = CreateNativeChart(staleNumber: true);
        var (originalDrawing, originalChart) = ReadVisuals(source);

        using var row = Shift(source, "insertRow", "Stations", "B9");
        using var column = Shift(row, "insertColumn", "Stations", "B9");
        var (drawing, chart) = ReadVisuals(column);
        Assert.True(XNode.DeepEquals(originalDrawing, drawing));
        Assert.Equal(["Stations!$A$7:$A$11", "Stations!$K$7:$K$11", "Stations!$A$7:$A$11", "Stations!$E$7:$E$11"],
            chart.Descendants(C + "f").Select(node => node.Value));
        Assert.All(chart.Descendants(C + "ptCount"), count => Assert.Equal(5, (int)count.Attribute("val")!));
        Assert.Equal(["0:10", "1:20", "3:30", "4:40"], Points(chart.Descendants(C + "numCache").First()));
        Assert.Equal(["0:5", "1:10", "3:15", "4:20"], Points(chart.Descendants(C + "numCache").Last()));
        Assert.Equal(["0:Foundry", "1:Loomhouse", "2:", "3:Kiln", "4:Bench hall"],
            Points(chart.Descendants(C + "strCache").First()));
        Assert.True(XNode.DeepEquals(WithoutSources(originalChart), WithoutSources(chart)));
        AssertValid(column);

        using var restoredColumn = Shift(column, "deleteColumn", "Stations", "B9");
        using var restoredRow = Shift(restoredColumn, "deleteRow", "Stations", "B9");
        var (_, restored) = ReadVisuals(restoredRow);
        Assert.Equal(["Stations!$A$7:$A$10", "Stations!$J$7:$J$10", "Stations!$A$7:$A$10", "Stations!$D$7:$D$10"],
            restored.Descendants(C + "f").Select(node => node.Value));
        Assert.Equal(["0:10", "1:20", "2:30", "3:40"], Points(restored.Descendants(C + "numCache").First()));
        AssertValid(restoredRow);
    }

    [Theory]
    [InlineData("insertRow", "B9", "extension", "unsupported markup")]
    [InlineData("insertRow", "B9", "protected", "protected")]
    [InlineData("insertRow", "B9", "categories on chart sheet", "mismatched source ranges")]
    [InlineData("insertRow", "B9", "broken lookup", "Stations!J7 with a #REF! error")]
    [InlineData("deleteColumn", "J9", "", "removes a chart source")]
    public void RejectsUnsupportedCrossSheetChartShiftsWithoutChangingInput(string kind, string range,
        string scenario, string message)
    {
        using var source = CreateNativeChart(scenario);
        var original = source.ToArray();
        var error = Assert.Throws<InvalidDataException>(() => Shift(source, kind, "Stations", range));
        Assert.Contains(message, error.Message);
        Assert.Equal(original, source.ToArray());
    }

    private static MemoryStream CreateNativeChart(string scenario = "", bool staleNumber = false)
    {
        using var source = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(source, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            book.Workbook = new Workbook(new Sheets());
            var overview = new SheetData(new Row(TextAt("A1", "Station"), TextAt("B1", "Planned load"),
                TextAt("C1", "Available")) { RowIndex = 1U });
            var stations = new SheetData();
            for (var index = 0; index < Labels.Length; index++)
            {
                var row = index + 2;
                var amount = (index + 1) * 5;
                overview.Append(new Row(TextAt($"A{row}", Labels[index]), NumberAt($"B{row}", amount * 2),
                    NumberAt($"C{row}", amount)) { RowIndex = (uint)row });
                var station = index + 7;
                stations.Append(new Row(TextAt($"A{station}", Labels[index]), NumberAt($"B{station}", amount),
                    FormulaAt($"D{station}", $"B{station}", amount), FormulaAt($"J{station}",
                        scenario == "broken lookup" ? "INDEX(Overview!B2:B5,MATCH(B10,B7:B10,0))" : $"B{station}*2", amount * 2))
                { RowIndex = (uint)station });
            }
            AddSheet(book, "Overview", 1, overview);
            AddSheet(book, "Stations", 2, stations);
        }

        using var chart = Shift(source, "addChart", "Overview", "A1:C5", chartType: "bar");
        chart.Position = 0;
        using (var document = SpreadsheetDocument.Open(chart, true, new OpenSettings { AutoSave = false }))
        {
            var overview = document.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart is not null);
            var drawings = overview.DrawingsPart!;
            var root = ReadXml(drawings);
            var marker = root.Descendants(Xdr + "from").Single();
            marker.Element(Xdr + "col")!.Value = "7";
            marker.Element(Xdr + "row")!.Value = "25";
            marker = root.Descendants(Xdr + "to").Single();
            marker.Element(Xdr + "col")!.Value = "13";
            marker.Element(Xdr + "row")!.Value = "36";
            marker.Element(Xdr + "colOff")!.Value = "533400";
            marker.Element(Xdr + "rowOff")!.Value = "47625";
            root.Descendants(Xdr + "cNvPr").Single().SetAttributeValue("descr", "Planned and available hours");
            WriteXml(drawings, root);

            var part = drawings.ChartParts.Single();
            var content = ReadXml(part);
            content.Descendants(C + "title").Single().Remove();
            for (var index = 0; index < 2; index++)
            {
                var series = content.Descendants(C + "ser").ElementAt(index);
                var title = series.Element(C + "tx")!;
                title.ReplaceNodes(new XElement(C + "v", index == 0 ? "Planned load" : "Available"));
                title.AddAfterSelf(new XElement(C + "spPr", new XElement(A + "solidFill",
                    new XElement(A + "srgbClr", new XAttribute("val", index == 0 ? "087F78" : "A7BDD2")))));
                var category = series.Element(C + "cat")!.Descendants(C + "f").Single();
                category.Value = scenario == "categories on chart sheet" ? "Overview!$A$2:$A$5" : "Stations!$A$7:$A$10";
                series.Element(C + "val")!.Descendants(C + "f").Single().Value =
                    index == 0 ? "Stations!$J$7:$J$10" : "Stations!$D$7:$D$10";
                series.Descendants(C + "formatCode").Single().Value = "0.00";
            }
            if (staleNumber)
                content.Descendants(C + "numCache").First().Descendants(C + "v").First().Value = "999";
            if (scenario == "extension")
                content.Add(new XElement(C + "extLst", new XElement(C + "ext", new XAttribute("uri", "{test}"))));
            if (scenario == "protected")
            {
                overview.Worksheet!.AddChild(new SheetProtection { Objects = true });
                overview.Worksheet.Save();
            }
            WriteXml(part, content);
        }
        return new MemoryStream(chart.ToArray());

        static Cell TextAt(string address, string value) =>
            new(new InlineString(new Text(value))) { CellReference = address, DataType = CellValues.InlineString };
        static Cell NumberAt(string address, int value) => new(new CellValue(value)) { CellReference = address };
        static Cell FormulaAt(string address, string formula, int value) =>
            new(new CellFormula(formula), new CellValue(value)) { CellReference = address };
    }

    private static IEnumerable<string> Points(XElement cache) =>
        cache.Elements(C + "pt").Select(point => $"{(int)point.Attribute("idx")!}:{point.Element(C + "v")!.Value}");

    private static XElement WithoutSources(XElement root)
    {
        var copy = new XElement(root);
        copy.Descendants().Where(node => node.Name == C + "f" || node.Name == C + "ptCount" || node.Name == C + "pt").Remove();
        return copy;
    }

    private static IEnumerable<int> ReadMarker(XElement root, string name) =>
        root.Descendants(Xdr + name).Single().Elements().Select(element => (int)element);

    private static void AddSheet(WorkbookPart book, string name, uint id, SheetData data)
    {
        var part = book.AddNewPart<WorksheetPart>();
        part.Worksheet = new Worksheet(data);
        book.Workbook!.Sheets!.Append(new Sheet { Name = name, SheetId = id, Id = book.GetIdOfPart(part) });
    }

    private static MemoryStream Shift(MemoryStream source, string kind, string sheet, string range, string? chartType = null)
    {
        source.Position = 0;
        return BrowserWorkbook.Author(source, new(kind, sheet, range, Type: chartType));
    }

    private static (XElement Drawing, XElement Chart) ReadVisuals(MemoryStream source)
    {
        source.Position = 0;
        using var document = SpreadsheetDocument.Open(source, false);
        var drawing = document.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart is not null).DrawingsPart!;
        return (ReadXml(drawing), ReadXml(drawing.ChartParts.Single()));
    }

    private static XElement ReadXml(OpenXmlPart part)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        return XElement.Load(stream);
    }

    private static void WriteXml(OpenXmlPart part, XElement root)
    {
        using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
        root.Save(stream, SaveOptions.DisableFormatting);
    }

    private static void AssertValid(MemoryStream source)
    {
        source.Position = 0;
        using var document = SpreadsheetDocument.Open(source, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document)
            .Select(error => $"{error.Part?.Uri} {error.Path?.XPath} {error.Description}"));
    }
}
