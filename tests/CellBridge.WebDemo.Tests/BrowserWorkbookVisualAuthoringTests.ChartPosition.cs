using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed partial class BrowserWorkbookVisualAuthoringTests
{
    [Theory]
    [InlineData("D3:I15", 3, 2, 9, 15)]
    [InlineData("DW9998:DX10000", 126, 9997, 128, 10000)]
    public void PositionsChartAtInclusiveGridBoundariesAndPreservesWorkbookParts(string range,
        int fromColumn, int fromRow, int toColumn, int toRow)
    {
        using var source = CreateWorkbook(withShape: true);
        using var first = BrowserWorkbook.Author(source, new("addChart", SheetName, "A1:B4", Name: "Sales", Type: "line"));
        using var book = BrowserWorkbook.Author(first, new("addChart", SheetName, "A1:C4", Name: "Costs", Type: "column"));
        string drawingPath;
        using (var document = SpreadsheetDocument.Open(book, true))
        {
            var drawing = document.WorkbookPart!.WorksheetParts.Single().DrawingsPart!;
            drawingPath = drawing.Uri.OriginalString.TrimStart('/');
            var anchor = drawing.WorksheetDrawing!.Elements<Xdr.TwoCellAnchor>().ElementAt(1);
            anchor.EditAs = Xdr.EditAsValues.OneCell;
            anchor.FromMarker!.ColumnOffset!.Text = "19050";
            anchor.ToMarker!.RowOffset!.Text = "28575";
            var part = drawing.ChartParts.First();
            var title = part.ChartSpace!.GetFirstChild<C.Chart>()!.Title!.ChartText!;
            if (fromColumn == 3)
                title.RichText!.Descendants<A.Text>().Single().Text = " Sales ";
            else
            {
                title.RichText!.Remove();
                title.StringLiteral = new C.StringLiteral(new C.PointCount { Val = 1 },
                    new C.StringPoint(new C.NumericValue(" Sales ")) { Index = 0 });
            }
            part.ChartSpace.Append(new C.ShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "123456" })));
        }

        var original = book.ToArray();
        book.Position = 0;
        using var positioned = BrowserWorkbook.Author(book, new("positionChart", SheetName, range, Name: " sALeS "));

        Assert.Equal(original, book.ToArray());
        var originalParts = ReadParts(book);
        var positionedParts = ReadParts(positioned);
        Assert.Equal(originalParts.Keys.Order(), positionedParts.Keys.Order());
        foreach (var (path, bytes) in originalParts.Where(pair => pair.Key != drawingPath))
            Assert.Equal(bytes, positionedParts[path]);

        var before = XElement.Load(new MemoryStream(originalParts[drawingPath]));
        var after = XElement.Load(new MemoryStream(positionedParts[drawingPath]));
        var drawingNamespace = after.Name.Namespace;
        var anchorBefore = before.Elements().ElementAt(1);
        var anchorAfter = after.Elements().ElementAt(1);
        Assert.Equal([fromColumn, 0, fromRow, 0],
            anchorAfter.Element(drawingNamespace + "from")!.Elements().Select(element => (int)element));
        Assert.Equal([toColumn, 0, toRow, 0],
            anchorAfter.Element(drawingNamespace + "to")!.Elements().Select(element => (int)element));
        anchorAfter.Element(drawingNamespace + "from")!.ReplaceWith(anchorBefore.Element(drawingNamespace + "from")!);
        anchorAfter.Element(drawingNamespace + "to")!.ReplaceWith(anchorBefore.Element(drawingNamespace + "to")!);
        Assert.True(XNode.DeepEquals(before, after));

        positioned.Position = 0;
        var chart = BrowserWorkbook.Read(positioned)[0].Charts![0];
        Assert.Equal(new(fromRow, fromColumn, 0, 0), chart.Start);
        Assert.Equal(new(toRow, toColumn, 0, 0), chart.End);
        Assert.Equal(new double?[] { 5, null, 9 }, Assert.Single(chart.Saved!.Series).Values);
        Assert.Equal("#123456", chart.Background);
        positioned.Position = 0;
        using var reopened = SpreadsheetDocument.Open(positioned, false);
        AssertValid(reopened);
    }

    [Theory]
    [InlineData("D3:D15")]
    [InlineData("D3:I4")]
    [InlineData("D3:I10001")]
    [InlineData("DX3:DY15")]
    [InlineData("I15:D3")]
    [InlineData("D0:I15")]
    [InlineData("D3:I15 A1")]
    public void RejectsInvalidChartPositionRangesWithoutMutatingSource(string range)
    {
        using var source = CreateWorkbook();
        using var chart = BrowserWorkbook.Author(source, new("addChart", SheetName, "A1:B4", Name: "Sales", Type: "line"));
        RejectChartPosition(chart, range);
    }

    [Theory]
    [InlineData("hidden chart")]
    [InlineData("locked selection")]
    [InlineData("locked move")]
    [InlineData("locked resize")]
    [InlineData("chart protection")]
    [InlineData("drawing protection")]
    [InlineData("hidden sheet")]
    [InlineData("linked title")]
    [InlineData("duplicate title")]
    [InlineData("shared chart reference")]
    [InlineData("shared chart part")]
    [InlineData("one-cell anchor")]
    [InlineData("duplicate marker")]
    [InlineData("backwards marker")]
    [InlineData("invalid offset")]
    public void RejectsUnsafeChartTargetsWithoutMutatingSource(string scenario)
    {
        using var source = CreateWorkbook();
        using var first = BrowserWorkbook.Author(source, new("addChart", SheetName, "A1:B4", Name: "Sales", Type: "line"));
        using var book = BrowserWorkbook.Author(first, new("addChart", SheetName, "A1:C4", Name: "Costs", Type: "column"));
        using (var document = SpreadsheetDocument.Open(book, true))
        {
            var workbook = document.WorkbookPart!;
            var sheet = workbook.WorksheetParts.Single();
            var drawing = sheet.DrawingsPart!;
            var anchor = drawing.WorksheetDrawing!.Elements<Xdr.TwoCellAnchor>().First();
            var frame = anchor.GetFirstChild<Xdr.GraphicFrame>()!;
            var drawingProperties = frame.NonVisualGraphicFrameProperties!;
            var chart = drawing.ChartParts.First();
            var title = chart.ChartSpace!.GetFirstChild<C.Chart>()!.Title!.ChartText!;
            switch (scenario)
            {
                case "hidden chart":
                    drawingProperties.NonVisualDrawingProperties!.Hidden = true;
                    break;
                case "locked selection":
                case "locked move":
                case "locked resize":
                    drawingProperties.NonVisualGraphicFrameDrawingProperties!.GraphicFrameLocks = new A.GraphicFrameLocks
                    {
                        NoSelection = scenario == "locked selection",
                        NoMove = scenario == "locked move",
                        NoResize = scenario == "locked resize"
                    };
                    break;
                case "chart protection":
                    chart.ChartSpace.AddChild(new C.Protection(new C.ChartObject { Val = true }));
                    break;
                case "drawing protection":
                    sheet.Worksheet!.AddChild(new SheetProtection { Objects = true });
                    break;
                case "hidden sheet":
                    workbook.Workbook!.Sheets!.Elements<Sheet>().Single().State = SheetStateValues.Hidden;
                    break;
                case "linked title":
                    title.RichText!.Remove();
                    title.StringReference = new C.StringReference(new C.Formula("A1"),
                        new C.StringCache(new C.PointCount { Val = 1 },
                            new C.StringPoint(new C.NumericValue("Sales")) { Index = 0 }));
                    break;
                case "duplicate title":
                    drawing.ChartParts.Last().ChartSpace!.Descendants<A.Text>().First().Text = " sALES ";
                    break;
                case "shared chart reference":
                    drawing.WorksheetDrawing.Append(anchor.CloneNode(true));
                    break;
                case "shared chart part":
                    var other = workbook.AddNewPart<WorksheetPart>();
                    other.Worksheet = new Worksheet(new SheetData());
                    var otherDrawing = other.AddNewPart<DrawingsPart>();
                    otherDrawing.WorksheetDrawing = new Xdr.WorksheetDrawing();
                    otherDrawing.AddPart(chart);
                    break;
                case "one-cell anchor":
                    anchor.InsertAfterSelf(new Xdr.OneCellAnchor(anchor.FromMarker!.CloneNode(true),
                        new Xdr.Extent { Cx = 100000, Cy = 100000 }, frame.CloneNode(true), new Xdr.ClientData()));
                    anchor.Remove();
                    break;
                case "duplicate marker":
                    anchor.InsertAfter(anchor.FromMarker!.CloneNode(true), anchor.FromMarker);
                    break;
                case "backwards marker":
                    anchor.ToMarker!.ColumnId!.Text = "0";
                    break;
                case "invalid offset":
                    anchor.FromMarker!.RowOffset!.Text = "-1";
                    break;
            }
        }

        RejectChartPosition(book, "D3:I15");
    }

    private static void RejectChartPosition(MemoryStream book, string range)
    {
        var original = book.ToArray();
        book.Position = 0;
        Assert.Throws<InvalidDataException>(() =>
            BrowserWorkbook.Author(book, new("positionChart", SheetName, range, Name: "Sales")));
        Assert.Equal(original, book.ToArray());
    }

    private static Dictionary<string, byte[]> ReadParts(MemoryStream workbook)
    {
        workbook.Position = 0;
        using var zip = new ZipArchive(workbook, ZipArchiveMode.Read, leaveOpen: true);
        return zip.Entries.ToDictionary(entry => entry.FullName, entry =>
        {
            using var source = entry.Open();
            using var bytes = new MemoryStream();
            source.CopyTo(bytes);
            return bytes.ToArray();
        });
    }
}
