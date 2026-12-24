using System.Globalization;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed partial class BrowserWorkbookVisualAuthoringTests
{
    [Fact]
    public void EditsAnUntitledHorizontalBarWithSeparateSourceRanges()
    {
        using var workbook = CreateStationChart();
        var original = Assert.Single(BrowserWorkbook.Read(workbook)[0].Charts!);
        Assert.NotNull(original.Id);
        Assert.Null(original.Title);
        Assert.Equal("bar", original.Kind);
        Assert.True(original.ReverseCategories);
        Assert.Equal(new(25, 7, 0, 0), original.Start);
        Assert.Equal(new(36, 13, 56, 5), original.End);
        Assert.Equal(new("Stations", "A7:A10"), original.CategorySource);
        Assert.Equal(new("Stations", "J7:J10"), original.Series[0].Source);
        Assert.Equal(new("Stations", "D7:D10"), original.Series[1].Source);
        Assert.Equal(["Foundry", "Loomhouse", "Kiln", "Bench hall"], original.Labels);

        var before = ReadParts(workbook);
        workbook.Position = 0;
        using var edited = BrowserWorkbook.Author(workbook, new("updateChart", SheetName, "", Chart: new(
            original.Id!, Title: "Station capacity", Legend: false, CategorySource: new("Stations", "B7:B10"),
            Series: [new(0, "#cc8811", new("Stations", "E7:E10"))])));
        var chart = Assert.Single(BrowserWorkbook.Read(edited)[0].Charts!);
        Assert.Equal(original.Id, chart.Id);
        Assert.Equal("Station capacity", chart.Title);
        Assert.False(chart.Legend);
        Assert.Equal(["F", "L", "K", "B"], chart.Labels);
        Assert.Equal("Planned load", chart.Series[0].Name);
        Assert.Equal("#CC8811", chart.Series[0].Color);
        Assert.Equal(new("Stations", "E7:E10"), chart.Series[0].Source);
        Assert.Equal(new double?[] { 70, 71, 72, 73 }, chart.Series[0].Values);
        Assert.Equal(chart.Series[0].Values, chart.Saved!.Series[0].Values);
        Assert.Equal(original.Series[1], chart.Series[1] with { Values = original.Series[1].Values });
        Assert.Equal(original.Series[1].Values, chart.Series[1].Values);

        var after = ReadParts(edited);
        Assert.Equal(before.Keys.Order(), after.Keys.Order());
        var changed = Assert.Single(before.Keys, path => !before[path].SequenceEqual(after[path]));
        Assert.Contains("/charts/", changed);
        var oldXml = XElement.Load(new MemoryStream(before[changed]));
        var newXml = XElement.Load(new MemoryStream(after[changed]));
        var ns = oldXml.Name.Namespace;
        Assert.True(XNode.DeepEquals(oldXml.Descendants(ns + "catAx").Single(), newXml.Descendants(ns + "catAx").Single()));
        Assert.True(XNode.DeepEquals(oldXml.Descendants(ns + "valAx").Single(), newXml.Descendants(ns + "valAx").Single()));
        Assert.Equal(["'Stations'!$B$7:$B$10", "'Stations'!$E$7:$E$10", "'Stations'!$B$7:$B$10", "Stations!$D$7:$D$10"],
            newXml.Descendants(ns + "f").Select(element => element.Value));

        edited.Position = 0;
        using (var document = SpreadsheetDocument.Open(edited, false))
            AssertValid(document);
        edited.Position = 0;
        using var untitled = BrowserWorkbook.Author(edited,
            new("updateChart", SheetName, "", Chart: new(chart.Id!, Title: "", Legend: true)));
        var noTitle = Assert.Single(BrowserWorkbook.Read(untitled)[0].Charts!);
        Assert.Null(noTitle.Title);
        Assert.True(noTitle.Legend);
        untitled.Position = 0;
        using (var document = SpreadsheetDocument.Open(untitled, false))
            AssertValid(document);
        untitled.Position = 0;
        using var moved = BrowserWorkbook.Author(untitled, new("positionChart", SheetName, "I27:O38", Chart: new(chart.Id!)));
        var positioned = Assert.Single(BrowserWorkbook.Read(moved)[0].Charts!);
        Assert.Equal(chart.Id, positioned.Id);
        Assert.Equal(new(26, 8, 0, 0), positioned.Start);
        Assert.Equal(new(38, 15, 0, 0), positioned.End);
        moved.Position = 0;
        using var deleted = BrowserWorkbook.Author(moved, new("deleteChart", SheetName, "", Chart: new(chart.Id!)));
        Assert.Null(BrowserWorkbook.Read(deleted)[0].Charts);
    }

    [Fact]
    public void ResolvesDuplicateTitlesOnlyByChartIdentifier()
    {
        using var source = CreateWorkbook();
        using var first = BrowserWorkbook.Author(source, new("addChart", SheetName, "A1:B4", Name: "One", Type: "bar"));
        using var both = BrowserWorkbook.Author(first, new("addChart", SheetName, "A1:B4", Name: "Two", Type: "bar"));
        var originals = BrowserWorkbook.Read(both)[0].Charts!;
        Assert.All(originals, chart => Assert.NotNull(chart.Id));
        Assert.NotEqual(originals[0].Id, originals[1].Id);
        both.Position = 0;
        using var duplicate = BrowserWorkbook.Author(both,
            new("updateChart", SheetName, "", Chart: new(originals[1].Id!, Title: "One")));
        duplicate.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Author(duplicate, new("deleteChart", SheetName, "", Name: "One")));
        duplicate.Position = 0;
        using var remaining = BrowserWorkbook.Author(duplicate,
            new("deleteChart", SheetName, "", Chart: new(originals[0].Id!)));
        Assert.Equal(originals[1].Id, Assert.Single(BrowserWorkbook.Read(remaining)[0].Charts!).Id);
        remaining.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Author(remaining,
            new("updateChart", SheetName, "", Chart: new(originals[0].Id!, Title: "Missing"))));
    }

    [Theory]
    [InlineData("duplicate frame")]
    [InlineData("shared relationship")]
    [InlineData("shared part")]
    [InlineData("stacked bars")]
    public void GuardsUnsafeChartsEvenWhenAnIdentifierIsAlreadyKnown(string scenario)
    {
        using var workbook = CreateStationChart();
        var id = Assert.Single(BrowserWorkbook.Read(workbook)[0].Charts!).Id!;
        workbook.Position = 0;
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            var book = document.WorkbookPart!;
            var drawing = book.WorksheetParts.Single(part => part.DrawingsPart is not null).DrawingsPart!;
            var anchor = Assert.Single(drawing.WorksheetDrawing!.Elements<Xdr.TwoCellAnchor>());
            if (scenario == "stacked bars")
                drawing.ChartParts.Single().ChartSpace!.Descendants<C.BarGrouping>().Single().Val = C.BarGroupingValues.Stacked;
            else if (scenario == "shared part")
            {
                var otherSheet = book.WorksheetParts.Single(part => part.DrawingsPart is null);
                var otherDrawing = otherSheet.AddNewPart<DrawingsPart>();
                otherDrawing.WorksheetDrawing = new Xdr.WorksheetDrawing();
                otherDrawing.AddPart(drawing.ChartParts.Single());
            }
            else if (scenario == "shared relationship")
            {
                var clone = (Xdr.TwoCellAnchor)anchor.CloneNode(true);
                clone.Descendants<Xdr.NonVisualDrawingProperties>().Single().Id = 9;
                drawing.WorksheetDrawing.Append(clone);
            }
            else
            {
                var existing = anchor.Descendants<Xdr.NonVisualDrawingProperties>().Single();
                var other = (Xdr.TwoCellAnchor)anchor.CloneNode(true);
                var frame = other.GetFirstChild<Xdr.GraphicFrame>()!;
                frame.Remove();
                other.InsertBefore(new Xdr.Shape(new Xdr.NonVisualShapeProperties(
                    new Xdr.NonVisualDrawingProperties { Id = existing.Id!.Value, Name = "Duplicate" },
                    new Xdr.NonVisualShapeDrawingProperties()), new Xdr.ShapeProperties()), other.GetFirstChild<Xdr.ClientData>());
                drawing.WorksheetDrawing.Append(other);
            }
        }

        var before = workbook.ToArray();
        var commands = new BrowserWorkbookEdit[]
        {
            new("updateChart", SheetName, "", Chart: new(id, Legend: false)),
            new("positionChart", SheetName, "I27:O38", Chart: new(id)),
            new("deleteChart", SheetName, "", Chart: new(id))
        };
        foreach (var command in commands)
        {
            workbook.Position = 0;
            Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Author(workbook, command));
            Assert.Equal(before, workbook.ToArray());
        }
        workbook.Position = 0;
        var charts = BrowserWorkbook.Read(workbook)[0].Charts;
        if (scenario == "stacked bars")
            Assert.Null(charts);
        else
        {
            Assert.NotEmpty(charts!);
            Assert.All(charts!, chart => Assert.Null(chart.Id));
        }
    }

    [Fact]
    public void RejectsInvalidSourceAndColorEditsWithoutChangingTheWorkbook()
    {
        using var workbook = CreateStationChart();
        var id = Assert.Single(BrowserWorkbook.Read(workbook)[0].Charts!).Id!;
        var before = workbook.ToArray();
        var attempts = new BrowserChartSeriesEdit?[][]
        {
            [new(0, Source: new("Stations", "E7:E9"))],
            [new(0, Source: new("Stations", "A7:A10"))],
            [new(0, Source: new("Missing sheet", "E7:E10"))],
            [new(0, Source: new("Stations", "D7:E10"))],
            [new(0, "red")],
            [new(0, "#111111"), new(0, "#222222")]
        };
        foreach (var attempt in attempts)
        {
            workbook.Position = 0;
            Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Author(workbook,
                new("updateChart", SheetName, "", Chart: new(id, Title: "Failure", Series: attempt))));
            Assert.Equal(before, workbook.ToArray());
        }
    }

    private static MemoryStream CreateStationChart()
    {
        string[] labels = ["Foundry", "Loomhouse", "Kiln", "Bench hall"];
        string[] shortLabels = ["F", "L", "K", "B"];
        var data = new SheetData(new Row(TextCell("A1", "Station"), TextCell("B1", "Planned load"),
            TextCell("C1", "Available")) { RowIndex = 1 });
        for (var index = 0; index < labels.Length; index++)
        {
            var number = (index + 2).ToString(CultureInfo.InvariantCulture);
            data.Append(new Row(TextCell("A" + number, labels[index]), NumberCell("B" + number, "101"),
                NumberCell("C" + number, "110")) { RowIndex = (uint)(index + 2) });
        }
        using var source = CreateWorkbook(data: data);
        var workbook = BrowserWorkbook.Author(source, new("addChart", SheetName, "A1:C5", Type: "bar"));
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            var book = document.WorkbookPart!;
            var drawing = book.WorksheetParts.Single().DrawingsPart!;
            var anchor = drawing.WorksheetDrawing!.Elements<Xdr.TwoCellAnchor>().Single();
            anchor.FromMarker!.ColumnId!.Text = "7";
            anchor.FromMarker.RowId!.Text = "25";
            anchor.ToMarker!.ColumnId!.Text = "13";
            anchor.ToMarker.ColumnOffset!.Text = "533400";
            anchor.ToMarker.RowId!.Text = "36";
            anchor.ToMarker.RowOffset!.Text = "47625";

            var stations = book.AddNewPart<WorksheetPart>();
            var stationData = new SheetData();
            for (var index = 0; index < labels.Length; index++)
            {
                var number = (index + 7).ToString(CultureInfo.InvariantCulture);
                stationData.Append(new Row(TextCell("A" + number, labels[index]), TextCell("B" + number, shortLabels[index]),
                    NumberCell("D" + number, "110"), NumberCell("E" + number, (70 + index).ToString(CultureInfo.InvariantCulture)),
                    NumberCell("J" + number, "101")) { RowIndex = (uint)(index + 7) });
            }
            stations.Worksheet = new Worksheet(stationData);
            book.Workbook!.Sheets!.Append(new Sheet { Name = "Stations", SheetId = 2, Id = book.GetIdOfPart(stations) });

            var native = drawing.ChartParts.Single().ChartSpace!;
            native.Descendants<C.Title>().Single().Remove();
            var series = native.Descendants<C.BarChartSeries>().ToArray();
            for (var index = 0; index < series.Length; index++)
            {
                var item = series[index];
                var name = index == 0 ? "Planned load" : "Available";
                var text = item.GetFirstChild<C.SeriesText>()!;
                text.RemoveAllChildren();
                text.Append(new C.NumericValue(name));
                text.InsertAfterSelf(new C.ChartShapeProperties(new A.SolidFill(
                    new A.RgbColorModelHex { Val = index == 0 ? "087F78" : "A7BDD2" })));
                var formulas = item.Descendants<C.Formula>().ToArray();
                formulas[0].Text = "Stations!$A$7:$A$10";
                formulas[1].Text = index == 0 ? "Stations!$J$7:$J$10" : "Stations!$D$7:$D$10";
            }
        }
        workbook.Position = 0;
        return workbook;
    }
}
