using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;

namespace CellBridge.WebDemo.Tests;

public sealed partial class SlidesTableTests
{
    [Fact]
    public void FillsAndCopiesSelectedNativeCellsWhilePreservingCoveredCellData()
    {
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        using var inserted = Edit(source, new("tableInsert", 0, Rows: 3, Columns: 4));
        var id = TableShape(inserted).Id;
        using var merged = Apply(inserted,
            new("tableText", 0, id, Text: "Sales\nQ4", Row: 1, Column: 1),
            new("tableFill", 0, id, Color: "#012345", Row: 2, Column: 2),
            new("tableMerge", 0, id, Row: 1, Column: 1, Rows: 2, Columns: 2));
        Assert.Throws<InvalidDataException>(() => Edit(merged,
            new("tableFill", 0, id, Color: "#FF7700", Row: 1, Columns: 2)));
        using var filled = Edit(merged, new("tableFill", 0, id, Color: "#FF7700", Row: 1, Rows: 2, Columns: 3));
        var table = TableShape(filled).Table!;
        Assert.True(table.CanCopy);
        Assert.Equal("#ff7700", table.Rows[1].Cells[0].Fill);
        Assert.Equal("#ff7700", table.Rows[1].Cells[1].Fill);
        Assert.Equal("#ff7700", table.Rows[2].Cells[0].Fill);
        Assert.NotEqual("#ff7700", table.Rows[0].Cells[0].Fill);
        Assert.NotEqual("#ff7700", table.Rows[1].Cells.Single(cell => cell.Column == 3).Fill);

        using var copied = Edit(filled, new("copyObject", 0, id));
        using var document = OpenValidated(copied);
        var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
        var tables = slide.Slide!.Descendants<A.Table>().ToArray();
        Assert.Equal(2, tables.Length);
        Assert.Equal(tables[0].OuterXml, tables[1].OuterXml);
        var covered = tables[1].Elements<A.TableRow>().Last().Elements<A.TableCell>().ElementAt(2);
        Assert.Equal("012345", covered.TableCellProperties!.GetFirstChild<A.SolidFill>()!
            .GetFirstChild<A.RgbColorModelHex>()!.Val!.Value);
    }

    [Fact]
    public void RejectsRangeFillWhenItWouldReplaceUnsupportedCellPaint()
    {
        using var source = StyledTable(new A.TableProperties(), table =>
        {
            var cell = table.Elements<A.TableRow>().First().Elements<A.TableCell>().ElementAt(1);
            cell.TableCellProperties = new A.TableCellProperties(new A.GradientFill());
        });
        var shape = TableShape(source);
        Assert.True(shape.Table!.Rows[0].Cells[1].FillReadOnly);
        Assert.Throws<InvalidDataException>(() => Edit(source,
            new("tableFill", 0, shape.Id, Color: "#FF7700", Columns: 2)));
    }
}
