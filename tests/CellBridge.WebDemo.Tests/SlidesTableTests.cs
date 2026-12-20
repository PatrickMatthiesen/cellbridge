using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesTableTests
{
    private const string MediumStyle2Accent1 = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";

    [Theory]
    [InlineData(true, false, "#a6b3bf", "#a6b3bf", "#d2d9df")]
    [InlineData(false, true, "#a6b3bf", "#d2d9df", "#a6b3bf")]
    [InlineData(true, true, "#a6b3bf", "#a6b3bf", "#a6b3bf")]
    [InlineData(false, false, "#d2d9df", "#d2d9df", "#d2d9df")]
    public void ProjectsThemeColorsForHeadingsAndBandedBodyCells(bool bandRows, bool bandColumns,
        string oddRowOddColumn, string oddRowEvenColumn, string evenRowOddColumn)
    {
        using var source = StyledTable(new A.TableProperties(new A.TableStyleId { Text = MediumStyle2Accent1 })
        {
            FirstRow = true, LastRow = true, FirstColumn = true, LastColumn = true,
            BandRow = bandRows, BandColumn = bandColumns
        });
        var original = source.ToArray();
        using var validated = OpenValidated(source);
        source.Position = 0;
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        Assert.False(slide.HasUnsupportedContent);
        var rows = Assert.Single(slide.Shapes, shape => shape.Table is not null).Table!.Rows;
        Assert.All(new[] { rows[0].Cells[2], rows[3].Cells[2], rows[1].Cells[0], rows[1].Cells[3] }, cell =>
        {
            Assert.Equal(("#204060", "#faf1e8", "#faf1e8", true), (cell.Fill, cell.Border, cell.TextColor, cell.Bold));
        });
        Assert.Equal(oddRowOddColumn, rows[1].Cells[1].Fill);
        Assert.Equal(oddRowEvenColumn, rows[1].Cells[2].Fill);
        Assert.Equal(evenRowOddColumn, rows[2].Cells[1].Fill);
        Assert.Equal(("#d2d9df", "#172635", null), (rows[2].Cells[2].Fill, rows[2].Cells[2].TextColor, rows[2].Cells[2].Bold));
        Assert.Equal(original, source.ToArray());
    }

    [Theory]
    [InlineData(MediumStyle2Accent1, false)]
    [InlineData("{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}", true)]
    [InlineData("invalid-style-id", true)]
    [InlineData(null, true)]
    public void PreservesDirectOverridesAndReportsUnsupportedTableStyles(string? styleId, bool unsupported)
    {
        var properties = styleId is null ? new A.TableProperties(new A.TableStyle
        {
            StyleId = MediumStyle2Accent1, StyleName = "Inline style"
        }) : new A.TableProperties(new A.TableStyleId { Text = styleId });
        properties.FirstRow = true;
        using var source = StyledTable(properties, table =>
        {
            var headers = table.Elements<A.TableRow>().First().Elements<A.TableCell>().ToArray();
            headers[0].TableCellProperties = new A.TableCellProperties(
                new A.LeftBorderLineProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "345678" })),
                new A.RightBorderLineProperties(new A.NoFill()),
                new A.SolidFill(new A.RgbColorModelHex { Val = "ABCDEF" }));
            headers[0].TextBody = new A.TextBody(new A.BodyProperties(),
                new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties(
                        new A.SolidFill(new A.RgbColorModelHex { Val = "010203" }))),
                    new A.Run(new A.RunProperties { Bold = false }, new A.Text("Plain")),
                    new A.Break(),
                    new A.Run(new A.Text("Heading"))),
                new A.Paragraph(new A.Run(new A.Text("More"))));
            headers[1].TableCellProperties = new A.TableCellProperties(new A.NoFill());
        });
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        Assert.Equal(unsupported, slide.HasUnsupportedContent);
        var rows = Assert.Single(slide.Shapes, shape => shape.Table is not null).Table!.Rows;
        var header = rows[0].Cells[0];
        var grid = unsupported ? null : "#faf1e8";
        Assert.Equal("Plain\nHeading\nMore", header.Text);
        Assert.Equal("#abcdef", header.Fill);
        Assert.Equal("#345678", header.Border);
        Assert.Equal(new[] { "#345678", "#00000000", grid, grid }, header.BorderColors);
        Assert.Equal(new BrowserSlideTableTextRun[]
        {
            new(0, 5, "#010203", unsupported ? null : false),
            new(6, 7, "#010203", null)
        }, header.TextRuns);
        Assert.Equal("#00000000", rows[0].Cells[1].Fill);
        Assert.Equal(unsupported ? null : "#204060", rows[0].Cells[2].Fill);
        Assert.Equal(unsupported ? null : "#faf1e8", rows[0].Cells[2].TextColor);
        Assert.Equal(unsupported ? null : "#d2d9df", rows[1].Cells[2].Fill);
    }

    private static MemoryStream StyledTable(A.TableProperties properties, Action<A.Table>? configure = null)
    {
        using var template = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        using var inserted = Edit(template, new("tableInsert", 0, Rows: 4, Columns: 4));
        var source = new MemoryStream();
        source.Write(inserted.ToArray());
        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var part = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            var table = NativeTable(part);
            table.TableProperties = properties;
            configure?.Invoke(table);

            var master = part.SlideLayoutPart!.SlideMasterPart!;
            var scheme = master.ThemePart!.Theme!.ThemeElements!.ColorScheme!;
            scheme.Accent2Color = new A.Accent2Color(new A.RgbColorModelHex { Val = "204060" });
            scheme.Dark1Color = new A.Dark1Color(new A.RgbColorModelHex { Val = "172635" });
            scheme.Light1Color = new A.Light1Color(new A.RgbColorModelHex { Val = "FAF1E8" });
            master.SlideMaster!.ColorMap!.Accent1 = A.ColorSchemeIndexValues.Accent2;
        }
        source.Position = 0;
        return source;
    }

    [Fact]
    public void AuthorsAndReopensAStyledNativeTable()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var inserted = Edit(source, new("tableInsert", 0, X: 24, Y: 48, Width: 240, Height: 60, Rows: 2, Columns: 3));
        var shape = TableShape(inserted);
        Assert.Equal((24d, 48d, 240d, 60d), (shape.X, shape.Y, shape.Width, shape.Height));
        Assert.True(shape.Table!.CanEdit);
        Assert.Equal([80d, 80d, 80d], shape.Table.Columns);
        Assert.All(shape.Table.Rows, row => Assert.Equal(30, row.Height));

        using var text = Edit(inserted, new("tableText", 0, shape.Id, Text: "Sales 📊\r\nQ4", Row: 1, Column: 2));
        using var styled = Apply(text,
            new("tableFill", 0, shape.Id, Color: "#ABCDEF", Row: 1, Column: 2),
            new("tableBorder", 0, shape.Id, Color: "#1234A0", Row: 1, Column: 2),
            new("tableRowHeight", 0, shape.Id, Height: 42, Row: 1),
            new("tableColumnWidth", 0, shape.Id, Width: 95, Column: 2));
        var reopened = TableShape(styled);
        Assert.Equal(shape.Id, reopened.Id);
        Assert.Equal((255d, 72d), (reopened.Width, reopened.Height));
        Assert.Equal([80d, 80d, 95d], reopened.Table!.Columns);
        Assert.Equal(42, reopened.Table.Rows[1].Height);
        Assert.Equal(new BrowserSlideTableCell(2, 1, 1, "Sales 📊\nQ4", "#abcdef", "#1234a0"),
            reopened.Table.Rows[1].Cells[2]);

        using (var document = OpenValidated(styled))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            SlidesTestDeck.AssertOriginalSlide(slide, "Original title");
            var cell = NativeTable(slide).Elements<A.TableRow>().Last().Elements<A.TableCell>().Last();
            Assert.Equal(["Sales 📊", "Q4"], cell.Descendants<A.Text>().Select(text => text.Text));
            Assert.Equal(5, cell.Descendants<A.RgbColorModelHex>().Count());
        }

        using var deleted = Edit(styled, new("tableDelete", 0, shape.Id));
        Assert.DoesNotContain(Assert.Single(BrowserSlides.Read(deleted).Slides).Shapes, item => item.Table is not null);
        using var afterDelete = OpenValidated(deleted);
        SlidesTestDeck.AssertOriginalSlide(Assert.Single(SlidesTestDeck.OrderedSlides(afterDelete)), "Original title");
    }

    [Fact]
    public void WritesPowerPointMergeFlagsAndRestoresUnderlyingCellsOnSplit()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var inserted = Edit(source, new("tableInsert", 0, Rows: 3, Columns: 3));
        var id = TableShape(inserted).Id;
        using var merged = Apply(inserted,
            new("tableText", 0, id, Text: "Top left"),
            new("tableText", 0, id, Text: "Bottom right", Row: 1, Column: 1),
            new("tableMerge", 0, id, Rows: 2, Columns: 2));

        var rows = TableShape(merged).Table!.Rows;
        Assert.Equal([0, 2], rows[0].Cells.Select(cell => cell.Column));
        Assert.Equal([2], rows[1].Cells.Select(cell => cell.Column));
        Assert.Equal(new BrowserSlideTableCell(0, 2, 2, "Top left\nBottom right", null, null), rows[0].Cells[0]);

        using (var document = OpenValidated(merged))
        {
            var cells = NativeTable(Assert.Single(SlidesTestDeck.OrderedSlides(document)))
                .Elements<A.TableRow>().Select(row => row.Elements<A.TableCell>().ToArray()).ToArray();
            Assert.Equal(2, cells[0][0].RowSpan?.Value);
            Assert.Equal(2, cells[0][0].GridSpan?.Value);
            Assert.Equal(2, cells[0][1].RowSpan?.Value);
            Assert.True(cells[0][1].HorizontalMerge!.Value);
            Assert.Equal(2, cells[1][0].GridSpan?.Value);
            Assert.True(cells[1][0].VerticalMerge!.Value);
            Assert.True(cells[1][1].HorizontalMerge!.Value);
            Assert.True(cells[1][1].VerticalMerge!.Value);
        }

        using var split = Edit(merged, new("tableSplit", 0, id));
        rows = TableShape(split).Table!.Rows;
        Assert.All(rows, row => Assert.Equal([0, 1, 2], row.Cells.Select(cell => cell.Column)));
        Assert.Equal("Top left\nBottom right", rows[0].Cells[0].Text);
        Assert.Empty(rows[1].Cells[1].Text);
        using var validated = OpenValidated(split);
    }

    [Fact]
    public void RowAndColumnEditsPreserveMergedCellWhenAnAnchorIsDeleted()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var inserted = Edit(source, new("tableInsert", 0, Width: 240, Height: 60, Rows: 3, Columns: 3));
        var id = TableShape(inserted).Id;
        using var expanded = Apply(inserted,
            new("tableText", 0, id, Text: "Anchor"),
            new("tableFill", 0, id, Color: "#486480"),
            new("tableText", 0, id, Text: "Independent", Row: 2, Column: 2),
            new("tableMerge", 0, id, Rows: 2, Columns: 2),
            new("tableInsertRow", 0, id, Row: 1),
            new("tableInsertColumn", 0, id, Column: 1),
            new("tableInsertColumn", 0, id, Column: 4));
        var shape = TableShape(expanded);
        Assert.Equal(5, shape.Table!.Columns.Length);
        Assert.Equal(4, shape.Table.Rows.Length);
        Assert.Equal(new BrowserSlideTableCell(0, 3, 3, "Anchor", "#486480", null), shape.Table.Rows[0].Cells[0]);
        Assert.Equal("Independent", shape.Table.Rows[3].Cells[3].Text);

        using var shrunk = Apply(expanded,
            new("tableDeleteRow", 0, id),
            new("tableDeleteColumn", 0, id),
            new("tableDeleteColumn", 0, id, Column: 3));
        shape = TableShape(shrunk);
        Assert.Equal((240d, 60d), (shape.Width, shape.Height));
        Assert.Equal(new BrowserSlideTableCell(0, 2, 2, "Anchor", "#486480", null), shape.Table!.Rows[0].Cells[0]);
        Assert.Equal("Independent", shape.Table.Rows[2].Cells[2].Text);
        using var validated = OpenValidated(shrunk);
    }

    [Fact]
    public void ProjectsExistingNativeTableAndEnforcesItsFrameLock()
    {
        using var source = new MemoryStream();
        source.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!;
            slide.CommonSlideData!.ShapeTree!.Append(new P.GraphicFrame("""
                <p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvGraphicFramePr>
                    <p:cNvPr id="22" name="Existing table"/>
                    <p:cNvGraphicFramePr><a:graphicFrameLocks noSelect="1"/></p:cNvGraphicFramePr>
                    <p:nvPr/>
                  </p:nvGraphicFramePr>
                  <p:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="254000"/></p:xfrm>
                  <a:graphic>
                    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                      <a:tbl>
                        <a:tblGrid><a:gridCol w="508000"/><a:gridCol w="762000"/></a:tblGrid>
                        <a:tr h="254000">
                          <a:tc gridSpan="2">
                            <a:txBody><a:bodyPr/><a:p><a:r><a:t>Existing</a:t></a:r></a:p></a:txBody>
                            <a:tcPr><a:solidFill><a:srgbClr val="1248AB"/></a:solidFill></a:tcPr>
                          </a:tc>
                          <a:tc hMerge="1"/>
                        </a:tr>
                      </a:tbl>
                    </a:graphicData>
                  </a:graphic>
                </p:graphicFrame>
                """));
            slide.Save();
        }

        using var validated = OpenValidated(source);
        var shape = TableShape(source);
        Assert.Equal(22, shape.Id);
        Assert.False(shape.Table!.CanEdit);
        Assert.Equal([40d, 60d], shape.Table.Columns);
        Assert.Equal(new BrowserSlideTableCell(0, 1, 2, "Existing", "#1248ab", null),
            Assert.Single(Assert.Single(shape.Table.Rows).Cells));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("tableText", 0, shape.Id, Text: "Rejected")));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("tableDelete", 0, shape.Id)));
    }

    [Fact]
    public void RejectsInvalidTableBoundsAndCoveredCellEdits()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        Assert.Throws<InvalidDataException>(() => Edit(source, new("tableInsert", 0, Rows: 51, Columns: 50)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("tableInsert", 0, Width: 1, Columns: 2)));
        using var inserted = Edit(source, new("tableInsert", 0, Columns: 2));
        var id = TableShape(inserted).Id;
        Assert.Throws<InvalidDataException>(() => Edit(inserted, new("tableDeleteRow", 0, id)));
        Assert.Throws<InvalidDataException>(() => Edit(inserted, new("tableRowHeight", 0, id, Height: 4_097)));
        Assert.Throws<InvalidDataException>(() => Edit(inserted, new("tableBorder", 0, id, Color: "#FFFF")));
        using var merged = Edit(inserted, new("tableMerge", 0, id, Columns: 2));
        Assert.Throws<InvalidDataException>(() => Edit(merged, new("tableText", 0, id, Column: 1, Text: "Covered")));
        Assert.Throws<InvalidDataException>(() => Edit(merged, new("tableMerge", 0, id, Columns: 2)));
    }

    private static A.Table NativeTable(SlidePart part) =>
        Assert.Single(Assert.Single(part.Slide!.Descendants<P.GraphicFrame>()).Descendants<A.Table>());

    private static PresentationDocument OpenValidated(Stream input)
    {
        // The SDK owns the package but the caller still needs the source stream for later edits.
        input.Position = 0;
        var document = PresentationDocument.Open(input, false);
        Assert.Empty(new OpenXmlValidator().Validate(document));
        return document;
    }

    private static BrowserShape TableShape(Stream input)
    {
        input.Position = 0;
        var slide = Assert.Single(BrowserSlides.Read(input).Slides);
        return Assert.Single(slide.Shapes, shape => shape.Table is not null);
    }

    private static MemoryStream Edit(Stream input, BrowserSlideEdit edit)
    {
        input.Position = 0;
        return BrowserSlides.Author(input, edit);
    }

    private static MemoryStream Apply(Stream input, params BrowserSlideEdit[] edits)
    {
        using var results = new MemoryStream();
        foreach (var edit in edits)
        {
            using var saved = Edit(input, edit);
            results.SetLength(0);
            saved.CopyTo(results);
            input = results;
        }
        return new MemoryStream(results.ToArray());
    }
}
