using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesGroupedObjectTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EditsNativeTableGridAndCellsInPlace(bool nested)
    {
        using var source = GroupedSlide(nested);
        var table = Read(source).Single(shape => shape.Table is not null);
        Assert.Equal(nested ? [90u, 91u] : new uint[] { 90 }, table.GroupPath);
        Assert.True(table.Table!.CanEdit);
        Assert.Equal(new(true, false), table.GroupTransform);

        using var saved = Edit(source,
            new("tableText", 0, table.Id, Text: "Native cells", Row: 1, Column: 1),
            new("tableFill", 0, table.Id, Color: "#ABCDEF", Row: 1, Column: 1),
            new("tableBorder", 0, table.Id, Color: "#1234A0", Row: 1, Column: 1),
            new("tableMerge", 0, table.Id, Row: 1, Column: 1, Columns: 2),
            new("tableInsertRow", 0, table.Id, Row: 1),
            new("tableRowHeight", 0, table.Id, Height: 42, Row: 2),
            new("tableColumnWidth", 0, table.Id, Width: 55, Column: 0));
        var updated = Read(saved).Single(shape => shape.Id == table.Id);
        Assert.Equal((135d, 102d), (updated.Width, updated.Height));
        Assert.Equal(table.GroupMatrix, updated.GroupMatrix);
        Assert.Equal(table.GroupPath, updated.GroupPath);
        Assert.Contains(new BrowserSlideTableCell(1, 1, 2, "Native cells", "#abcdef", "#1234a0"),
            updated.Table!.Rows[2].Cells);

        using var before = Open(source);
        using var after = Open(saved, validate: true);
        var originalSlide = Slide(before);
        var savedSlide = Slide(after);
        var originalFrame = Assert.Single(originalSlide.Descendants<P.GraphicFrame>());
        var savedFrame = Assert.Single(savedSlide.Descendants<P.GraphicFrame>());
        var native = Assert.Single(savedFrame.Descendants<A.Table>());
        var row = native.Elements<A.TableRow>().Last();
        Assert.Equal(533_400, row.Height!.Value);
        Assert.Equal("Native cells", Assert.Single(row.Descendants<A.Text>()).Text);
        Assert.Equal(2, row.Elements<A.TableCell>().ElementAt(1).GridSpan!.Value);
        Assert.True(row.Elements<A.TableCell>().Last().HorizontalMerge!.Value);
        savedFrame.Parent!.ReplaceChild(originalFrame.CloneNode(true), savedFrame);
        Assert.True(XNode.DeepEquals(XElement.Parse(originalSlide.OuterXml), XElement.Parse(savedSlide.OuterXml)));

        Assert.Throws<InvalidDataException>(() => Edit(saved, new BrowserSlideEdit("tableDelete", 0, table.Id)));
        Assert.Throws<InvalidDataException>(() => Edit(saved, new BrowserSlideEdit("bringForward", 0, table.Id)));
    }

    [Fact]
    public void MovesAndResizesGroupedShapeAndPictureInSlideCoordinates()
    {
        using var source = GroupedSlide(nested: true);
        var shapes = Read(source);
        var shape = shapes.Single(item => item.GroupPath is not null && item.Drawing?.Geometry == "rect");
        var picture = shapes.Single(item => item.Drawing?.Image is not null);
        var table = shapes.Single(item => item.Table is not null);
        Assert.Equal(new(true, true), shape.GroupTransform);
        Assert.Equal(new(true, true), picture.GroupTransform);

        using var saved = Edit(source,
            new("transform", 0, shape.Id, X: shape.X + 12, Y: shape.Y + 8, Width: 50, Height: 36),
            new("transform", 0, picture.Id, X: picture.X + 12, Y: picture.Y + 8, Width: 40),
            new("transform", 0, table.Id, X: table.X + 12, Y: table.Y + 8));
        foreach (var original in new[] { shape, picture, table })
        {
            var updated = Read(saved).Single(item => item.Id == original.Id);
            Assert.Equal(original.X + 12, updated.X, 8);
            Assert.Equal(original.Y + 8, updated.Y, 8);
            Assert.Equal(original.GroupMatrix, updated.GroupMatrix);
            Assert.Equal(original.GroupPath, updated.GroupPath);
        }

        using var before = Open(source);
        using var after = Open(saved, validate: true);
        var originalSlide = Slide(before);
        var savedSlide = Slide(after);
        var originalShape = Assert.Single(originalSlide.Descendants<P.GroupShape>().Last().Elements<P.Shape>());
        var savedShape = Assert.Single(savedSlide.Descendants<P.GroupShape>().Last().Elements<P.Shape>());
        var transform = savedShape.ShapeProperties!.Transform2D!;
        Assert.Equal(50 * 12_700, transform.Extents!.Cx!.Value);
        Assert.Equal(36 * 12_700, transform.Extents.Cy!.Value);
        Assert.Equal(originalShape.ShapeProperties!.Transform2D!.Rotation!.Value, transform.Rotation!.Value);
        var originalPicture = Assert.Single(originalSlide.Descendants<P.Picture>());
        var savedPicture = Assert.Single(savedSlide.Descendants<P.Picture>());
        Assert.Equal(40 * 12_700, savedPicture.ShapeProperties!.Transform2D!.Extents!.Cx!.Value);
        var originalFrame = Assert.Single(originalSlide.Descendants<P.GraphicFrame>());
        var savedFrame = Assert.Single(savedSlide.Descendants<P.GraphicFrame>());
        Assert.True(XNode.DeepEquals(XElement.Parse(originalFrame.Graphic!.OuterXml),
            XElement.Parse(savedFrame.Graphic!.OuterXml)));

        savedShape.ShapeProperties.Transform2D = (A.Transform2D)originalShape.ShapeProperties.Transform2D.CloneNode(true);
        savedPicture.ShapeProperties.Transform2D = (A.Transform2D)originalPicture.ShapeProperties!.Transform2D!.CloneNode(true);
        savedFrame.Transform = (P.Transform)originalFrame.Transform!.CloneNode(true);
        Assert.True(XNode.DeepEquals(XElement.Parse(originalSlide.OuterXml), XElement.Parse(savedSlide.OuterXml)));
        Assert.Throws<InvalidDataException>(() => Edit(saved, new BrowserSlideEdit("deleteObject", 0, shape.Id)));
        Assert.Throws<InvalidDataException>(() => Edit(saved, new BrowserSlideEdit("transform", 0, table.Id, Width: 200)));
    }

    [Theory]
    [InlineData("selection lock", true)]
    [InlineData("frame lock", true)]
    [InlineData("duplicate table ID", false)]
    [InlineData("duplicate group ID", false)]
    [InlineData("hidden group", false)]
    [InlineData("invalid group transform", false)]
    public void ProtectsLockedOrAmbiguousGroupedTables(string restriction, bool visible)
    {
        int id = 0;
        using var source = GroupedSlide(nested: true, (outer, inner, frame, shape, _) =>
        {
            id = (int)frame.NonVisualGraphicFrameProperties!.NonVisualDrawingProperties!.Id!.Value;
            switch (restriction)
            {
                case "selection lock":
                    outer.NonVisualGroupShapeProperties!.NonVisualGroupShapeDrawingProperties!
                        .GroupShapeLocks = new A.GroupShapeLocks { NoSelection = true };
                    break;
                case "frame lock":
                    frame.NonVisualGraphicFrameProperties.NonVisualGraphicFrameDrawingProperties!
                        .GraphicFrameLocks = new A.GraphicFrameLocks { NoDrilldown = true };
                    break;
                case "duplicate table ID":
                    shape.NonVisualShapeProperties!.NonVisualDrawingProperties!.Id = (uint)id;
                    break;
                case "duplicate group ID":
                    inner.NonVisualGroupShapeProperties!.NonVisualDrawingProperties!.Id = 90;
                    break;
                case "hidden group":
                    outer.NonVisualGroupShapeProperties!.NonVisualDrawingProperties!.Hidden = true;
                    break;
                case "invalid group transform":
                    inner.GroupShapeProperties!.TransformGroup!.ChildExtents!.Cx = 0;
                    break;
            }
        });
        var table = Read(source).SingleOrDefault(shape => shape.Table is not null);
        if (visible)
        {
            Assert.False(table!.Table!.CanEdit);
            Assert.Null(table.GroupTransform);
        }
        else
            Assert.Null(table);
        Assert.Throws<InvalidDataException>(() => Edit(source, new BrowserSlideEdit("tableFill", 0, id, Color: "#1234AB")));
        Assert.Throws<InvalidDataException>(() => Edit(source, new BrowserSlideEdit("tableText", 0, id, Text: "Rejected")));
        Assert.Throws<InvalidDataException>(() => Edit(source, new BrowserSlideEdit("transform", 0, id, X: 0)));
    }

    [Fact]
    public void ProtectsGroupedGeometryLocksWhileAllowingPermittedMoves()
    {
        using var source = GroupedSlide(nested: true, (outer, _, _, shape, picture) =>
        {
            outer.NonVisualGroupShapeProperties!.NonVisualGroupShapeDrawingProperties!
                .GroupShapeLocks = new A.GroupShapeLocks { NoResize = true };
            shape.NonVisualShapeProperties!.NonVisualShapeDrawingProperties!.ShapeLocks = new A.ShapeLocks { NoMove = true };
            picture.NonVisualPictureProperties!.NonVisualPictureDrawingProperties!
                .PictureLocks = new A.PictureLocks { NoChangeAspect = true };
        });
        var shapes = Read(source);
        var shape = shapes.Single(item => item.GroupPath is not null && item.Drawing?.Geometry == "rect");
        var picture = shapes.Single(item => item.Drawing?.Image is not null);
        Assert.Null(shape.GroupTransform);
        Assert.Equal(new(true, false), picture.GroupTransform);
        Assert.Throws<InvalidDataException>(() => Edit(source, new BrowserSlideEdit("transform", 0, shape.Id, X: shape.X + 1)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new BrowserSlideEdit("transform", 0, picture.Id, Width: 40)));
        using var moved = Edit(source, new BrowserSlideEdit("transform", 0, picture.Id, X: picture.X + 12));
        Assert.Equal(picture.X + 12, Read(moved).Single(item => item.Id == picture.Id).X, 8);
    }

    private static BrowserShape[] Read(Stream input)
    {
        input.Position = 0;
        return Assert.Single(BrowserSlides.Read(input).Slides).Shapes;
    }

    private static MemoryStream Edit(Stream input, params BrowserSlideEdit[] edits)
    {
        using var current = new MemoryStream();
        input.Position = 0;
        input.CopyTo(current);
        foreach (var edit in edits)
        {
            current.Position = 0;
            using var next = BrowserSlides.Author(current, edit);
            current.SetLength(0);
            next.CopyTo(current);
        }
        return new MemoryStream(current.ToArray());
    }

    private static PresentationDocument Open(Stream stream, bool validate = false)
    {
        stream.Position = 0;
        var document = PresentationDocument.Open(stream, false);
        if (validate)
            Assert.Empty(new OpenXmlValidator().Validate(document));
        return document;
    }

    private static P.Slide Slide(PresentationDocument document) =>
        Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!;

    private static MemoryStream GroupedSlide(bool nested,
        Action<P.GroupShape, P.GroupShape, P.GraphicFrame, P.Shape, P.Picture>? configure = null)
    {
        using var template = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var authored = Edit(template,
            new("tableInsert", 0, Rows: 2, Columns: 3, Width: 120, Height: 60),
            new("insertShape", 0, Type: "rect", Width: 24, Height: 18));
        var stream = new MemoryStream();
        authored.CopyTo(stream);
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, true))
        {
            var slide = Slide(document);
            var tree = slide.CommonSlideData!.ShapeTree!;
            var frame = Assert.Single(tree.Elements<P.GraphicFrame>());
            var shape = tree.Elements<P.Shape>().Last();
            shape.ShapeProperties!.Transform2D!.Rotation = 5_400_000;
            var picture = Assert.Single(tree.Elements<P.Picture>());
            var outer = new P.GroupShape("""
                <p:grpSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvGrpSpPr><p:cNvPr id="90" name="Outer"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                  <p:grpSpPr><a:xfrm rot="5400000" flipH="1">
                    <a:off x="1270000" y="1270000"/><a:ext cx="3810000" cy="2540000"/>
                    <a:chOff x="127000" y="254000"/><a:chExt cx="1905000" cy="2540000"/>
                  </a:xfrm></p:grpSpPr>
                  <p:grpSp>
                    <p:nvGrpSpPr><p:cNvPr id="91" name="Inner"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                    <p:grpSpPr><a:xfrm flipV="1">
                      <a:off x="381000" y="508000"/><a:ext cx="762000" cy="508000"/>
                      <a:chOff x="63500" y="127000"/><a:chExt cx="762000" cy="254000"/>
                    </a:xfrm></p:grpSpPr>
                  </p:grpSp>
                </p:grpSp>
                """);
            var inner = Assert.Single(outer.Elements<P.GroupShape>());
            if (!nested)
                inner.Remove();
            var group = nested ? inner : outer;
            frame.Remove();
            shape.Remove();
            picture.Remove();
            group.Append(frame, shape, picture);
            configure?.Invoke(outer, inner, frame, shape, picture);
            tree.Append(outer);
            slide.Save();
        }
        return stream;
    }
}
