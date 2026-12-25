using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesLineAuthoringTests
{
    private const int LineId = 10;
    private static readonly XNamespace Presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string NativeOutline = """
        <a:ln w="25400" cap="rnd" cmpd="dbl" algn="in">
          <a:solidFill><a:schemeClr val="accent1"/></a:solidFill>
          <a:custDash><a:ds d="300000" sp="200000"/></a:custDash>
          <a:miter lim="800000"/>
        </a:ln>
        """;
    private const string ThemeOutlineStyle = """
        <p:style>
          <a:lnRef idx="1"><a:schemeClr val="accent2"/></a:lnRef>
          <a:fillRef idx="0"/><a:effectRef idx="0"/><a:fontRef idx="minor"/>
        </p:style>
        """;

    [Theory]
    [InlineData(120, 0, 144, 0)]
    [InlineData(0, 120, 0, 144)]
    public void MovesResizesAndCopiesNativeLineShapes(double width, double height, double newWidth, double newHeight)
    {
        using var source = NativeLine(width, height);
        var before = Project(source, LineId);
        var originalDrawing = Assert.IsType<BrowserSlideDrawing>(before.Drawing);
        Assert.Equal((width, height), (before.Width, before.Height));
        Assert.True(originalDrawing.CanCopyLine);
        Assert.True(originalDrawing.CanEditLineStyle);

        using var moved = Edit(source, new("moveObjects", 0, Positions:
            [new(LineId, 20, 40), new(SlidesTestDeck.TextShapeId, 50, 60)]));
        Assert.Equal((20d, 40d), (Project(moved, LineId).X, Project(moved, LineId).Y));
        using var resized = Edit(moved, new("transform", 0, LineId, Width: newWidth, Height: newHeight));
        using var copied = Edit(resized, new("copyObject", 0, LineId, X: 60, Y: 80));
        var copy = Read(copied).Slides[0].Shapes[^1];
        var copiedDrawing = Assert.IsType<BrowserSlideDrawing>(copy.Drawing);
        Assert.NotEqual(LineId, copy.Id);
        Assert.Equal((60d, 80d, newWidth, newHeight), (copy.X, copy.Y, copy.Width, copy.Height));
        Assert.Equal(originalDrawing.Stroke, copiedDrawing.Stroke);
        Assert.Equal(originalDrawing.CustomDash, copiedDrawing.CustomDash);
        Assert.True(copiedDrawing.CanEditLineStyle);

        using var document = OpenValidated(copied);
        var shapes = Tree(document).Elements<P.Shape>().Select(shape => XElement.Parse(shape.OuterXml)).ToArray();
        XNamespace presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
        foreach (var id in new[] { LineId, copy.Id })
        {
            var native = Assert.Single(shapes, shape => (int?)shape.Descendants(presentation + "cNvPr").Single().Attribute("id") == id);
            Assert.Equal("line", (string?)native.Descendants(drawing + "prstGeom").Single().Attribute("prst"));
            var extent = native.Descendants(drawing + "ext").Single();
            Assert.Equal((newWidth * 12700, newHeight * 12700), ((double)extent.Attribute("cx")!, (double)extent.Attribute("cy")!));
        }
    }

    [Fact]
    public void WritesLineStyleAndRecolorsWithoutLosingArrowDimensionsOrTransforms()
    {
        using var source = NativeLine(120, 0);
        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>(
            """{"kind":"lineStyle","slide":0,"shape":10,"lineStyle":{"width":2.5,"dash":"solid","head":"none","tail":"stealth"}}""",
            JsonSerializerOptions.Web)!;
        using var styled = Edit(source, edit);
        using var unchanged = Edit(styled, edit);
        Assert.Equal(styled.ToArray(), unchanged.ToArray());
        using var colored = Edit(styled, new("shapeOutline", 0, LineId, Color: "#336699"));
        var line = Project(colored, LineId).Drawing!;
        Assert.Equal(2.5, line.StrokeWidth);
        Assert.Equal("#336699", line.Stroke);
        Assert.Equal(("solid", "none", "stealth"), (line.Dash, line.Head, line.Tail));
        Assert.Null(line.CustomDash);
        Assert.True(line.FlipHorizontal);
        Assert.Equal(10, line.Rotation);

        using var document = OpenValidated(colored);
        var native = XElement.Parse(Tree(document).Elements<P.Shape>().Last().OuterXml);
        XNamespace drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var outline = Assert.Single(native.Descendants(drawing + "ln"));
        Assert.Equal(31750, (int)outline.Attribute("w")!);
        Assert.Equal("rnd", (string?)outline.Attribute("cap"));
        Assert.Equal("lg", (string?)outline.Element(drawing + "headEnd")?.Attribute("w"));
        Assert.Equal("sm", (string?)outline.Element(drawing + "tailEnd")?.Attribute("len"));
    }

    [Theory]
    [InlineData("line", 90, 0)]
    [InlineData("lineArrow", 0, 90)]
    [InlineData("lineDoubleArrow", 90, 0)]
    public void InsertsAxisAlignedNativeConnectorsAndEditsTheirStroke(string type, double width, double height)
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var inserted = Edit(source, new("insertShape", 0, Type: type, Width: width, Height: height));
        var shape = Read(inserted).Slides[0].Shapes[^1];
        var originalDrawing = Assert.IsType<BrowserSlideDrawing>(shape.Drawing);
        Assert.Equal((width, height), (shape.Width, shape.Height));
        Assert.True(originalDrawing.CanEditLineStyle);
        using var recolored = Edit(inserted, new("shapeOutline", 0, shape.Id, Color: "#123456"));
        using var styled = Edit(recolored, new("lineStyle", 0, shape.Id, LineStyle: new(Dash: "dash")));
        var drawing = Project(styled, shape.Id).Drawing!;
        Assert.Equal(("#123456", "dash"), (drawing.Stroke, drawing.Dash));
        Assert.Equal((originalDrawing.Head, originalDrawing.Tail), (drawing.Head, drawing.Tail));
        using var document = OpenValidated(styled);
        Assert.Single(Tree(document).Elements<P.ConnectionShape>());
    }

    [Theory]
    [InlineData("rect")]
    [InlineData("ellipse")]
    [InlineData("hexagon")]
    public void EditsImportedPresetOutlinesAndPreservesShapeAndTextMarkup(string preset)
    {
        var shape = PresetShape(preset);
        using var source = Deck(tree => tree.Append(shape));
        var before = Project(source, LineId).Drawing!;
        Assert.True(before.CanEditLineStyle);
        Assert.True(before.CanRotate);
        Assert.False(before.CanCopyLine);
        Assert.Equal("#4f81bd", before.Stroke);
        Assert.NotNull(before.CustomDash);

        var edit = new BrowserSlideEdit("lineStyle", 0, LineId, LineStyle: new(Width: 3.25, Dash: "dashDot"));
        using var styled = Edit(source, edit);
        var after = Project(styled, LineId).Drawing!;
        Assert.True(after.CanEditLineStyle);
        Assert.Equal((3.25, "dashDot", before.Stroke), (after.StrokeWidth, after.Dash, after.Stroke));
        Assert.Null(after.CustomDash);

        using var unchanged = Edit(styled, edit);
        Assert.Equal(styled.ToArray(), unchanged.ToArray());
        using var document = OpenValidated(styled);
        var actual = XElement.Parse(Tree(document).Elements<P.Shape>().Last().OuterXml);
        var expected = XElement.Parse(shape.OuterXml);
        var line = expected.Element(Presentation + "spPr")!.Element(Drawing + "ln")!;
        line.SetAttributeValue("w", "41275");
        line.Element(Drawing + "custDash")!.ReplaceWith(new XElement(Drawing + "prstDash", new XAttribute("val", "dashDot")));
        Assert.True(XNode.DeepEquals(expected, actual));
    }

    [Fact]
    public void AddsLocalOutlineStyleWithoutReplacingInheritedColorOrWidth()
    {
        using var source = Deck(tree => tree.Append(PresetShape(outline: "", style: ThemeOutlineStyle)));
        var before = Project(source, LineId).Drawing!;
        Assert.True(before.CanEditLineStyle);
        Assert.Equal((0.75, "#c0504d"), (before.StrokeWidth, before.Stroke));

        using var styled = Edit(source, new("lineStyle", 0, LineId, LineStyle: new(Dash: "dot")));
        var after = Project(styled, LineId).Drawing!;
        Assert.Equal((before.StrokeWidth, before.Stroke, "dot"), (after.StrokeWidth, after.Stroke, after.Dash));
        using var document = OpenValidated(styled);
        var actual = XElement.Parse(Tree(document).Elements<P.Shape>().Last().OuterXml);
        Assert.Equal(new[] { "xfrm", "prstGeom", "solidFill", "ln", "effectLst" },
            actual.Element(Presentation + "spPr")!.Elements().Select(element => element.Name.LocalName));
        var native = actual.Element(Presentation + "spPr")!.Element(Drawing + "ln")!;
        Assert.Empty(native.Attributes());
        Assert.Equal(Drawing + "prstDash", Assert.Single(native.Elements()).Name);
    }

    [Fact]
    public void CanRestoreWidthOfAnOutlineSetToZero()
    {
        using var source = Deck(tree => tree.Append(PresetShape()));
        using var hidden = Edit(source, new("lineStyle", 0, LineId, LineStyle: new(Width: 0)));
        Assert.True(Project(hidden, LineId).Drawing!.CanEditLineStyle);
        using var restored = Edit(hidden, new("lineStyle", 0, LineId, LineStyle: new(Width: 2)));
        Assert.Equal(2, Project(restored, LineId).Drawing!.StrokeWidth);
    }

    [Theory]
    [InlineData("rect", "<a:ln><a:noFill/></a:ln>", "")]
    [InlineData("rect", "<a:ln><a:solidFill><a:srgbClr val=\"222222\"><a:alpha val=\"0\"/></a:srgbClr></a:solidFill></a:ln>", "")]
    [InlineData("rect", NativeOutline, "<a:spLocks noSelect=\"1\"/>")]
    [InlineData("rect", NativeOutline, "<a:spLocks noResize=\"1\"/>")]
    [InlineData("rect", NativeOutline + NativeOutline, "")]
    [InlineData("rect", "<a:ln><a:solidFill><a:srgbClr val=\"222222\"/></a:solidFill><a:prstDash val=\"sysDot\"/><a:prstDash val=\"dash\"/></a:ln>", "")]
    [InlineData("bentConnector2", NativeOutline, "")]
    [InlineData("cloud", NativeOutline, "")]
    public void RefusesIneligiblePresetOutlines(string preset, string outline, string locks)
    {
        using var source = Deck(tree => tree.Append(PresetShape(preset, outline, locks, ThemeOutlineStyle)));
        Assert.False(Project(source, LineId).Drawing?.CanEditLineStyle ?? false);
        Assert.Throws<InvalidDataException>(() => Edit(source, new("lineStyle", 0, LineId, LineStyle: new(Width: 3))));
    }

    [Fact]
    public void RefusesGroupedAndDuplicateOutlineTargets()
    {
        using var grouped = Deck(tree =>
        {
            var group = new P.GroupShape("""
                <p:grpSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvGrpSpPr><p:cNvPr id="11" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                  <p:grpSpPr><a:xfrm>
                    <a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/>
                    <a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="1270000"/>
                  </a:xfrm></p:grpSpPr>
                </p:grpSp>
                """);
            group.Append(PresetShape());
            tree.Append(group);
        });
        var edit = new BrowserSlideEdit("lineStyle", 0, LineId, LineStyle: new(Dash: "dot"));
        Assert.False(Project(grouped, LineId).Drawing!.CanEditLineStyle);
        Assert.Throws<InvalidDataException>(() => Edit(grouped, edit));

        using var duplicate = Deck(tree => tree.Append(PresetShape(), PresetShape()));
        Assert.DoesNotContain(Read(duplicate).Slides[0].Shapes, shape => shape.Id == LineId);
        Assert.Throws<InvalidDataException>(() => Edit(duplicate, edit));
    }

    [Theory]
    [InlineData("arrow", null)]
    [InlineData(null, "none")]
    public void ReservesArrowheadEditsForStraightLines(string? head, string? tail)
    {
        using var source = Deck(tree => tree.Append(PresetShape()));
        Assert.True(Project(source, LineId).Drawing!.CanEditLineStyle);
        Assert.Throws<InvalidDataException>(() => Edit(source, new("lineStyle", 0, LineId,
            LineStyle: new(Width: 3, Head: head, Tail: tail))));
    }

    [Fact]
    public void CanEditAnUnpaintedStraightLineWithoutAddingPaint()
    {
        using var source = Deck(tree => tree.Append(PresetShape("line", "<a:ln><a:noFill/></a:ln>")));
        Assert.True(Project(source, LineId).Drawing!.CanEditLineStyle);
        using var styled = Edit(source, new("lineStyle", 0, LineId, LineStyle: new(Width: 3, Head: "triangle")));
        var after = Project(styled, LineId).Drawing!;
        Assert.Equal(3, after.StrokeWidth);
        Assert.Equal("triangle", after.Head);
        Assert.Null(after.Stroke);
    }

    [Fact]
    public void RejectsDegenerateLinesAndKeepsPositiveDimensionsForOtherObjects()
    {
        using var source = NativeLine(120, 0);
        Assert.Throws<InvalidDataException>(() => Edit(source, new("insertShape", 0, Type: "line", Width: 0, Height: 0)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("insertShape", 0, Type: "line", Width: 90, Height: -0.00001)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("transform", 0, LineId, Width: 0)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("insertShape", 0, Type: "rect", Width: 90, Height: 0)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("transform", 0, SlidesTestDeck.TextShapeId, Height: 0)));
    }

    [Fact]
    public void AspectLockAllowsAFlatLineToGetLongerOnItsOriginalAxis()
    {
        using var source = NativeLine(120, 0, lockAspect: true);
        using var resized = Edit(source, new("transform", 0, LineId, Width: 144));
        Assert.Equal(144, Project(resized, LineId).Width);
        Assert.Throws<InvalidDataException>(() => Edit(source, new("transform", 0, LineId, Height: 20)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("transform", 0, LineId, Width: 0, Height: 120)));
    }

    [Theory]
    [InlineData("straightConnector1", true)]
    [InlineData("bentConnector2", false)]
    public void AttachedAndBentConnectorsKeepTheirEditingRestrictions(string preset, bool attached)
    {
        using var source = Deck(tree => tree.Append(new P.ConnectionShape($$"""
            <p:cxnSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:nvCxnSpPr><p:cNvPr id="{{LineId}}" name="Connector"/>
                <p:cNvCxnSpPr>{{(attached ? """<a:stCxn id="7" idx="0"/>""" : "")}}</p:cNvCxnSpPr><p:nvPr/>
              </p:nvCxnSpPr>
              <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12700" cy="12700"/></a:xfrm>
                <a:prstGeom prst="{{preset}}"><a:avLst/></a:prstGeom>
                <a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>
              </p:spPr>
            </p:cxnSp>
            """)));
        var drawing = Project(source, LineId).Drawing!;
        Assert.False(drawing.CanEditLineStyle);
        Assert.False(drawing.CanCopyLine);
        Assert.Throws<InvalidDataException>(() => Edit(source, new("lineStyle", 0, LineId, LineStyle: new(Width: 3))));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("shapeOutline", 0, LineId, Color: "#abcdef")));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("transform", 0, LineId, X: 10)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("copyObject", 0, LineId)));
    }

    [Fact]
    public void RejectsInvalidLineStylePatches()
    {
        using var source = NativeLine(0, 120);
        Assert.Throws<InvalidDataException>(() => Edit(source, new("lineStyle", 0, LineId, LineStyle: new())));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("lineStyle", 0, LineId, LineStyle: new(Width: double.NaN))));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("lineStyle", 0, LineId, LineStyle: new(Width: 1585))));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("lineStyle", 0, LineId, LineStyle: new(Dash: "other"))));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("lineStyle", 0, LineId, LineStyle: new(Head: "other"))));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("lineStyle", 0, LineId, X: 10, LineStyle: new(Width: 3))));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("lineStyle", 0, SlidesTestDeck.TextShapeId,
            LineStyle: new(Width: 3))));
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserSlideEdit>(
            """{"kind":"lineStyle","slide":0,"shape":10,"lineStyle":{"width":"3"}}""", JsonSerializerOptions.Web));
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserSlideEdit>(
            """{"kind":"lineStyle","slide":0,"shape":10,"lineStyle":{"widht":3}}""", JsonSerializerOptions.Web));
    }

    private static MemoryStream NativeLine(double width, double height, bool lockAspect = false) =>
        Deck(tree => tree.Append(new P.Shape(FormattableString.Invariant($$"""
            <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:nvSpPr><p:cNvPr id="{{LineId}}" name="Horizontal or vertical line"/>
                <p:cNvSpPr>{{(lockAspect ? """<a:spLocks noChangeAspect="1"/>""" : "")}}</p:cNvSpPr><p:nvPr/>
              </p:nvSpPr>
              <p:spPr>
                <a:xfrm rot="600000" flipH="1">
                  <a:off x="152400" y="304800"/><a:ext cx="{{width * 12700}}" cy="{{height * 12700}}"/>
                </a:xfrm>
                <a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:noFill/>
                <a:ln w="12700" cap="rnd">
                  <a:solidFill><a:srgbClr val="222222"/></a:solidFill>
                  <a:custDash><a:ds d="300000" sp="200000"/></a:custDash>
                  <a:headEnd type="triangle" w="lg"/><a:tailEnd type="oval" len="sm"/>
                </a:ln>
              </p:spPr>
            </p:sp>
            """))));

    private static P.Shape PresetShape(string preset = "rect", string outline = NativeOutline, string locks = "",
        string style = "") => new($$"""
        <p:sp xmlns:p="{{Presentation}}" xmlns:a="{{Drawing}}">
          <p:nvSpPr><p:cNvPr id="{{LineId}}" name="Imported shape"/><p:cNvSpPr>{{locks}}</p:cNvSpPr><p:nvPr/></p:nvSpPr>
          <p:spPr>
            <a:xfrm rot="600000" flipH="1"><a:off x="127000" y="254000"/><a:ext cx="1270000" cy="635000"/></a:xfrm>
            <a:prstGeom prst="{{preset}}"><a:avLst/></a:prstGeom>
            <a:solidFill><a:srgbClr val="F8F8F8"/></a:solidFill>
            {{outline}}
            <a:effectLst/>
          </p:spPr>
          {{style}}
          <p:txBody>
            <a:bodyPr/><a:lstStyle/><a:p>
              <a:r><a:rPr b="1"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:rPr><a:t>First</a:t></a:r>
              <a:r><a:rPr i="1"><a:solidFill><a:srgbClr val="223344"/></a:solidFill></a:rPr><a:t>Second</a:t></a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        """);

    private static MemoryStream Deck(Action<P.ShapeTree> configure)
    {
        var stream = new MemoryStream();
        stream.Write(SlidesTestDeck.CreateWithContent());
        stream.Position = 0;
        using var document = PresentationDocument.Open(stream, true);
        configure(Tree(document));
        return stream;
    }

    private static P.ShapeTree Tree(PresentationDocument document) =>
        Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.CommonSlideData!.ShapeTree!;

    private static BrowserShape Project(MemoryStream stream, int id) =>
        Assert.Single(Read(stream).Slides[0].Shapes, shape => shape.Id == id);

    private static BrowserDeck Read(MemoryStream stream)
    {
        stream.Position = 0;
        return BrowserSlides.Read(stream);
    }

    private static MemoryStream Edit(MemoryStream stream, BrowserSlideEdit edit)
    {
        stream.Position = 0;
        return BrowserSlides.Author(stream, edit);
    }

    private static PresentationDocument OpenValidated(MemoryStream stream)
    {
        stream.Position = 0;
        var document = PresentationDocument.Open(stream, false);
        Assert.Empty(new OpenXmlValidator().Validate(document));
        return document;
    }
}
