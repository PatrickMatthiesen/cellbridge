using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesCornerRadiusTests
{
    private const int ShapeId = 20;
    private static readonly XNamespace DrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main";

    [Fact]
    public void EditsAnInsertedRoundedRectangleAndRescalesItsOutlineOnResize()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var inserted = Edit(source, new("insertShape", 0, Type: "roundRect", X: 10, Y: 15,
            Width: 100, Height: 40, Color: "#abcdef", Text: "Editable corners"));
        var insertedShape = Assert.Single(BrowserSlides.Read(inserted).Slides).Shapes[^1];
        Assert.Equal(16.667, insertedShape.Drawing!.CornerRadius);
        Assert.Null(insertedShape.Drawing.Paths);

        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>(
            $$"""{"kind":"cornerRadius","slide":0,"shape":{{insertedShape.Id}},"cornerRadius":25}""",
            JsonSerializerOptions.Web)!;
        using var saved = Edit(inserted, edit);
        var rounded = ProjectShape(saved, insertedShape.Id);
        Assert.Equal("Editable corners", Assert.Single(rounded.Paragraphs).Text);
        Assert.Equal("#abcdef", rounded.Drawing!.Fill);
        Assert.Equal(25d, rounded.Drawing.CornerRadius);
        Assert.StartsWith("M10 0 L90 0 A10 10", Assert.Single(rounded.Drawing.Paths!).Data);
        using var response = JsonDocument.Parse(JsonSerializer.Serialize(rounded, JsonSerializerOptions.Web));
        Assert.Equal(25, response.RootElement.GetProperty("drawing").GetProperty("cornerRadius").GetDouble());

        var savedSlide = SlideXml(saved, validate: true);
        var guide = Assert.Single(savedSlide.Descendants(DrawingNamespace + "gd"));
        Assert.Equal("adj", (string?)guide.Attribute("name"));
        Assert.Equal("val 25000", (string?)guide.Attribute("fmla"));
        guide.Remove();
        Assert.True(XNode.DeepEquals(SlideXml(inserted), savedSlide));

        using var resized = Edit(saved, new("transform", 0, insertedShape.Id, Width: 20, Height: 80));
        var resizedShape = ProjectShape(resized, insertedShape.Id);
        Assert.Equal((10d, 15d, 20d, 80d), (resizedShape.X, resizedShape.Y, resizedShape.Width, resizedShape.Height));
        Assert.Equal(25d, resizedShape.Drawing!.CornerRadius);
        Assert.StartsWith("M5 0 L15 0 A5 5", Assert.Single(resizedShape.Drawing.Paths!).Data);
        Assert.Equal("val 25000", (string?)Assert.Single(SlideXml(resized).Descendants(DrawingNamespace + "gd"))
            .Attribute("fmla"));

        using var repeated = Edit(resized, edit);
        Assert.Equal(resized.ToArray(), repeated.ToArray());
    }

    [Theory]
    [InlineData("", 16.667, 0, "0", "M0 0 L100 0 L100 40 L0 40 Z")]
    [InlineData("""<a:avLst><a:gd name="adj" fmla="val -20000"/></a:avLst>""", 0, 50, "50000", "M20 0 L80 0 A20 20")]
    [InlineData("""<a:avLst><a:gd name="adj" fmla="val 80000"/></a:avLst>""", 50, 25.1236, "25124", "M10.0496 0")]
    public void EditsImportedGuidesAndUsesTheEffectiveRadius(string adjustments, double before, double requested,
        string nativeValue, string pathStart)
    {
        using var source = Deck(Shape($"""<a:prstGeom prst="roundRect">{adjustments}</a:prstGeom>"""));
        Assert.Equal(before, ProjectShape(source).Drawing!.CornerRadius);
        using var saved = Edit(source, new("cornerRadius", 0, ShapeId, CornerRadius: requested));
        var drawing = ProjectShape(saved).Drawing!;
        Assert.Equal(double.Parse(nativeValue, System.Globalization.CultureInfo.InvariantCulture) / 1000, drawing.CornerRadius);
        Assert.StartsWith(pathStart, Assert.Single(drawing.Paths!).Data);
        var preset = Assert.Single(SlideXml(saved, validate: true).Descendants(DrawingNamespace + "prstGeom"),
            element => (string?)element.Attribute("prst") == "roundRect");
        var guide = Assert.Single(Assert.Single(preset.Elements(DrawingNamespace + "avLst")).Elements(DrawingNamespace + "gd"));
        Assert.Equal("adj", (string?)guide.Attribute("name"));
        Assert.Equal($"val {nativeValue}", (string?)guide.Attribute("fmla"));
    }

    [Theory]
    [InlineData("""{"kind":"cornerRadius","slide":0,"shape":20}""")]
    [InlineData("""{"kind":"cornerRadius","slide":0,"shape":20,"cornerRadius":null}""")]
    [InlineData("""{"kind":"cornerRadius","slide":0,"shape":20,"cornerRadius":-0.01}""")]
    [InlineData("""{"kind":"cornerRadius","slide":0,"shape":20,"cornerRadius":50.01}""")]
    [InlineData("""{"kind":"cornerRadius","slide":0,"shape":20,"cornerRadius":25,"width":100}""")]
    [InlineData("""{"kind":"cornerRadius","slide":0,"shape":20,"cornerRadius":25,"extra":false}""")]
    [InlineData("""{"kind":"cornerRadius","slide":0,"shape":0,"cornerRadius":25}""")]
    [InlineData("""{"kind":"cornerRadius","slide":0,"shape":99,"cornerRadius":25}""")]
    [InlineData("""{"kind":"cornerRadius","slide":1,"shape":20,"cornerRadius":25}""")]
    [InlineData("""{"kind":"CornerRadius","slide":0,"shape":20,"cornerRadius":25}""")]
    [InlineData("""{"kind":"transform","slide":0,"shape":20,"x":1,"cornerRadius":25}""")]
    public void RejectsInvalidRadiusCommands(string json)
    {
        using var source = Deck(Shape());
        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>(json, JsonSerializerOptions.Web)!;
        Assert.Throws<InvalidDataException>(() => Edit(source, edit));
    }

    [Theory]
    [InlineData("""{"kind":"cornerRadius","slide":0,"shape":20,"cornerRadius":"25"}""")]
    [InlineData("""{"kind":"cornerRadius","slide":0,"shape":"20","cornerRadius":25}""")]
    [InlineData("""{"kind":"cornerRadius","slide":0,"shape":20.5,"cornerRadius":25}""")]
    [InlineData("""{"kind":"cornerRadius","slide":"0","shape":20,"cornerRadius":25}""")]
    [InlineData("""{"kind":"cornerRadius","shape":20,"cornerRadius":25}""")]
    public void RequiresNumericRadiusAndIntegerIndices(string json) =>
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserSlideEdit>(json, JsonSerializerOptions.Web));

    [Theory]
    [InlineData(double.NaN)]
    [InlineData(double.PositiveInfinity)]
    [InlineData(double.NegativeInfinity)]
    public void RejectsNonFiniteRadius(double radius)
    {
        using var source = Deck(Shape());
        Assert.Throws<InvalidDataException>(() => Edit(source, new("cornerRadius", 0, ShapeId, CornerRadius: radius)));
    }

    [Theory]
    [InlineData("rectangle")]
    [InlineData("malformed guide")]
    [InlineData("duplicate guide")]
    [InlineData("adjustment lock")]
    [InlineData("selection lock")]
    [InlineData("placeholder")]
    [InlineData("group")]
    [InlineData("duplicate ID")]
    public void RejectsAndOmitsRadiusForUnsupportedTargets(string target)
    {
        var shape = target switch
        {
            "rectangle" => Shape("""<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"""),
            "malformed guide" => Shape("""<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="+- w 1 2"/></a:avLst></a:prstGeom>"""),
            "duplicate guide" => Shape("""
                <a:prstGeom prst="roundRect"><a:avLst>
                  <a:gd name="adj" fmla="val 25000"/><a:gd name="adj" fmla="val 30000"/>
                </a:avLst></a:prstGeom>
                """),
            "adjustment lock" => Shape(locks: """<a:spLocks noAdjustHandles="1"/>"""),
            "selection lock" => Shape(locks: """<a:spLocks noSelect="1"/>"""),
            "placeholder" => Shape(placeholder: """<p:ph type="title"/>"""),
            _ => Shape()
        };
        using var source = target switch
        {
            "group" => Deck(Group(shape)),
            "duplicate ID" => Deck(shape, Shape()),
            _ => Deck(shape)
        };
        using var response = JsonDocument.Parse(JsonSerializer.Serialize(BrowserSlides.Read(source), JsonSerializerOptions.Web));
        var shapes = response.RootElement.GetProperty("slides")[0].GetProperty("shapes").EnumerateArray();
        Assert.DoesNotContain(shapes, projected => projected.GetProperty("id").GetInt32() == ShapeId &&
            projected.TryGetProperty("drawing", out var drawing) && drawing.TryGetProperty("cornerRadius", out _));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("cornerRadius", 0, ShapeId, CornerRadius: 25)));
    }

    private static MemoryStream Edit(MemoryStream source, BrowserSlideEdit edit)
    {
        source.Position = 0;
        return BrowserSlides.Author(source, edit);
    }

    private static BrowserShape ProjectShape(MemoryStream stream, int id = ShapeId)
    {
        stream.Position = 0;
        return Assert.Single(Assert.Single(BrowserSlides.Read(stream).Slides).Shapes, shape => shape.Id == id);
    }

    private static XElement SlideXml(MemoryStream stream, bool validate = false)
    {
        stream.Position = 0;
        using var document = PresentationDocument.Open(stream, false);
        if (validate)
            Assert.Empty(new OpenXmlValidator().Validate(document));
        using var part = Assert.Single(SlidesTestDeck.OrderedSlides(document)).GetStream(FileMode.Open, FileAccess.Read);
        return XElement.Load(part);
    }

    private static MemoryStream Deck(params DocumentFormat.OpenXml.OpenXmlElement[] shapes)
    {
        var stream = new MemoryStream();
        stream.Write(SlidesTestDeck.CreateWithContent());
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!;
            slide.CommonSlideData!.ShapeTree!.Append(shapes);
            slide.Save();
        }
        stream.Position = 0;
        return stream;
    }

    private static P.Shape Shape(string geometry = """<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>""",
        string locks = "", string placeholder = "") => new($"""
        <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <p:nvSpPr><p:cNvPr id="{ShapeId}" name="Shape"/><p:cNvSpPr>{locks}</p:cNvSpPr><p:nvPr>{placeholder}</p:nvPr></p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="508000"/></a:xfrm>
            {geometry}
          </p:spPr>
        </p:sp>
        """);

    private static P.GroupShape Group(P.Shape shape)
    {
        var group = new P.GroupShape("""
            <p:grpSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:nvGrpSpPr><p:cNvPr id="21" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
              <p:grpSpPr><a:xfrm>
                <a:off x="0" y="0"/><a:ext cx="1270000" cy="508000"/>
                <a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="508000"/>
              </a:xfrm></p:grpSpPr>
            </p:grpSp>
            """);
        group.Append(shape);
        return group;
    }
}
