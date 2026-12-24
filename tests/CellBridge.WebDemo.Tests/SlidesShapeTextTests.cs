using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesShapeTextTests
{
    private const int ShapeId = 12;
    private const string Namespaces = """
        xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        """;
    private const string RichBody = """
        <p:txBody>
          <a:bodyPr anchor="ctr" wrap="square" lIns="12700" tIns="25400" rIns="38100" bIns="50800">
            <a:normAutofit fontScale="90000"/>
          </a:bodyPr>
          <a:lstStyle><a:lvl1pPr><a:defRPr spc="110"/></a:lvl1pPr></a:lstStyle>
          <a:p>
            <a:r><a:rPr b="1" spc="155"/><a:t>First</a:t></a:r>
            <a:br><a:rPr lang="da-DK"/></a:br>
            <a:r><a:rPr i="1"/><a:t>Second</a:t></a:r>
            <a:endParaRPr lang="en-US"/>
          </a:p>
        </p:txBody>
        """;

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AddsEditableNativeTextToAnEmptyShape(bool hasBody)
    {
        var emptyBody = hasBody ? """
            <p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="da-DK"/></a:p></p:txBody>
            """ : "";
        using var source = Deck(new P.Shape(Shape(emptyBody)));
        var before = Project(source);
        Assert.True(before.CanAddText);
        Assert.False(before.CanEditTextBox);
        Assert.Empty(before.Paragraphs);

        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>(
            """{"kind":"shapeText","slide":0,"shape":12,"text":"First\r\nSecond"}""", JsonSerializerOptions.Web)!;
        using var saved = Edit(source, edit);
        var after = Project(saved);
        Assert.Equal(before.Drawing, after.Drawing);
        Assert.False(after.CanAddText);
        Assert.True(after.CanEditTextBox);
        var paragraph = Assert.Single(after.Paragraphs);
        Assert.Equal("First\nSecond", paragraph.Text);
        Assert.False(paragraph.ReadOnly);
        Assert.Throws<InvalidDataException>(() => Edit(saved, edit));

        saved.Position = 0;
        using var document = PresentationDocument.Open(saved, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
        var shape = NativeShape(document);
        var body = shape.TextBody!;
        Assert.Equal("extLst", shape.LastChild!.LocalName);
        Assert.Equal(hasBody ? "ctr" : null, body.BodyProperties!.Anchor?.InnerText);
        var inserted = Assert.Single(body.Elements<A.Paragraph>());
        Assert.Equal(["First", "Second"], inserted.Elements<A.Run>().Select(run => run.Text!.Text));
        Assert.Single(inserted.Elements<A.Break>());
        if (hasBody)
            Assert.All(inserted.Descendants<A.TextCharacterPropertiesType>(), properties => Assert.Equal("da-DK", properties.Language!.Value));
    }

    [Fact]
    public void PatchesRawTextBoxPropertiesAndPreservesGroupedRichTextAndGeometry()
    {
        using var source = Deck(Group(Shape(RichBody, preset: "ellipse")));
        var before = Project(source);
        Assert.Equal([11u], before.GroupPath!);
        Assert.True(before.CanEditTextBox);
        var beforeBox = Assert.IsType<BrowserSlideTextBox>(before.TextBox);
        Assert.Equal(1d, beforeBox.LeftInset);
        Assert.True(beforeBox.Wrap);
        Assert.True(beforeBox.Left > beforeBox.LeftInset);

        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>("""
            {"kind":"textBox","slide":0,"shape":12,"textBox":{"anchor":"b","wrap":false,"left":8.25,"bottom":-1}}
            """, JsonSerializerOptions.Web)!;
        using var saved = Edit(source, edit);
        var after = Project(saved);
        Assert.True(after.CanEditTextBox);
        Assert.Equal(before.Paragraphs.Select(paragraph => paragraph.FormatFingerprint),
            after.Paragraphs.Select(paragraph => paragraph.FormatFingerprint));
        Assert.Equal(before.GroupMatrix, after.GroupMatrix);
        var afterBox = Assert.IsType<BrowserSlideTextBox>(after.TextBox);
        Assert.Equal("b", afterBox.Anchor);
        Assert.False(afterBox.Wrap);
        Assert.Equal<(double?, double?, double?, double?)>((8.25d, 2d, 3d, -1d),
            (afterBox.LeftInset, afterBox.TopInset, afterBox.RightInset, afterBox.BottomInset));
        Assert.Equal(beforeBox.Left + 7.25, afterBox.Left, 8);
        using var unchanged = Edit(saved, edit);
        Assert.Equal(saved.ToArray(), unchanged.ToArray());

        source.Position = saved.Position = 0;
        using var original = PresentationDocument.Open(source, false);
        using var updated = PresentationDocument.Open(saved, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(updated));
        var body = NativeShape(updated).TextBody!.BodyProperties!;
        Assert.Equal("b", body.Anchor!.InnerText);
        Assert.Equal("none", body.Wrap!.InnerText);
        Assert.Equal(104775, body.LeftInset!.Value);
        Assert.Equal(-12700, body.BottomInset!.Value);
        Assert.Equal("90000", body.GetFirstChild<A.NormalAutoFit>()!.GetAttribute("fontScale", "").Value);
        var oldShape = XElement.Parse(NativeShape(original).OuterXml);
        var newShape = XElement.Parse(NativeShape(updated).OuterXml);
        var bodyProperties = XName.Get("bodyPr", "http://schemas.openxmlformats.org/drawingml/2006/main");
        Assert.Single(oldShape.Descendants(bodyProperties)).Remove();
        Assert.Single(newShape.Descendants(bodyProperties)).Remove();
        Assert.True(XNode.DeepEquals(oldShape, newShape));
    }

    [Fact]
    public void RoundTripsInheritedAndExplicitNativeCharacterSpacingWithoutFlatteningRuns()
    {
        using var source = Deck(new P.Shape(Shape(RichBody)));
        var before = Assert.Single(Project(source).Paragraphs);
        Assert.Equal(1.55, before.Format!.CharacterSpacing);
        Assert.Equal(["bold", "italic", "characterSpacing"], before.MixedProperties!);

        using var plainEdit = BrowserSlides.Apply(source, [new(0, ShapeId, 0, "First\nNext")]);
        Assert.Contains("characterSpacing", Assert.Single(Project(plainEdit).Paragraphs).MixedProperties!);

        var edit = JsonSerializer.Deserialize<BrowserSlideChange>("""
            {"slide":0,"shape":12,"paragraph":0,"text":"First\nNext","format":{"characterSpacing":-1.25,"align":"dist"}}
            """, JsonSerializerOptions.Web)!;
        using var formatted = BrowserSlides.Apply(plainEdit, [edit]);
        var after = Assert.Single(Project(formatted).Paragraphs);
        Assert.Equal(-1.25, after.Format!.CharacterSpacing);
        Assert.Equal("dist", after.Format.Align);
        Assert.Equal(["bold", "italic"], after.MixedProperties!);
        Assert.NotEqual(before.FormatFingerprint, after.FormatFingerprint);

        using var readback = PresentationDocument.Open(formatted, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(readback));
        var body = NativeShape(readback).TextBody!;
        Assert.Equal(110, Assert.Single(body.ListStyle!.Descendants<A.DefaultRunProperties>()).Spacing!.Value);
        var paragraph = Assert.Single(body.Elements<A.Paragraph>());
        Assert.Equal("dist", paragraph.ParagraphProperties!.Alignment!.InnerText);
        Assert.All(paragraph.Descendants<A.TextCharacterPropertiesType>(), properties => Assert.Equal(-125, properties.Spacing!.Value));
        var runs = paragraph.Elements<A.Run>().ToArray();
        Assert.Equal(["First", "Next"], runs.Select(run => run.Text!.Text));
        Assert.True(runs[0].RunProperties!.Bold!.Value);
        Assert.True(runs[1].RunProperties!.Italic!.Value);
        Assert.Equal("da-DK", Assert.Single(paragraph.Elements<A.Break>()).RunProperties!.Language!.Value);
    }

    [Theory]
    [InlineData("line")]
    [InlineData("placeholder")]
    [InlineData("noTextEdit")]
    [InlineData("noSelect")]
    [InlineData("hidden")]
    [InlineData("duplicate")]
    [InlineData("groupLock")]
    [InlineData("protection")]
    [InlineData("field")]
    [InlineData("verticalText")]
    public void WithholdsCapabilitiesAndRejectsUnsupportedShapeTextTargets(string restriction)
    {
        var body = restriction switch
        {
            "field" => """
                <p:txBody><a:bodyPr/><a:p><a:fld id="{413CD42E-A233-4328-AD0E-B35B6480FDAB}" type="slidenum"><a:t>1</a:t></a:fld></a:p></p:txBody>
                """,
            "verticalText" => RichBody.Replace("anchor=", "vert=\"vert\" anchor=", StringComparison.Ordinal),
            _ => ""
        };
        var shape = Shape(body, preset: restriction == "line" ? "line" : "rect",
            nonVisual: restriction == "placeholder" ? """<p:ph type="title"/>""" : "",
            drawingLocks: restriction is "noTextEdit" or "noSelect" ? $"""<a:spLocks {restriction}="1"/>""" : "",
            hidden: restriction == "hidden");
        using var source = Deck(restriction == "groupLock" ? Group(shape, locked: true) : new P.Shape(shape),
            duplicate: restriction == "duplicate" ? new P.Shape(shape) : null, protect: restriction == "protection");
        var deck = BrowserSlides.Read(source);
        if (restriction is "duplicate" or "hidden")
            Assert.DoesNotContain(Assert.Single(deck.Slides).Shapes, projected => projected.Id == ShapeId);
        else
        {
            var projected = Assert.Single(Assert.Single(deck.Slides).Shapes, projected => projected.Id == ShapeId);
            Assert.False(projected.CanAddText);
            Assert.False(projected.CanEditTextBox);
        }
        Assert.Throws<InvalidDataException>(() => Edit(source, new("shapeText", 0, ShapeId, Text: "Rejected")));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("textBox", 0, ShapeId, TextBox: new(Anchor: "b"))));
        if (restriction == "field")
        {
            Assert.True(Assert.Single(Project(source).Paragraphs).ReadOnly);
            Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(source,
                [new(0, ShapeId, 0, "1", new(CharacterSpacing: 2))]));
        }
    }

    [Fact]
    public void RejectsInvalidTextBoxPayloadsAndCharacterSpacing()
    {
        using var source = Deck(new P.Shape(Shape(RichBody)));
        var edit = new BrowserSlideEdit("textBox", 0, ShapeId, TextBox: new(Anchor: "ctr"));
        foreach (var invalid in new[]
        {
            edit with { TextBox = new() },
            edit with { TextBox = new(Anchor: "center") },
            edit with { TextBox = new(Left: double.PositiveInfinity) },
            edit with { TextBox = new(Right: 1e6) },
            edit with { Text = "extra" },
            edit with { Kind = "transform" },
            edit with { ExtraProperties = new() { ["insets"] = JsonSerializer.SerializeToElement(4) } }
        })
            Assert.Throws<InvalidDataException>(() => Edit(source, invalid));
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserSlideEdit>(
            """{"kind":"textBox","slide":0,"shape":12,"textBox":{"left":"2"}}""", JsonSerializerOptions.Web));
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserSlideEdit>(
            """{"kind":"textBox","slide":0,"shape":12,"textBox":{"insets":2}}""", JsonSerializerOptions.Web));
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserSlideChange>(
            """{"slide":0,"shape":12,"paragraph":0,"text":"First","format":{"characterSpacing":"2"}}""",
            JsonSerializerOptions.Web));

        foreach (var spacing in new[] { -4000.01, 4000.01, double.NaN })
        {
            source.Position = 0;
            Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(source,
                [new(0, ShapeId, 0, "First\nSecond", new(CharacterSpacing: spacing))]));
        }
    }

    private static string Shape(string body, string preset = "rect", string nonVisual = "", string drawingLocks = "",
        bool hidden = false) => $"""
        <p:sp {Namespaces}>
          <p:nvSpPr>
            <p:cNvPr id="{ShapeId}" name="Shape" hidden="{(hidden ? 1 : 0)}"/>
            <p:cNvSpPr>{drawingLocks}</p:cNvSpPr><p:nvPr>{nonVisual}</p:nvPr>
          </p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>
            <a:prstGeom prst="{preset}"><a:avLst/></a:prstGeom>
            <a:solidFill><a:srgbClr val="AABBCC"/></a:solidFill>
          </p:spPr>
          {body}<p:extLst/>
        </p:sp>
        """;

    private static P.GroupShape Group(string shape, bool locked = false) => new($"""
        <p:grpSp {Namespaces}>
          <p:nvGrpSpPr><p:cNvPr id="11" name="Group"/>
            <p:cNvGrpSpPr>{(locked ? """<a:grpSpLocks noDrilldown="1"/>""" : "")}</p:cNvGrpSpPr><p:nvPr/>
          </p:nvGrpSpPr>
          <p:grpSpPr><a:xfrm>
            <a:off x="12700" y="12700"/><a:ext cx="2540000" cy="1270000"/>
            <a:chOff x="0" y="0"/><a:chExt cx="2540000" cy="1270000"/>
          </a:xfrm></p:grpSpPr>
          {shape}
        </p:grpSp>
        """);

    private static MemoryStream Deck(OpenXmlElement shape, P.Shape? duplicate = null, bool protect = false)
    {
        var stream = new MemoryStream();
        stream.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, true))
        {
            var tree = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.CommonSlideData!.ShapeTree!;
            tree.Append(shape);
            if (duplicate is not null)
                tree.Append(duplicate);
            if (protect)
                document.PresentationPart!.Presentation!.Append(new P.ModificationVerifier());
        }
        stream.Position = 0;
        return stream;
    }

    private static MemoryStream Edit(MemoryStream source, BrowserSlideEdit edit)
    {
        source.Position = 0;
        return BrowserSlides.Author(source, edit);
    }

    private static BrowserShape Project(MemoryStream stream)
    {
        stream.Position = 0;
        var shape = Assert.Single(Assert.Single(BrowserSlides.Read(stream).Slides).Shapes, shape => shape.Id == ShapeId);
        stream.Position = 0;
        return shape;
    }

    private static P.Shape NativeShape(PresentationDocument document) =>
        Assert.Single(Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.Descendants<P.Shape>());
}
