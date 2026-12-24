using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesFormattingTests
{
    [Fact]
    public void FormatsImportedParagraphAndPreservesRunDifferencesAndRelatedParts()
    {
        using var source = ImportPresentation();
        var shape = TextShape(BrowserSlides.Read(source));
        Assert.Equal(144, shape.X);
        Assert.Equal(72, shape.Y);
        Assert.Equal(432, shape.Width);
        Assert.Equal(72, shape.Height);
        Assert.Equal(new BrowserSlideFormat(true, true, 32.5, "#4f81bd", "center", true, "Aptos", List: "none"), shape.Paragraphs[0].Format);
        Assert.True(shape.Paragraphs[0].Mixed);
        Assert.True(shape.Paragraphs[1].ReadOnly);
        Assert.Equal(new BrowserSlideFormat(true, true, 32.5, "#4f81bd", "center", FontFamily: "Calibri"), shape.Paragraphs[2].Format);
        Assert.Null(shape.Paragraphs[2].Mixed);

        using var projection = JsonDocument.Parse(JsonSerializer.Serialize(shape.Paragraphs[0], JsonSerializerOptions.Web));
        Assert.True(projection.RootElement.GetProperty("mixed").GetBoolean());
        Assert.Equal(32.5, projection.RootElement.GetProperty("format").GetProperty("fontSize").GetDouble());
        Assert.Equal(["bold", "italic", "color", "fontSize", "underline", "fontFamily"],
            projection.RootElement.GetProperty("mixedProperties").EnumerateArray().Select(value => value.GetString()));
        Assert.Equal("67b1619b72ce24475073a64400bee9e0566854bd14026c05ae305d3a827e4a02",
            projection.RootElement.GetProperty("formatFingerprint").GetString());

        var change = JsonSerializer.Deserialize<BrowserSlideChange>(
            """{"slide":0,"shape":7,"paragraph":0,"text":"Original title","format":{"italic":false,"color":"#ba4321","align":"right"}}""",
            JsonSerializerOptions.Web)!;
        source.Position = 0;
        using var edited = BrowserSlides.Apply(source, [change]);
        var saved = TextShape(BrowserSlides.Read(edited));
        Assert.Equal("Original title", saved.Paragraphs[0].Text);
        Assert.Equal(new BrowserSlideFormat(true, false, 32.5, "#ba4321", "right", true, "Aptos", List: "none"), saved.Paragraphs[0].Format);
        Assert.True(saved.Paragraphs[0].Mixed);
        Assert.Equal(["bold", "fontSize", "underline", "fontFamily"], saved.Paragraphs[0].MixedProperties!);
        Assert.Equal(shape.Paragraphs[2].FormatFingerprint, saved.Paragraphs[2].FormatFingerprint);
        Assert.Equal((shape.X, shape.Y, shape.Width, shape.Height), (saved.X, saved.Y, saved.Width, saved.Height));

        source.Position = 0;
        edited.Position = 0;
        using var originalDocument = PresentationDocument.Open(source, false);
        using var editedDocument = PresentationDocument.Open(edited, false);
        AssertValid(originalDocument);
        AssertValid(editedDocument);
        var originalSlide = Assert.Single(SlidesTestDeck.OrderedSlides(originalDocument));
        var editedSlide = Assert.Single(SlidesTestDeck.OrderedSlides(editedDocument));
        var originalShape = Assert.Single(originalSlide.Slide!.Descendants<P.Shape>());
        var editedShape = Assert.Single(editedSlide.Slide!.Descendants<P.Shape>());
        Assert.Equal(originalShape.NonVisualShapeProperties!.OuterXml, editedShape.NonVisualShapeProperties!.OuterXml);
        Assert.Equal(originalShape.ShapeProperties!.OuterXml, editedShape.ShapeProperties!.OuterXml);
        AssertSamePart(originalSlide.SlideLayoutPart!, editedSlide.SlideLayoutPart!);
        AssertSamePart(originalSlide.SlideLayoutPart!.SlideMasterPart!, editedSlide.SlideLayoutPart!.SlideMasterPart!);
        AssertSamePart(originalSlide.SlideLayoutPart.SlideMasterPart!.ThemePart!, editedSlide.SlideLayoutPart.SlideMasterPart!.ThemePart!);
        var originalPicture = Assert.Single(originalSlide.Slide!.Descendants<P.Picture>());
        var editedPicture = Assert.Single(editedSlide.Slide!.Descendants<P.Picture>());
        Assert.Equal(originalPicture.OuterXml, editedPicture.OuterXml);
        var embedded = Assert.Single(editedPicture.Descendants<A.Blip>()).Embed!.Value!;
        AssertSamePart(originalSlide.GetPartById(embedded), editedSlide.GetPartById(embedded));

        var before = originalShape.TextBody!.Elements<A.Paragraph>().ToArray();
        var after = editedShape.TextBody!.Elements<A.Paragraph>().ToArray();
        Assert.Equal(before[1].OuterXml, after[1].OuterXml);
        Assert.Equal(before[2].OuterXml, after[2].OuterXml);
        var properties = after[0].ParagraphProperties!;
        Assert.Equal(A.TextAlignmentTypeValues.Right, properties.Alignment!.Value);
        Assert.Equal(12700, properties.LeftMargin!.Value);
        Assert.IsType<A.NoBullet>(properties.GetFirstChild<A.NoBullet>());
        Assert.Collection(after[0].Elements<A.Run>(),
            run =>
            {
                Assert.Equal("Original ", run.Text!.Text);
                var style = run.RunProperties!;
                Assert.Null(style.Bold);
                Assert.Null(style.FontSize);
                Assert.Equal("en-US", style.Language!.Value);
                Assert.Equal(A.TextUnderlineValues.Single, style.Underline!.Value);
                Assert.Equal("Aptos", style.GetFirstChild<A.LatinFont>()!.Typeface!.Value);
                Assert.IsType<A.Outline>(style.GetFirstChild<A.Outline>());
                AssertRunColorAndItalic(style);
            },
            run =>
            {
                Assert.Equal("title", run.Text!.Text);
                var style = run.RunProperties!;
                Assert.False(style.Bold!.Value);
                Assert.Equal(1800, style.FontSize!.Value);
                AssertRunColorAndItalic(style);
            });
        AssertRunColorAndItalic(Assert.IsType<A.DefaultRunProperties>(properties.GetFirstChild<A.DefaultRunProperties>()));
    }

    [Fact]
    public void FingerprintsRepeatedRunPropertiesWithTheirOriginalXml()
    {
        using var source = new MemoryStream();
        source.Write(SlidesTestDeck.CreateWithContent());
        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var body = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.Descendants<P.TextBody>().Single();
            body.ReplaceChild(new A.Paragraph("""
                <a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <a:r><a:rPr b="1" i="0"/><a:t>A</a:t></a:r>
                  <a:r><a:rPr b="1" i="0"/><a:t>B</a:t></a:r>
                  <a:r><a:rPr i="0" b="1"/><a:t>C</a:t></a:r>
                  <a:r xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/main"><d:rPr i="0" b="1"/><a:t>D</a:t></a:r>
                  <a:r><a:rPr i="0" b="1"></a:rPr><a:t>E</a:t></a:r>
                </a:p>
                """), body.Elements<A.Paragraph>().First());
        }

        source.Position = 0;
        var paragraph = TextShape(BrowserSlides.Read(source)).Paragraphs[0];
        Assert.Equal("ABCDE", paragraph.Text);
        Assert.Equal("6adba5457b45bc38232ffa7d4390f89c58668149e4ae78aa7434cb8ea36a49fb", paragraph.FormatFingerprint);
    }

    [Fact]
    public void FingerprintsAChangeThatLeavesTheFirstRunAndMixedFlagTheSame()
    {
        using var source = ImportPresentation();
        using (var document = PresentationDocument.Open(source, true))
        {
            var paragraph = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.Descendants<A.Paragraph>().First();
            var runs = paragraph.Elements<A.Run>().ToArray();
            runs[0].RunProperties = new A.RunProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" }))
                { Bold = false, Italic = false, FontSize = 2400 };
            runs[1].RunProperties = new A.RunProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "0000FF" }))
                { Bold = false, Italic = false, FontSize = 3600 };
        }

        source.Position = 0;
        var before = TextShape(BrowserSlides.Read(source)).Paragraphs[0];
        Assert.Equal(new BrowserSlideFormat(false, false, 24, "#ff0000", "center", FontFamily: "Calibri", List: "none"), before.Format);
        Assert.True(before.Mixed);
        Assert.Equal(["color", "fontSize"], before.MixedProperties!);
        source.Position = 0;
        Assert.Equal(before.FormatFingerprint, TextShape(BrowserSlides.Read(source)).Paragraphs[0].FormatFingerprint);

        source.Position = 0;
        using var edited = BrowserSlides.Apply(source, [new(0, SlidesTestDeck.TextShapeId, 0, before.Text, new(FontSize: 24))]);
        var after = TextShape(BrowserSlides.Read(edited)).Paragraphs[0];
        Assert.Equal(before.Format, after.Format);
        Assert.True(after.Mixed);
        Assert.Equal(["color"], after.MixedProperties!);
        Assert.NotEqual(before.FormatFingerprint, after.FormatFingerprint);

        edited.Position = 0;
        using var readback = PresentationDocument.Open(edited, false);
        AssertValid(readback);
        var saved = Assert.Single(SlidesTestDeck.OrderedSlides(readback)).Slide!.Descendants<A.Paragraph>().First();
        var savedRuns = saved.Elements<A.Run>().Select(run => run.RunProperties!).ToArray();
        Assert.All(savedRuns, run => Assert.Equal(2400, run.FontSize!.Value));
        Assert.Equal(["FF0000", "0000FF"], savedRuns.Select(run => run.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value));
    }

    [Fact]
    public void FingerprintsRunBoundariesAndInheritedValuesAfterTheFirstMixedRun()
    {
        using var source = ImportPresentation();
        using (var document = PresentationDocument.Open(source, true))
        {
            var paragraph = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.Descendants<A.Paragraph>().First();
            var runs = paragraph.Elements<A.Run>().ToArray();
            runs[0].RunProperties!.FontSize = 3250;
            runs[1].RunProperties!.Italic = true;
            paragraph.Append(new A.Run(new A.RunProperties { Italic = false }, new A.Text(" today")));
        }

        source.Position = 0;
        var before = TextShape(BrowserSlides.Read(source)).Paragraphs[0];
        Assert.Equal(["bold", "italic", "color", "fontSize", "underline", "fontFamily"], before.MixedProperties!);
        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var layout = Assert.Single(SlidesTestDeck.OrderedSlides(document)).SlideLayoutPart!.SlideLayout!;
            Assert.Single(layout.Descendants<A.DefaultRunProperties>()).FontSize = 3600;
        }

        source.Position = 0;
        var inheritedChange = TextShape(BrowserSlides.Read(source)).Paragraphs[0];
        Assert.Equal(before.Format, inheritedChange.Format);
        Assert.Equal(before.MixedProperties, inheritedChange.MixedProperties);
        Assert.NotEqual(before.FormatFingerprint, inheritedChange.FormatFingerprint);

        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var paragraph = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.Descendants<A.Paragraph>().First();
            var runs = paragraph.Elements<A.Run>().ToArray();
            runs[0].Text!.Text = "Original";
            runs[1].Text!.Text = " title";
            AssertValid(document);
        }

        source.Position = 0;
        var boundaryChange = TextShape(BrowserSlides.Read(source)).Paragraphs[0];
        Assert.Equal(inheritedChange.Text, boundaryChange.Text);
        Assert.Equal(inheritedChange.Format, boundaryChange.Format);
        Assert.Equal(inheritedChange.MixedProperties, boundaryChange.MixedProperties);
        Assert.NotEqual(inheritedChange.FormatFingerprint, boundaryChange.FormatFingerprint);
    }

    [Theory]
    [InlineData("just")]
    [InlineData("justLow")]
    [InlineData("dist")]
    [InlineData("thaiDist")]
    public void RestoresInheritedAlignmentThroughASparsePatch(string alignment)
    {
        using var source = ImportPresentation();
        using (var document = PresentationDocument.Open(source, true))
        {
            var layout = Assert.Single(SlidesTestDeck.OrderedSlides(document)).SlideLayoutPart!.SlideLayout!;
            Assert.Single(layout.Descendants<A.Level1ParagraphProperties>()).Alignment = new() { InnerText = alignment };
        }

        source.Position = 0;
        var before = TextShape(BrowserSlides.Read(source)).Paragraphs[0];
        Assert.Equal(alignment, before.Format!.Align);
        source.Position = 0;
        using var changed = BrowserSlides.Apply(source, [new(0, SlidesTestDeck.TextShapeId, 0, before.Text, new(Align: "right"))]);
        Assert.Equal("right", TextShape(BrowserSlides.Read(changed)).Paragraphs[0].Format!.Align);

        changed.Position = 0;
        using var restored = BrowserSlides.Apply(changed, [new(0, SlidesTestDeck.TextShapeId, 0, before.Text, new(Align: alignment))]);
        Assert.Equal(before.Format, TextShape(BrowserSlides.Read(restored)).Paragraphs[0].Format);

        restored.Position = 0;
        using var readback = PresentationDocument.Open(restored, false);
        AssertValid(readback);
        var paragraph = Assert.Single(SlidesTestDeck.OrderedSlides(readback)).Slide!.Descendants<A.Paragraph>().First();
        Assert.Equal(alignment, paragraph.ParagraphProperties!.Alignment!.InnerText);
        Assert.Null(paragraph.ParagraphProperties.GetFirstChild<A.DefaultRunProperties>());
    }

    [Fact]
    public void FormatsEmptyImportedParagraphAndUsesItWhenTextIsEntered()
    {
        using var source = ImportPresentation();
        var patch = new BrowserSlideFormat(Bold: false, FontSize: 400, Align: "left");
        using var edited = BrowserSlides.Apply(source, [new(0, SlidesTestDeck.TextShapeId, 2, "", patch)]);
        Assert.Equal(patch with { Italic = true, Color = "#4f81bd", FontFamily = "Calibri" },
            TextShape(BrowserSlides.Read(edited)).Paragraphs[2].Format);

        edited.Position = 0;
        using var filled = BrowserSlides.Apply(edited, [new(0, SlidesTestDeck.TextShapeId, 2, "Entered later")]);
        using var document = PresentationDocument.Open(filled, false);
        AssertValid(document);
        var paragraph = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.Descendants<A.Paragraph>().ElementAt(2);
        var run = Assert.Single(paragraph.Elements<A.Run>());
        Assert.Equal("Entered later", run.Text!.Text);
        Assert.False(run.RunProperties!.Bold!.Value);
        Assert.Equal(40000, run.RunProperties.FontSize!.Value);
        Assert.Equal("da-DK", run.RunProperties.Language!.Value);
    }

    [Fact]
    public void PreservesImportedFontSizeOutsideTheFormattingRange()
    {
        using var source = ImportPresentation();
        using (var document = PresentationDocument.Open(source, true))
        {
            var importedShape = Assert.Single(Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.Descendants<P.Shape>());
            var paragraphs = importedShape.TextBody!.Elements<A.Paragraph>().ToArray();
            paragraphs[0].GetFirstChild<A.Run>()!.RunProperties!.FontSize = 50000;
            importedShape.TextBody.ReplaceChild(new A.Paragraph(new A.Run(new A.RunProperties { FontSize = 45000 },
                new A.Text("Large second paragraph"))), paragraphs[1]);
        }

        source.Position = 0;
        var shape = TextShape(BrowserSlides.Read(source));
        Assert.Equal(500, shape.FontSize);
        Assert.Equal(500, shape.Paragraphs[0].Format!.FontSize);
        Assert.Equal(450, shape.Paragraphs[1].Format!.FontSize);
        Assert.False(shape.Paragraphs[1].ReadOnly);

        source.Position = 0;
        var change = new BrowserSlideChange(0, shape.Id, 1, shape.Paragraphs[1].Text, new(Bold: false));
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(source, [change with { Format = new(FontSize: 450) }]));

        source.Position = 0;
        using var edited = BrowserSlides.Apply(source, [change]);
        Assert.Equal(450, TextShape(BrowserSlides.Read(edited)).Paragraphs[1].Format!.FontSize);

        edited.Position = 0;
        using var readback = PresentationDocument.Open(edited, false);
        AssertValid(readback);
        var saved = Assert.Single(SlidesTestDeck.OrderedSlides(readback)).Slide!.Descendants<A.Paragraph>().ToArray();
        Assert.Equal(50000, saved[0].GetFirstChild<A.Run>()!.RunProperties!.FontSize!.Value);
        var editedRun = Assert.Single(saved[1].Elements<A.Run>());
        Assert.Equal(45000, editedRun.RunProperties!.FontSize!.Value);
        Assert.False(editedRun.RunProperties.Bold!.Value);
    }

    [Fact]
    public void FormatsVirtualAndMaterializedPlaceholdersOnExistingAndAppendedSlides()
    {
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        var original = Assert.Single(BrowserSlides.Read(source).Slides);
        Assert.Equal(new BrowserSlideFormat(true, false, 40, Align: "left"), original.Shapes[0].Paragraphs[0].Format);

        source.Position = 0;
        using var edited = BrowserSlides.Apply(source,
        [
            new(0, -1, 0, "", new(Bold: false, FontSize: 33.25, Align: "center")),
            new(0, -2, 0, "Opening", new(Italic: true)),
            new(1, 0, 0, ""),
            new(1, -2, 0, "Follow-up", new(Color: "#123abc", Align: "right"))
        ]);
        var saved = BrowserSlides.Read(edited);
        Assert.Equal(2, saved.Slides.Length);
        var title = Assert.Single(saved.Slides[0].Shapes, shape => shape.Role == -1);
        Assert.True(title.Id > 0);
        Assert.Equal(new BrowserSlideFormat(false, false, 33.25, Align: "center", FontFamily: "Calibri"), title.Paragraphs[0].Format);
        Assert.Equal("", title.Paragraphs[0].Text);
        var appendedBody = Assert.Single(saved.Slides[1].Shapes, shape => shape.Role == -2);
        Assert.Equal(new BrowserSlideFormat(false, false, 24, "#123abc", "right", FontFamily: "Calibri"), appendedBody.Paragraphs[0].Format);

        edited.Position = 0;
        using var reopened = BrowserSlides.Apply(edited, [new(0, title.Id, 0, "", new(Italic: true))]);
        var updated = Assert.Single(BrowserSlides.Read(reopened).Slides[0].Shapes, shape => shape.Id == title.Id);
        Assert.Equal(new BrowserSlideFormat(false, true, 33.25, Align: "center", FontFamily: "Calibri"), updated.Paragraphs[0].Format);

        reopened.Position = 0;
        using var document = PresentationDocument.Open(reopened, false);
        AssertValid(document);
        Assert.Collection(SlidesTestDeck.OrderedSlides(document),
            slide =>
            {
                var paragraphs = slide.Slide!.Descendants<A.Paragraph>().ToArray();
                var style = Assert.Single(paragraphs[0].Elements<A.Run>()).RunProperties!;
                Assert.Equal(3325, style.FontSize!.Value);
                Assert.False(style.Bold!.Value);
                Assert.True(style.Italic!.Value);
                Assert.Equal(A.TextAlignmentTypeValues.Center, paragraphs[0].ParagraphProperties!.Alignment!.Value);
                Assert.True(Assert.Single(paragraphs[1].Elements<A.Run>()).RunProperties!.Italic!.Value);
            },
            slide =>
            {
                var paragraph = Assert.Single(slide.Slide!.Descendants<A.Paragraph>());
                Assert.Equal(A.TextAlignmentTypeValues.Right, paragraph.ParagraphProperties!.Alignment!.Value);
                var run = Assert.Single(paragraph.Elements<A.Run>());
                Assert.Equal("Follow-up", run.Text!.Text);
                Assert.Equal("123ABC", run.RunProperties!.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
            });
    }

    [Theory]
    [InlineData(0.99, null, null)]
    [InlineData(400.01, null, null)]
    [InlineData(double.NaN, null, null)]
    [InlineData(double.PositiveInfinity, null, null)]
    [InlineData(null, "#123", null)]
    [InlineData(null, "#x01020", null)]
    [InlineData(null, "123abc", null)]
    [InlineData(null, null, "justify")]
    public void RejectsInvalidFormatting(double? size, string? color, string? align)
    {
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        Assert.Throws<InvalidDataException>(() =>
            BrowserSlides.Apply(source, [new(0, -1, 0, "", new(FontSize: size, Color: color, Align: align))]));
    }

    [Fact]
    public void RejectsFormattingForFieldsLockedShapesAndProtectedPresentations()
    {
        using var source = ImportPresentation();
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(source,
            [new(0, SlidesTestDeck.TextShapeId, 1, "1", new(Bold: true))]));
        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!;
            var shape = Assert.Single(slide.Descendants<P.Shape>());
            shape.NonVisualShapeProperties!.NonVisualShapeDrawingProperties!.ShapeLocks = new A.ShapeLocks { NoTextEdit = true };
        }

        source.Position = 0;
        Assert.True(TextShape(BrowserSlides.Read(source)).Paragraphs[0].ReadOnly);
        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(source,
            [new(0, SlidesTestDeck.TextShapeId, 0, "Original title", new(Bold: true))]));

        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
            document.PresentationPart!.Presentation!.ModificationVerifier = new P.ModificationVerifier();
        source.Position = 0;
        Assert.True(BrowserSlides.Read(source).ReadOnly);
        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(source,
            [new(1, 0, 0, ""), new(1, -1, 0, "", new(Bold: true))]));
    }

    private static BrowserShape TextShape(BrowserDeck deck) =>
        Assert.Single(Assert.Single(deck.Slides).Shapes, shape => shape.Id == SlidesTestDeck.TextShapeId);

    private static MemoryStream ImportPresentation()
    {
        var source = new MemoryStream();
        source.Write(SlidesTestDeck.CreateWithContent());
        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var slidePart = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            var shape = Assert.Single(slidePart.Slide!.Descendants<P.Shape>());
            shape.NonVisualShapeProperties!.ApplicationNonVisualDrawingProperties!.PlaceholderShape =
                new P.PlaceholderShape { Type = P.PlaceholderValues.Body, Index = 3 };
            shape.ShapeProperties!.Transform2D = null;
            var paragraph = shape.TextBody!.GetFirstChild<A.Paragraph>()!;
            shape.TextBody.ReplaceChild(new A.Paragraph("""
                <a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <a:pPr marL="12700"><a:buNone/></a:pPr>
                  <a:r><a:rPr lang="en-US" u="sng"><a:ln w="12700"/><a:latin typeface="Aptos"/></a:rPr><a:t>Original </a:t></a:r>
                  <a:r><a:rPr b="0" i="0" sz="1800"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:rPr><a:t>title</a:t></a:r>
                </a:p>
                """), paragraph);
            shape.TextBody.Append(new A.Paragraph(new A.EndParagraphRunProperties { Language = "da-DK" }));

            var layout = slidePart.SlideLayoutPart!.SlideLayout!;
            layout.CommonSlideData!.ShapeTree!.Append(new P.Shape("""
                <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="3"/></p:nvPr></p:nvSpPr>
                  <p:spPr><a:xfrm><a:off x="1828800" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm></p:spPr>
                  <p:txBody>
                    <a:bodyPr/>
                    <a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr b="1" i="1" sz="3250"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle>
                    <a:p/>
                  </p:txBody>
                </p:sp>
                """));
        }
        source.Position = 0;
        return source;
    }

    private static void AssertRunColorAndItalic(A.TextCharacterPropertiesType style)
    {
        Assert.False(style.Italic!.Value);
        Assert.Equal("BA4321", style.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
    }

    private static void AssertSamePart(OpenXmlPart before, OpenXmlPart after)
    {
        using var beforeStream = before.GetStream();
        using var afterStream = after.GetStream();
        using var beforeBytes = new MemoryStream();
        using var afterBytes = new MemoryStream();
        beforeStream.CopyTo(beforeBytes);
        afterStream.CopyTo(afterBytes);
        Assert.Equal(beforeBytes.ToArray(), afterBytes.ToArray());
    }

    private static void AssertValid(PresentationDocument document)
    {
        var errors = new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document).ToArray();
        Assert.True(errors.Length == 0, string.Join("\n", errors.Select(error => error.Description)));
    }
}
