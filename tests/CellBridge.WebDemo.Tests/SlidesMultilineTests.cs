using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesMultilineTests
{
    [Fact]
    public void EditsImportedBreaksAndPreservesUnchangedRunsAndBreakStyle()
    {
        using var source = ImportParagraph(new A.Paragraph("""
            <a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:pPr><a:defRPr i="1" sz="2300"><a:latin typeface="Aptos"/></a:defRPr></a:pPr>
              <a:r><a:rPr b="1" lang="en-US"/><a:t>Start </a:t></a:r>
              <a:r><a:rPr lang="da-DK"/><a:t>🧪 tail</a:t></a:r>
              <a:br><a:rPr lang="ja-JP" sz="1800"/></a:br>
              <a:r><a:rPr b="0"/><a:t>second</a:t></a:r>
              <a:endParaRPr lang="fr-FR"/>
            </a:p>
            """));
        var originalShape = TextShape(source);
        var before = originalShape.Paragraphs[0];
        Assert.Equal("Start 🧪 tail\nsecond", before.Text);
        Assert.False(before.ReadOnly);
        Assert.Equal("Aptos", before.Format!.FontFamily);
        Assert.Equal(23, before.Format.FontSize);

        using var edited = BrowserSlides.Apply(source, [new(0, SlidesTestDeck.TextShapeId, 0, "Start \r\n🧪 tail\r\nupdated")]);
        using var reopened = new MemoryStream(edited.ToArray());
        var editedShape = TextShape(reopened);
        var after = editedShape.Paragraphs[0];
        Assert.Equal("Start \n🧪 tail\nupdated", after.Text);
        Assert.False(after.ReadOnly);
        Assert.Equal(before.Format, after.Format);
        Assert.Equal((originalShape.X, originalShape.Y, originalShape.Width, originalShape.Height, originalShape.TextBox),
            (editedShape.X, editedShape.Y, editedShape.Width, editedShape.Height, editedShape.TextBox));
        using (var original = PresentationDocument.Open(source, false))
        using (var saved = PresentationDocument.Open(reopened, false))
        {
            AssertValid(saved);
            var oldParagraph = TextBody(original).Elements<A.Paragraph>().First();
            var newParagraph = TextBody(saved).Elements<A.Paragraph>().First();
            Assert.Equal(2, TextBody(saved).Elements<A.Paragraph>().Count());
            Assert.Equal(oldParagraph.ParagraphProperties!.OuterXml, newParagraph.ParagraphProperties!.OuterXml);
            Assert.Equal(Assert.Single(oldParagraph.Elements<A.EndParagraphRunProperties>()).OuterXml,
                Assert.Single(newParagraph.Elements<A.EndParagraphRunProperties>()).OuterXml);
            Assert.Equal(oldParagraph.Elements<A.Run>().Take(2).Select(run => run.OuterXml),
                newParagraph.Elements<A.Run>().Take(2).Select(run => run.OuterXml));
            Assert.Collection(newParagraph.Elements<A.Break>(),
                added => Assert.Equal("en-US", added.GetFirstChild<A.RunProperties>()!.Language!.Value),
                retained => Assert.Equal(Assert.Single(oldParagraph.Elements<A.Break>()).OuterXml, retained.OuterXml));
            Assert.Equal("1", Assert.Single(TextBody(saved).Descendants<A.Field>()).Text!.Text);
        }

        reopened.Position = 0;
        using var reedited = BrowserSlides.Apply(reopened, [new(0, SlidesTestDeck.TextShapeId, 0, "Start 🧪 tail\nupdated!")]);
        Assert.Equal("Start 🧪 tail\nupdated!", Project(reedited).Text);
        using var readback = PresentationDocument.Open(reedited, false);
        AssertValid(readback);
        var lineBreak = Assert.Single(TextBody(readback).Descendants<A.Break>());
        Assert.Equal("ja-JP", lineBreak.GetFirstChild<A.RunProperties>()!.Language!.Value);
    }

    [Fact]
    public void MaterializesAndReeditsMultilineVirtualPlaceholder()
    {
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        using var edited = BrowserSlides.Apply(source, [new(0, -1, 0, "\rHeading\r\n\nLast\n", new(Underline: true, FontFamily: "Aptos"))]);
        using var reopened = new MemoryStream(edited.ToArray());
        var title = Assert.Single(Assert.Single(BrowserSlides.Read(reopened).Slides).Shapes, shape => shape.Role == -1);
        Assert.True(title.Id > 0);
        var paragraph = Assert.Single(title.Paragraphs);
        Assert.False(paragraph.ReadOnly);
        Assert.Equal("\nHeading\n\nLast\n", paragraph.Text);
        Assert.True(paragraph.Format!.Bold);
        Assert.Equal(40, paragraph.Format.FontSize);
        Assert.True(paragraph.Format.Underline);
        Assert.Equal("Aptos", paragraph.Format.FontFamily);
        reopened.Position = 0;
        using (var saved = PresentationDocument.Open(reopened, false))
        {
            AssertValid(saved);
            var nativeParagraph = Assert.Single(TextBody(saved).Elements<A.Paragraph>());
            Assert.Equal(4, nativeParagraph.Elements<A.Break>().Count());
            Assert.Equal(["Heading", "Last"], nativeParagraph.Elements<A.Run>().Select(run => run.Text!.Text));
        }

        reopened.Position = 0;
        using var reedited = BrowserSlides.Apply(reopened, [new(0, title.Id, 0, "\nRevised\nLast")]);
        var updatedShape = Assert.Single(Assert.Single(BrowserSlides.Read(reedited).Slides).Shapes, shape => shape.Id == title.Id);
        var updated = Assert.Single(updatedShape.Paragraphs);
        Assert.Equal("\nRevised\nLast", updated.Text);
        Assert.Equal(paragraph.Format, updated.Format);
        reedited.Position = 0;
        using var readback = PresentationDocument.Open(reedited, false);
        AssertValid(readback);
        Assert.Equal(2, TextBody(readback).Descendants<A.Break>().Count());
    }

    [Fact]
    public void FormatsAllLinesAndRestoresTheAbsenceOfAnExplicitLatinFamily()
    {
        using var source = ImportParagraph(new A.Paragraph("""
            <a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:pPr><a:defRPr u="sng" i="1"><a:ea typeface="Yu Gothic"/></a:defRPr></a:pPr>
              <a:r><a:rPr lang="en-US" b="1" u="none"><a:cs typeface="Arial"/></a:rPr><a:t>One</a:t></a:r>
              <a:br><a:rPr lang="da-DK" sz="2100"/></a:br>
              <a:r><a:rPr lang="fr-FR"/><a:t>Two</a:t></a:r>
              <a:endParaRPr lang="ja-JP"/>
            </a:p>
            """), slide =>
        {
            var theme = slide.SlideLayoutPart!.SlideMasterPart!.ThemePart!.Theme!;
            var minorFont = Assert.Single(theme.Descendants<A.MinorFont>());
            Assert.Single(minorFont.Elements<A.LatinFont>()).Typeface = "";
        });
        var before = Project(source);
        Assert.Equal("One\nTwo", before.Text);
        Assert.Null(before.Format!.FontFamily);
        Assert.False(before.Format.Underline);
        Assert.Equal(["bold", "underline"], before.MixedProperties!);

        var patch = JsonSerializer.Deserialize<BrowserSlideChange>(
            """{"slide":0,"shape":7,"paragraph":0,"text":"One\nTwo","format":{"fontFamily":"Noto Sans","underline":true}}""",
            JsonSerializerOptions.Web)!;
        using var edited = BrowserSlides.Apply(source, [patch]);
        var selected = Project(edited);
        Assert.Equal("Noto Sans", selected.Typeface);
        Assert.Equal("Noto Sans", selected.Format!.FontFamily);
        Assert.True(selected.Format.Underline);
        Assert.Equal(["bold"], selected.MixedProperties!);
        using (var saved = PresentationDocument.Open(edited, false))
        {
            AssertValid(saved);
            var paragraph = TextBody(saved).Elements<A.Paragraph>().First();
            Assert.Equal(5, paragraph.Descendants<A.LatinFont>().Count());
            Assert.All(paragraph.Descendants<A.LatinFont>(), font => Assert.Equal("Noto Sans", font.Typeface!.Value));
            Assert.Equal("Yu Gothic", Assert.Single(paragraph.Descendants<A.EastAsianFont>()).Typeface!.Value);
            Assert.Equal("Arial", Assert.Single(paragraph.Descendants<A.ComplexScriptFont>()).Typeface!.Value);
            var lineBreak = Assert.Single(paragraph.Elements<A.Break>()).GetFirstChild<A.RunProperties>()!;
            Assert.Equal("da-DK", lineBreak.Language!.Value);
            Assert.Equal(2100, lineBreak.FontSize!.Value);
            Assert.Equal(A.TextUnderlineValues.Single, lineBreak.Underline!.Value);
        }

        edited.Position = 0;
        using var cleared = BrowserSlides.Apply(edited, [patch with { Format = new(Underline: false, FontFamily: "") }]);
        var reset = Project(cleared);
        Assert.Equal(before.Text, reset.Text);
        Assert.Null(reset.Typeface);
        Assert.Null(reset.Format!.FontFamily);
        Assert.False(reset.Format.Underline);
        Assert.True(reset.Format.Italic);
        Assert.Equal(["bold"], reset.MixedProperties!);
        using var readback = PresentationDocument.Open(cleared, false);
        AssertValid(readback);
        Assert.Empty(TextBody(readback).Descendants<A.LatinFont>());
        Assert.Single(TextBody(readback).Descendants<A.EastAsianFont>());
        Assert.Single(TextBody(readback).Descendants<A.ComplexScriptFont>());
    }

    [Fact]
    public void RejectsBreakHyperlinksAndFields()
    {
        const string relationship = "rIdBreakLink";
        using var source = ImportParagraph(new A.Paragraph(new A.Run(new A.Text("Link")),
            new A.Break(new A.RunProperties(new A.HyperlinkOnClick { Id = relationship }))), slide =>
            slide.AddHyperlinkRelationship(new Uri("https://example.test/"), true, relationship));
        var shape = TextShape(source);
        Assert.Equal("Link\n", shape.Paragraphs[0].Text);
        Assert.All(shape.Paragraphs, paragraph => Assert.True(paragraph.ReadOnly));
        for (var index = 0; index < shape.Paragraphs.Length; index++)
        {
            source.Position = 0;
            Assert.Throws<InvalidDataException>(() =>
                BrowserSlides.Apply(source, [new(0, shape.Id, index, "Updated\ntext", new(Underline: true, FontFamily: "Aptos"))]));
        }
    }

    [Fact]
    public void BoundsLineBreaksPerParagraphAndSave()
    {
        using var source = ImportParagraph(new A.Paragraph(new A.Run(new A.Text("First"))), slide =>
        {
            var body = Assert.Single(slide.Slide!.Descendants<P.TextBody>());
            for (var index = 0; index < 17; index++)
                body.Append(new A.Paragraph());
        });
        var text = new string('\n', 256);
        using var atLimit = BrowserSlides.Apply(source, Enumerable.Range(2, 16)
            .Select(index => new BrowserSlideChange(0, SlidesTestDeck.TextShapeId, index, text)).ToArray());
        Assert.All(TextShape(atLimit).Paragraphs.Skip(2).Take(16), paragraph => Assert.Equal(text, paragraph.Text));

        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(source,
            Enumerable.Range(2, 17).Select(index => new BrowserSlideChange(0, SlidesTestDeck.TextShapeId, index, text)).ToArray()));
        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(source, [new(0, SlidesTestDeck.TextShapeId, 0, text + "\n")]));
        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(source, [new(0, SlidesTestDeck.TextShapeId, 0, "Invalid\n\0")]));
    }

    [Theory]
    [InlineData("  ")]
    [InlineData("Leading space ")]
    [InlineData("Control\nCharacter")]
    [InlineData("+mn-lt")]
    public void RejectsInvalidFontNames(string name)
    {
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(source, [new(0, -1, 0, "", new(FontFamily: name))]));
    }

    private static BrowserSlideParagraph Project(MemoryStream source) => TextShape(source).Paragraphs[0];

    private static BrowserShape TextShape(MemoryStream source)
    {
        source.Position = 0;
        var shape = Assert.Single(Assert.Single(BrowserSlides.Read(source).Slides).Shapes, shape => shape.Id == SlidesTestDeck.TextShapeId);
        source.Position = 0;
        return shape;
    }

    private static MemoryStream ImportParagraph(A.Paragraph paragraph, Action<SlidePart>? configure = null)
    {
        var source = new MemoryStream();
        source.Write(SlidesTestDeck.CreateWithContent());
        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var body = TextBody(document);
            body.ReplaceChild(paragraph, body.Elements<A.Paragraph>().First());
            configure?.Invoke(Assert.Single(SlidesTestDeck.OrderedSlides(document)));
        }
        source.Position = 0;
        return source;
    }

    private static P.TextBody TextBody(PresentationDocument document) =>
        Assert.Single(Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.Descendants<P.TextBody>());

    private static void AssertValid(PresentationDocument document)
    {
        var errors = new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document).ToArray();
        Assert.True(errors.Length == 0, string.Join("\n", errors.Select(error => error.Description)));
    }
}
