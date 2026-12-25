using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesListAndStrikeTests
{
    [Fact]
    public void ChangesListKindAndStrikeAcrossExistingAndNewLines()
    {
        using var source = Import(body => body.ReplaceChild(new A.Paragraph("""
            <a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:pPr marL="342900" indent="-342900">
                <a:buSzPct val="90000"/><a:buChar char="▪"/><a:defRPr strike="dblStrike"/>
              </a:pPr>
              <a:r><a:rPr b="1" strike="dblStrike"/><a:t>First</a:t></a:r>
              <a:br><a:rPr lang="da-DK" strike="noStrike"/></a:br>
              <a:r><a:rPr i="1" strike="noStrike"/><a:t>Second</a:t></a:r>
              <a:endParaRPr strike="noStrike"/>
            </a:p>
            """), body.Elements<A.Paragraph>().First()));
        var before = Project(source).Paragraphs[0];
        Assert.Equal("First\nSecond", before.Text);
        Assert.Equal("bullet", before.Format!.List);
        Assert.True(before.Format.Strike);
        Assert.Equal(["bold", "italic", "strike"], before.MixedProperties!);

        var edit = JsonSerializer.Deserialize<BrowserSlideChange>(
            """{"slide":0,"shape":7,"paragraph":0,"text":"First\nSecond\nThird","format":{"list":"number","strike":true}}""",
            JsonSerializerOptions.Web)!;
        using var numbered = BrowserSlides.Apply(source, [edit]);
        var after = Project(numbered).Paragraphs[0];
        Assert.Equal("First\nSecond\nThird", after.Text);
        Assert.Equal("number", after.Format!.List);
        Assert.True(after.Format.Strike);
        Assert.Equal(["bold", "italic"], after.MixedProperties!);
        Assert.NotEqual(before.FormatFingerprint, after.FormatFingerprint);

        using (var document = PresentationDocument.Open(numbered, false))
        {
            AssertValid(document);
            var paragraph = TextBody(document).Elements<A.Paragraph>().First();
            var properties = paragraph.ParagraphProperties!;
            var marker = Assert.Single(properties.Elements<A.AutoNumberedBullet>());
            Assert.Equal("arabicPeriod", marker.Type!.InnerText);
            Assert.Null(marker.StartAt);
            Assert.Equal(342900, properties.LeftMargin!.Value);
            Assert.Equal(-342900, properties.Indent!.Value);
            Assert.Single(properties.Elements<A.BulletSizePercentage>());
            Assert.Empty(properties.Elements<A.CharacterBullet>());
            Assert.Equal(["First", "Second", "Third"], paragraph.Elements<A.Run>().Select(run => run.Text!.Text));
            Assert.Equal(["dblStrike", "sngStrike", "sngStrike"],
                paragraph.Elements<A.Run>().Select(run => run.RunProperties!.Strike!.InnerText));
            var breaks = paragraph.Elements<A.Break>().ToArray();
            Assert.Equal(2, breaks.Length);
            Assert.Equal("da-DK", breaks[0].RunProperties!.Language!.Value);
            Assert.All(breaks, lineBreak => Assert.Equal("sngStrike", lineBreak.RunProperties!.Strike!.InnerText));
            Assert.Equal("sngStrike", Assert.Single(paragraph.Elements<A.EndParagraphRunProperties>()).Strike!.InnerText);
            Assert.Equal("dblStrike", Assert.Single(properties.Elements<A.DefaultRunProperties>()).Strike!.InnerText);
        }

        numbered.Position = 0;
        using var cleared = BrowserSlides.Apply(numbered, [edit with { Format = new(List: "none", Strike: false) }]);
        var reset = Project(cleared).Paragraphs[0];
        Assert.Equal(after.Text, reset.Text);
        Assert.Equal("none", reset.Format!.List);
        Assert.False(reset.Format.Strike);
        using var readback = PresentationDocument.Open(cleared, false);
        AssertValid(readback);
        var clearedParagraph = TextBody(readback).Elements<A.Paragraph>().First();
        Assert.Single(clearedParagraph.ParagraphProperties!.Elements<A.NoBullet>());
        Assert.Empty(clearedParagraph.ParagraphProperties.Elements<A.AutoNumberedBullet>());
        Assert.All(clearedParagraph.Descendants<A.TextCharacterPropertiesType>(),
            properties => Assert.Equal("noStrike", properties.Strike!.InnerText));
    }

    [Fact]
    public void ListPatchesPreserveInheritedNumberingAndRunStyles()
    {
        using var source = Import(body =>
        {
            body.GetFirstChild<A.ListStyle>()!.Append(new A.Level2ParagraphProperties("""
                <a:lvl2pPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" marL="685800" indent="-228600">
                  <a:buAutoNum type="alphaUcParenR" startAt="5"/><a:defRPr strike="sngStrike"/>
                </a:lvl2pPr>
                """));
            body.Elements<A.Paragraph>().First().ParagraphProperties = new A.ParagraphProperties { Level = 1 };
            body.Append(new A.Paragraph(new A.ParagraphProperties { Level = 1 }, new A.Run(new A.Text("Next item"))));
        });
        var original = Project(source);
        Assert.Equal("number", original.Paragraphs[0].Format!.List);
        Assert.True(original.Paragraphs[0].Format!.Strike);
        Assert.Equal("number", original.Paragraphs[2].Format!.List);
        var sameKind = new BrowserSlideChange(0, original.Id, 0, original.Paragraphs[0].Text, new(List: "number"));
        using var unchanged = BrowserSlides.Apply(source, [sameKind]);
        Assert.Equal(source.ToArray(), unchanged.ToArray());

        source.Position = 0;
        using var edited = BrowserSlides.Apply(source, [sameKind with { Format = new(List: "none") }]);
        var saved = Project(edited);
        Assert.Equal("none", saved.Paragraphs[0].Format!.List);
        Assert.True(saved.Paragraphs[0].Format!.Strike);
        Assert.Equal(original.Paragraphs[2].FormatFingerprint, saved.Paragraphs[2].FormatFingerprint);
        using var readback = PresentationDocument.Open(edited, false);
        AssertValid(readback);
        var body = TextBody(readback);
        var properties = body.Elements<A.Paragraph>().First().ParagraphProperties!;
        Assert.Equal(1, properties.Level!.Value);
        Assert.Null(properties.LeftMargin);
        Assert.IsType<A.NoBullet>(Assert.Single(properties.ChildElements));
        var numbering = Assert.Single(body.GetFirstChild<A.ListStyle>()!.Descendants<A.AutoNumberedBullet>());
        Assert.Equal("alphaUcParenR", numbering.Type!.InnerText);
        Assert.Equal(5, numbering.StartAt!.Value);
    }

    [Fact]
    public void MaterializesAnEmptyPlaceholderWithNativeBulletAndInsertionStrike()
    {
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        using var edited = BrowserSlides.Apply(source, [new(0, -2, 0, "", new(List: "bullet", Strike: true))]);
        var shape = Assert.Single(Assert.Single(BrowserSlides.Read(edited).Slides).Shapes, shape => shape.Role == -2);
        Assert.Equal("bullet", Assert.Single(shape.Paragraphs).Format!.List);
        Assert.True(shape.Paragraphs[0].Format!.Strike);

        edited.Position = 0;
        using var filled = BrowserSlides.Apply(edited, [new(0, shape.Id, 0, "One\nTwo")]);
        var saved = Project(filled, shape.Id).Paragraphs[0];
        Assert.Equal("One\nTwo", saved.Text);
        Assert.Equal("bullet", saved.Format!.List);
        Assert.True(saved.Format.Strike);
        using var readback = PresentationDocument.Open(filled, false);
        AssertValid(readback);
        var paragraph = Assert.Single(TextBody(readback).Elements<A.Paragraph>());
        Assert.Equal("•", Assert.Single(paragraph.ParagraphProperties!.Elements<A.CharacterBullet>()).Char!.Value);
        Assert.Equal(2, paragraph.Elements<A.Run>().Count());
        Assert.Equal("sngStrike", Assert.Single(paragraph.Elements<A.Break>()).RunProperties!.Strike!.InnerText);
    }

    [Fact]
    public void ProtectsPictureBulletsAndFieldsAndRejectsUnknownListValues()
    {
        using var source = Import(body => body.Elements<A.Paragraph>().First().ParagraphProperties =
            new A.ParagraphProperties(new A.PictureBullet(new A.Blip { Embed = "rIdTestImage" })));
        var shape = Project(source);
        Assert.Null(shape.Paragraphs[0].Format!.List);
        Assert.True(shape.Paragraphs[1].ReadOnly);
        var edit = new BrowserSlideChange(0, shape.Id, 0, shape.Paragraphs[0].Text);
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(source, [edit with { Format = new(List: "number") }]));
        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(source, [edit with { Format = new(List: "picture") }]));
        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(source,
            [edit with { Paragraph = 1, Text = shape.Paragraphs[1].Text, Format = new(List: "bullet", Strike: true) }]));

        source.Position = 0;
        using var edited = BrowserSlides.Apply(source, [edit with { Format = new(Strike: true) }]);
        Assert.True(Project(edited).Paragraphs[0].Format!.Strike);
        using var readback = PresentationDocument.Open(edited, false);
        AssertValid(readback);
        var marker = Assert.Single(TextBody(readback).Descendants<A.PictureBullet>());
        Assert.Equal("rIdTestImage", marker.GetFirstChild<A.Blip>()!.Embed!.Value);
    }

    private static MemoryStream Import(Action<P.TextBody> configure)
    {
        var stream = new MemoryStream();
        stream.Write(SlidesTestDeck.CreateWithContent());
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, true))
            configure(TextBody(document));
        stream.Position = 0;
        return stream;
    }

    private static BrowserShape Project(MemoryStream stream, int id = SlidesTestDeck.TextShapeId)
    {
        stream.Position = 0;
        var shape = Assert.Single(Assert.Single(BrowserSlides.Read(stream).Slides).Shapes, shape => shape.Id == id);
        stream.Position = 0;
        return shape;
    }

    private static P.TextBody TextBody(PresentationDocument document) =>
        Assert.Single(Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.Descendants<P.TextBody>());

    private static void AssertValid(PresentationDocument document)
    {
        var errors = new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document).ToArray();
        Assert.True(errors.Length == 0, string.Join("\n", errors.Select(error => error.Description)));
    }
}
