using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWordPackageTests
{
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    [Fact]
    public void ReadAndEditDesktopWordRunsPreservesFormattingAcrossReopen()
    {
        using var input = CreateDocument("""
            <w:p>
              <w:proofErr w:type="spellStart"/>
              <w:r>
                <w:rPr>
                  <w:rFonts w:ascii="Aptos" w:hAnsi="Aptos" w:eastAsia="Yu Gothic"/>
                  <w:b/>
                  <w:color w:val="4472C4" w:themeColor="accent1" w:themeTint="BF"/>
                  <w:sz w:val="27"/>
                  <w:szCs w:val="28"/>
                  <w:lang w:val="da-DK" w:eastAsia="ja-JP"/>
                </w:rPr>
                <w:t xml:space="preserve">Første </w:t>
              </w:r>
              <w:proofErr w:type="spellEnd"/>
              <w:r>
                <w:rPr>
                  <w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>
                  <w:i/>
                  <w:color w:val="C00000"/>
                  <w:sz w:val="32"/>
                  <w:u w:val="single"/>
                  <w:lang w:val="en-GB"/>
                </w:rPr>
                <w:t>draft</w:t>
              </w:r>
            </w:p>
            """);
        var originalProperties = ReadRunProperties(input);

        var paragraph = Assert.Single(BrowserWord.Read(input));
        Assert.False(paragraph.ReadOnly);
        Assert.Collection(paragraph.Runs,
            run =>
            {
                Assert.Equal(0, run.SourceRun);
                Assert.Equal("Første ", run.Text);
                Assert.True(run.Bold);
                Assert.Equal("Aptos", run.Font);
                Assert.Equal(13.5, run.Size);
                Assert.Equal("#4472c4", run.Color, ignoreCase: true);
            },
            run =>
            {
                Assert.Equal(1, run.SourceRun);
                Assert.Equal("draft", run.Text);
                Assert.True(run.Italic);
                Assert.True(run.Underline);
                Assert.Equal("Georgia", run.Font);
                Assert.Equal(16d, run.Size);
                Assert.Equal("#c00000", run.Color, ignoreCase: true);
            });

        input.Position = 0;
        using var unchanged = BrowserWord.Apply(input, [paragraph]);
        Assert.Equal(input.ToArray(), unchanged.ToArray());

        input.Position = 0;
        using var saved = BrowserWord.Apply(input, [paragraph with
        {
            Runs = [paragraph.Runs[0] with { Text = "Anden " }, paragraph.Runs[1]]
        }]);
        Assert.Equal(originalProperties, ReadRunProperties(saved));

        var reopened = Assert.Single(BrowserWord.Read(saved));
        Assert.False(reopened.ReadOnly);
        Assert.Equal([paragraph.Runs[0] with { Text = "Anden " }, paragraph.Runs[1]], reopened.Runs);
        saved.Position = 0;
        using var savedAgain = BrowserWord.Apply(saved, [reopened with
        {
            Runs = [reopened.Runs[0], reopened.Runs[1] with { Text = "revision" }]
        }]);
        Assert.Equal(originalProperties, ReadRunProperties(savedAgain));

        var final = Assert.Single(BrowserWord.Read(savedAgain));
        Assert.False(final.ReadOnly);
        Assert.Equal([reopened.Runs[0], reopened.Runs[1] with { Text = "revision" }], final.Runs);
    }

    [Fact]
    public void ApplyPersistsChangedFormattingOnPartOfARunAndKeepsLanguage()
    {
        using var input = CreateDocument("""
            <w:p><w:r><w:rPr>
              <w:rFonts w:ascii="Aptos" w:hAnsi="Aptos"/>
              <w:color w:val="4472C4" w:themeColor="accent1"/>
              <w:sz w:val="24"/>
              <w:lang w:val="da-DK"/>
            </w:rPr><w:t>Plain reformatted</w:t></w:r></w:p>
            """);
        var paragraph = Assert.Single(BrowserWord.Read(input));
        Assert.False(paragraph.ReadOnly);
        var source = Assert.Single(paragraph.Runs);
        var prefix = source with { Text = "Plain " };
        var changed = source with
        {
            Text = "reformatted",
            Font = "Georgia",
            Size = 15.5,
            Color = "#1a2b3c",
            Bold = true
        };

        input.Position = 0;
        using var saved = BrowserWord.Apply(input, [paragraph with { Runs = [prefix, changed] }]);
        using (var document = WordprocessingDocument.Open(saved, isEditable: false))
        {
            var body = Assert.IsType<Body>(document.MainDocumentPart?.Document?.Body);
            Assert.Collection(body.Descendants<Run>(),
                run =>
                {
                    Assert.Equal("Plain ", run.InnerText);
                    Assert.Equal(ThemeColorValues.Accent1, run.RunProperties?.Color?.ThemeColor?.Value);
                    Assert.Equal("da-DK", run.RunProperties?.Languages?.Val?.Value);
                },
                run =>
                {
                    Assert.Equal("reformatted", run.InnerText);
                    var properties = Assert.IsType<RunProperties>(run.RunProperties);
                    Assert.Equal("Georgia", properties.RunFonts?.Ascii?.Value);
                    Assert.Equal("31", properties.FontSize?.Val?.Value);
                    Assert.Equal("1A2B3C", properties.Color?.Val?.Value, ignoreCase: true);
                    Assert.Null(properties.Color?.ThemeColor);
                    Assert.Equal("da-DK", properties.Languages?.Val?.Value);
                });
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
        }

        saved.Position = 0;
        var reopened = Assert.Single(BrowserWord.Read(saved));
        Assert.False(reopened.ReadOnly);
        Assert.Collection(reopened.Runs,
            run => Assert.Equal(prefix with { SourceRun = 0 }, run),
            run =>
            {
                Assert.Equal(changed.Color, run.Color, ignoreCase: true);
                Assert.Equal(changed with { Color = run.Color, SourceRun = 1 }, run);
            });
    }

    [Fact]
    public void ApplyClearsSourceRunFontAndPreservesLanguageAndAdjacentRuns()
    {
        using var input = CreateDocument("""
            <w:p>
              <w:r>
                <w:rPr><w:rFonts w:ascii="Calibri"/><w:b/><w:lang w:val="en-GB"/></w:rPr>
                <w:t xml:space="preserve">Before </w:t>
              </w:r>
              <w:r>
                <w:rPr>
                  <w:rFonts w:ascii="Aptos" w:hAnsi="Aptos" w:eastAsia="Yu Gothic" w:cs="Arial"
                    w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia"
                    w:cstheme="minorBidi"/>
                  <w:lang w:val="da-DK" w:eastAsia="ja-JP" w:bidi="ar-SA"/>
                </w:rPr>
                <w:t>Target</w:t>
              </w:r>
              <w:r>
                <w:rPr><w:rFonts w:ascii="Georgia"/><w:i/><w:lang w:val="fr-FR"/></w:rPr>
                <w:t xml:space="preserve"> after</w:t>
              </w:r>
            </w:p>
            """);
        var originalProperties = ReadRunProperties(input);
        var paragraph = Assert.Single(BrowserWord.Read(input));
        Assert.False(paragraph.ReadOnly);
        Assert.Equal("Aptos", paragraph.Runs[1].Font);
        var changed = paragraph.Runs[1] with { Font = null };

        input.Position = 0;
        using var saved = BrowserWord.Apply(input, [paragraph with
        {
            Runs = [paragraph.Runs[0], changed, paragraph.Runs[2]]
        }]);

        var reopened = Assert.Single(BrowserWord.Read(saved));
        Assert.False(reopened.ReadOnly);
        Assert.Equal([paragraph.Runs[0], changed, paragraph.Runs[2]], reopened.Runs);

        var savedProperties = ReadRunProperties(saved);
        Assert.Equal(originalProperties[0], savedProperties[0]);
        var changedProperties = new RunProperties(savedProperties[1]);
        Assert.Null(changedProperties.RunFonts);
        var languages = Assert.IsType<Languages>(changedProperties.Languages);
        Assert.Equal("da-DK", languages.Val?.Value);
        Assert.Equal("ja-JP", languages.EastAsia?.Value);
        Assert.Equal("ar-SA", languages.Bidi?.Value);
        Assert.Equal(originalProperties[2], savedProperties[2]);
    }

    [Fact]
    public void ApplyCreatesAndReopensBulletAndNumberedLists()
    {
        using var input = CreateDocument("""<w:p><w:r><w:t>Agenda</w:t></w:r></w:p>""");
        var agenda = Assert.Single(BrowserWord.Read(input)) with { Style = "heading1" };
        var bullet = new BrowserParagraph(null, "normal", "left", [new("Bring notes")], List: "bullet");
        var firstItem = new BrowserParagraph(null, "normal", "left", [new("Review draft")], List: "ordered");
        var secondItem = firstItem with { Runs = [new("Record decisions")] };

        input.Position = 0;
        using var saved = BrowserWord.Apply(input, [agenda, bullet, firstItem, secondItem]);
        var numbering = AssertListPackage(saved, "Record decisions");

        var reopened = BrowserWord.Read(saved);
        Assert.Equal([null, "bullet", "ordered", "ordered"], reopened.Select(paragraph => paragraph.List));
        Assert.All(reopened, paragraph => Assert.False(paragraph.ReadOnly));
        var secondRun = Assert.Single(reopened[^1].Runs);
        reopened[^1] = reopened[^1] with { Runs = [secondRun with { Text = "Share decisions" }] };

        saved.Position = 0;
        using var savedAgain = BrowserWord.Apply(saved, reopened);
        Assert.Equal(numbering, AssertListPackage(savedAgain, "Share decisions"));
        var final = BrowserWord.Read(savedAgain);
        Assert.Equal([null, "bullet", "ordered", "ordered"], final.Select(paragraph => paragraph.List));
        Assert.Equal("Share decisions", Assert.Single(final[^1].Runs).Text);
    }

    [Fact]
    public void ApplyRejectsEditsToProtectedDocumentsWithFormattedText()
    {
        using var input = CreateDocument("""
            <w:p><w:r><w:rPr><w:color w:val="C00000"/></w:rPr><w:t>Protected text</w:t></w:r></w:p>
            """, settingsXml: """
            <w:documentProtection w:edit="readOnly" w:enforcement="1"/>
            """);
        var original = input.ToArray();
        var paragraph = Assert.Single(BrowserWord.Read(input));
        Assert.True(paragraph.ReadOnly);
        Assert.Equal("Protected text", Assert.Single(paragraph.Runs).Text);

        input.Position = 0;
        var changed = paragraph with { ReadOnly = false, Runs = [new("Replacement")] };
        Assert.Throws<InvalidDataException>(() => BrowserWord.Apply(input, [changed]));
        Assert.Equal(original, input.ToArray());
    }

    [Fact]
    public void ApplyPreservesReadOnlyBlocksAndUnrelatedPartsWhenEditingText()
    {
        using var input = CreateDocument();
        using var referenceStream = new MemoryStream(input.ToArray());
        using var original = WordprocessingDocument.Open(referenceStream, isEditable: false);
        var originalBody = Assert.IsType<Body>(original.MainDocumentPart?.Document?.Body);
        var originalTable = Assert.Single(originalBody.Elements<Table>()).OuterXml;
        var originalField = Assert.Single(originalBody.Descendants<SimpleField>()).OuterXml;
        var originalSection = Assert.Single(originalBody.Elements<SectionProperties>()).OuterXml;

        var paragraphs = BrowserWord.Read(input);
        Assert.Collection(paragraphs,
            paragraph =>
            {
                Assert.Equal(0, paragraph.Source);
                Assert.False(paragraph.ReadOnly);
                Assert.Equal("Before table", Assert.Single(paragraph.Runs).Text);
            },
            paragraph =>
            {
                Assert.Equal(1, paragraph.Source);
                Assert.True(paragraph.ReadOnly);
                Assert.Equal("Cell content", Assert.Single(paragraph.Runs).Text);
            },
            paragraph =>
            {
                Assert.Equal(2, paragraph.Source);
                Assert.True(paragraph.ReadOnly);
                Assert.Equal("1", Assert.Single(paragraph.Runs).Text);
            },
            paragraph =>
            {
                Assert.Equal(3, paragraph.Source);
                Assert.False(paragraph.ReadOnly);
            });

        var revised = paragraphs[3] with { Runs = [new("After field\nNext line")] };
        input.Position = 0;
        using var updated = BrowserWord.Apply(input, [paragraphs[0], paragraphs[1], paragraphs[2], revised]);
        Assert.Equal(0, updated.Position);
        using var reopened = WordprocessingDocument.Open(updated, isEditable: false);
        var body = Assert.IsType<Body>(reopened.MainDocumentPart?.Document?.Body);
        Assert.Collection(body.ChildElements,
            block => Assert.Equal("Before table", Assert.IsType<Paragraph>(block).InnerText),
            block => Assert.Equal(originalTable, Assert.IsType<Table>(block).OuterXml),
            block => Assert.Equal(originalField, Assert.Single(Assert.IsType<Paragraph>(block).Elements<SimpleField>()).OuterXml),
            block =>
            {
                var paragraph = Assert.IsType<Paragraph>(block);
                Assert.Equal(new[] { "After field", "Next line" }, paragraph.Descendants<Text>().Select(text => text.Text));
                Assert.Single(paragraph.Descendants<Break>());
            },
            block => Assert.Equal(originalSection, Assert.IsType<SectionProperties>(block).OuterXml));
        Assert.Equal("CellBridge tests", reopened.ExtendedFilePropertiesPart?.Properties?.GetFirstChild<Company>()?.Text);
    }

    [Fact]
    public void ApplyRejectsChangingDroppingOrReorderingReadOnlyBlocks()
    {
        using var input = CreateDocument();
        var paragraphs = BrowserWord.Read(input);
        var first = paragraphs[0];
        var table = paragraphs[1];
        var field = paragraphs[2];
        var last = paragraphs[3];

        Reject([first, table with { ReadOnly = false, Runs = [new("Replacement")] }, field, last]);
        Reject([first, table with { Runs = [new("Replacement preview")] }, field, last]);
        Reject([first, field, last]);
        Reject([first, field, table, last]);
        Reject([first, first, table, field, last]);

        void Reject(BrowserParagraph[] proposed)
        {
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => BrowserWord.Apply(input, proposed));
        }
    }

    [Fact]
    public void ReadShowsOnlyVisibleBodyTextAndApplyPreservesUnsupportedParagraphs()
    {
        using var input = CreateDocument("""
            <w:p>
              <w:pPr><w:pStyle w:val="Custom"/></w:pPr>
              <w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t xml:space="preserve">Before </w:t></w:r>
              <w:del w:id="1" w:author="Test"><w:r><w:delText>Deleted</w:delText><w:t>Deleted text</w:t></w:r></w:del>
              <w:moveFrom w:id="2" w:author="Test"><w:r><w:t>Moved out</w:t></w:r></w:moveFrom>
              <w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden</w:t></w:r>
              <w:r><w:rPr><w:webHidden/></w:rPr><w:t>Web hidden</w:t></w:r>
              <w:r><w:rPr><w:specVanish/></w:rPr><w:t>Special hidden</w:t></w:r>
              <w:r><w:rPr><w:rStyle w:val="InheritedHidden"/></w:rPr><w:t>Hidden by style</w:t></w:r>
              <w:r><w:rPr><w:rStyle w:val="Missing"/></w:rPr><w:t>Unknown style</w:t></w:r>
              <w:hyperlink w:anchor="example"><w:r><w:t>link</w:t></w:r></w:hyperlink>
              <w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>Drawing text</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r>
              <w:r><w:tab/><w:fldChar w:fldCharType="begin"/></w:r>
              <w:r><w:instrText>PAGE</w:instrText><w:t>Field instruction text</w:t></w:r>
              <w:r><w:fldChar w:fldCharType="separate"/><w:t>4</w:t><w:fldChar w:fldCharType="end"/><w:br/></w:r>
              <w:ins w:id="3" w:author="Test"><w:r><w:t>Inserted</w:t></w:r></w:ins>
            </w:p>
            <w:p><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>Editable color</w:t></w:r></w:p>
            """, """
            <w:style w:type="paragraph" w:styleId="Custom"><w:name w:val="Custom"/></w:style>
            <w:style w:type="character" w:styleId="Hidden"><w:rPr><w:vanish/></w:rPr></w:style>
            <w:style w:type="character" w:styleId="InheritedHidden"><w:basedOn w:val="Hidden"/></w:style>
            """);

        using var referenceStream = new MemoryStream(input.ToArray());
        using var original = WordprocessingDocument.Open(referenceStream, isEditable: false);
        var originalBody = Assert.IsType<Body>(original.MainDocumentPart?.Document?.Body);
        var originalRestricted = originalBody.Elements<Paragraph>().First().OuterXml;

        var paragraphs = BrowserWord.Read(input);
        Assert.Equal(2, paragraphs.Length);
        var paragraph = paragraphs[0];
        Assert.Equal(0, paragraph.Source);
        Assert.True(paragraph.ReadOnly);
        Assert.Equal("Before link\t4\nInserted", Assert.Single(paragraph.Runs).Text);

        var editable = paragraphs[1];
        Assert.False(editable.ReadOnly);
        var run = Assert.Single(editable.Runs);
        Assert.Equal("#ff0000", run.Color, ignoreCase: true);
        input.Position = 0;
        using var saved = BrowserWord.Apply(input, [paragraph, editable with { Runs = [run with { Text = "Edited color" }] }]);
        using var reopened = WordprocessingDocument.Open(saved, isEditable: false);
        var body = Assert.IsType<Body>(reopened.MainDocumentPart?.Document?.Body);
        Assert.Collection(body.Elements<Paragraph>(),
            restricted => Assert.Equal(originalRestricted, restricted.OuterXml),
            edited => Assert.Equal("Edited color", edited.InnerText));
    }

    [Fact]
    public void ReadShowsTableCellsAndRowsWithVisibleParagraphText()
    {
        using var input = CreateDocument("""
            <w:tbl>
              <w:tr>
                <w:tc><w:p><w:r><w:t>A1</w:t></w:r></w:p><w:p><w:r><w:t>Second paragraph</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc>
              </w:tr>
              <w:tr>
                <w:trPr><w:del w:id="1" w:author="Test"/></w:trPr>
                <w:tc><w:p><w:r><w:t>Deleted row</w:t></w:r></w:p></w:tc>
              </w:tr>
              <w:tr>
                <w:tc><w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden cell text</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>B2</w:t></w:r></w:p></w:tc>
              </w:tr>
            </w:tbl>
            """);

        var table = Assert.Single(BrowserWord.Read(input));
        Assert.Equal(0, table.Source);
        Assert.True(table.ReadOnly);
        Assert.Equal("A1\nSecond paragraph\tB1\n\tB2", Assert.Single(table.Runs).Text);
    }

    [Fact]
    public void ReadUsesPlaceholdersForHiddenOrUnresolvedStylesAndCrossParagraphFields()
    {
        using var input = CreateDocument("""
            <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Hidden heading</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="Missing"/></w:pPr><w:r><w:t>Unknown visibility</w:t></w:r></w:p>
            <w:tbl>
              <w:tblPr><w:tblStyle w:val="ConditionalHidden"/></w:tblPr>
              <w:tr><w:tc><w:p><w:r><w:t>Hidden by table style</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
            <w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p>
            <w:p><w:r><w:t>Cross-paragraph instruction</w:t></w:r></w:p>
            <w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
            <w:p><w:r><w:t>Editable again</w:t></w:r></w:p>
            """, """
            <w:style w:type="paragraph" w:styleId="Heading1"><w:basedOn w:val="HiddenBase"/></w:style>
            <w:style w:type="paragraph" w:styleId="HiddenBase"><w:rPr><w:vanish/></w:rPr></w:style>
            <w:style w:type="table" w:styleId="ConditionalHidden">
              <w:tblStylePr w:type="firstRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr>
            </w:style>
            """);

        var paragraphs = BrowserWord.Read(input);
        Assert.All(paragraphs[..^1], paragraph => Assert.True(paragraph.ReadOnly));
        Assert.False(paragraphs[^1].ReadOnly);
        Assert.Equal(["Word content", "Word content", "Table", "Word content", "Word content", "Word content", "Editable again"],
            paragraphs.Select(paragraph => Assert.Single(paragraph.Runs).Text));
    }

    [Theory]
    [InlineData("<w:docDefaults><w:rPrDefault><w:rPr><w:vanish/></w:rPr></w:rPrDefault></w:docDefaults>")]
    [InlineData("<w:style w:type='character' w:styleId='DefaultFont' w:default='1'><w:rPr><w:vanish/></w:rPr></w:style>")]
    [InlineData("<w:style w:type='paragraph' w:styleId='Normal' w:default='1'><w:rPr><w:vanish/></w:rPr></w:style>")]
    public void ReadUsesPlaceholdersForTextHiddenByDefaults(string stylesXml)
    {
        using var input = CreateDocument("<w:p><w:r><w:t>Hidden by default</w:t></w:r></w:p>", stylesXml);

        var paragraph = Assert.Single(BrowserWord.Read(input));
        Assert.True(paragraph.ReadOnly);
        Assert.Equal("Word content", Assert.Single(paragraph.Runs).Text);
    }

    private static string[] ReadRunProperties(MemoryStream stream)
    {
        using var copy = new MemoryStream(stream.ToArray());
        using var package = WordprocessingDocument.Open(copy, isEditable: false);
        var body = Assert.IsType<Body>(package.MainDocumentPart?.Document?.Body);
        return body.Descendants<Run>()
            .Select(run => Assert.IsType<RunProperties>(run.RunProperties).OuterXml)
            .ToArray();
    }

    private static string AssertListPackage(MemoryStream stream, string lastItem)
    {
        using var copy = new MemoryStream(stream.ToArray());
        using var document = WordprocessingDocument.Open(copy, isEditable: false);
        var main = Assert.IsType<MainDocumentPart>(document.MainDocumentPart);
        var body = Assert.IsType<Body>(main.Document?.Body);
        var numbering = Assert.IsType<Numbering>(main.NumberingDefinitionsPart?.Numbering);
        var paragraphs = body.Elements<Paragraph>().ToArray();
        Assert.Equal(["Agenda", "Bring notes", "Review draft", lastItem], paragraphs.Select(item => item.InnerText));
        Assert.Equal("Heading1", paragraphs[0].ParagraphProperties?.ParagraphStyleId?.Val?.Value);
        Assert.NotNull(main.StyleDefinitionsPart?.Styles);
        Assert.Null(paragraphs[0].ParagraphProperties?.NumberingProperties);

        var bulletId = AssertListLevel(paragraphs[1], NumberFormatValues.Bullet);
        var firstId = AssertListLevel(paragraphs[2], NumberFormatValues.Decimal);
        var secondId = AssertListLevel(paragraphs[3], NumberFormatValues.Decimal);
        Assert.NotEqual(bulletId, firstId);
        Assert.Equal(firstId, secondId);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
        return numbering.OuterXml;

        int AssertListLevel(Paragraph paragraph, NumberFormatValues format)
        {
            var properties = Assert.IsType<NumberingProperties>(paragraph.ParagraphProperties?.NumberingProperties);
            var levelIndex = properties.NumberingLevelReference?.Val?.Value ?? 0;
            Assert.Equal(0, levelIndex);
            var id = Assert.IsType<int>(properties.NumberingId?.Val?.Value);
            Assert.True(id > 0);
            var instance = Assert.Single(numbering.Elements<NumberingInstance>(), item => item.NumberID?.Value == id);
            var abstractId = Assert.IsType<int>(instance.AbstractNumId?.Val?.Value);
            var definition = Assert.Single(numbering.Elements<AbstractNum>(), item => item.AbstractNumberId?.Value == abstractId);
            var level = Assert.Single(definition.Elements<Level>(), item => item.LevelIndex?.Value == levelIndex);
            Assert.Equal(format, level.NumberingFormat?.Val?.Value);
            Assert.False(string.IsNullOrWhiteSpace(level.LevelText?.Val?.Value));
            if (format == NumberFormatValues.Decimal)
            {
                Assert.Contains("%1", level.LevelText?.Val?.Value);
                Assert.Equal(1, level.StartNumberingValue?.Val?.Value);
            }
            return id;
        }
    }

    private static MemoryStream CreateDocument(string bodyXml, string? stylesXml = null, string? settingsXml = null)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new Document(new Body($"""<w:body xmlns:w="{WordNamespace}">{bodyXml}</w:body>"""));
            if (stylesXml is not null)
                main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles($"""<w:styles xmlns:w="{WordNamespace}">{stylesXml}</w:styles>""");
            if (settingsXml is not null)
                main.AddNewPart<DocumentSettingsPart>().Settings = new Settings($"""<w:settings xmlns:w="{WordNamespace}">{settingsXml}</w:settings>""");
        }
        stream.Position = 0;
        return stream;
    }

    private static MemoryStream CreateDocument()
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            document.AddExtendedFilePropertiesPart().Properties = new Properties(new Company("CellBridge tests"));
            main.Document = new Document(new Body(
                TextParagraph("Before table"),
                new Table(
                    new TableProperties(),
                    new TableGrid(new GridColumn { Width = "1200" }),
                    new TableRow(new TableCell(TextParagraph("Cell content")))),
                new Paragraph(new SimpleField(new Run(new Text("1"))) { Instruction = "PAGE" }),
                TextParagraph("After field"),
                new SectionProperties(new PageSize { Width = 11906U, Height = 16838U })));
        }
        stream.Position = 0;
        return stream;
    }

    private static Paragraph TextParagraph(string text) => new(new Run(new Text(text)));
}
