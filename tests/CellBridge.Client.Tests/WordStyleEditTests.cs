using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.Client.Tests;

public sealed class WordStyleEditTests
{
    private static readonly XNamespace Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    [Fact]
    public void KeepsTheBuiltInGalleryAfterTheFirstHeadingSave()
    {
        using var input = CreateSimplePackage();
        var blank = WordEditingPackage.ReadView(input);
        Assert.Empty(blank.Layout.Styles);
        Assert.True(blank.Layout.UseBasicStyles);

        blank.Paragraphs[0] = blank.Paragraphs[0] with { Style = "heading1" };
        input.Position = 0;
        using var firstSave = WordEditingPackage.Apply(input, blank.Paragraphs);
        var partial = WordEditingPackage.ReadView(firstSave);
        Assert.Equal(new[] { "Normal", "Heading1" }, StyleIds(firstSave));
        Assert.Equal(new[] { "Normal", "Heading1", "Heading2", "Heading3", "Quote" },
            partial.Layout.Styles.Select(style => style.Id));
        Assert.All(partial.Layout.Styles, style => Assert.True(style.CanApply && style.Editable));
        Assert.True(partial.Layout.Blocks[1].Paragraph?.CanApplyStyle);
        var heading = partial.Layout.Styles[2];
        Assert.Equal("heading 2", heading.Name);
        Assert.Equal(15, heading.Paragraph?.Size);
        Assert.True(heading.Paragraph?.Bold);
        Assert.True(heading.Paragraph?.KeepNext);
        Assert.Equal(2, heading.Paragraph?.OutlineLevel);
        Assert.False(heading.CanEditOutlineLevel);
        Assert.Equal(18, partial.Layout.Styles[4].Paragraph?.Left);
        Assert.True(partial.Layout.Styles[4].Paragraph?.Italic);

        partial.Paragraphs[2] = partial.Paragraphs[2] with { Runs = [new WordRunProjection("Edited body")] };
        firstSave.Position = 0;
        using var textSave = WordEditingPackage.Apply(firstSave, partial.Paragraphs);
        Assert.Equal(ReadPart(firstSave, "word/styles.xml"), ReadPart(textSave, "word/styles.xml"));
        textSave.Position = 0;
        using var secondSave = WordEditingPackage.EditStyle(textSave, new("applyStyle", "Heading2", [1]));
        var reopened = WordEditingPackage.ReadView(secondSave);
        Assert.Equal(new[] { "Normal", "Heading1", "Heading2" }, StyleIds(secondSave));
        Assert.Equal(partial.Layout.Styles, reopened.Layout.Styles);
        Assert.Equal("heading2", reopened.Paragraphs[1].Style);
        Assert.Equal(heading.Paragraph, reopened.Layout.Blocks[1].Paragraph! with { CanApplyStyle = false });
        foreach (var index in new[] { 0, 2 })
            Assert.True(XNode.DeepEquals(ReadBody(textSave)[index], ReadBody(secondSave)[index]));
        Assert.Equal(OtherStyles(firstSave, "Heading2"), OtherStyles(secondSave, "Heading2"));
        AssertValid(secondSave);
    }

    [Theory]
    [InlineData(null, "w:val=\"Heading1\"")]
    [InlineData("""<w:style w:type="character" w:styleId="Emphasis"/>""", "val=\" Heading1 \"")]
    public void MissingStyleDefinitionsDoNotActivateDanglingHeaderReferences(string? styles, string styleReference)
    {
        using var input = CreateSimplePackage(styles,
            header: $"""<w:p><w:pPr><w:pStyle {styleReference}/></w:pPr><w:r><w:t>Untouched</w:t></w:r></w:p>""");
        var view = WordEditingPackage.ReadView(input);
        Assert.False(view.Layout.UseBasicStyles);
        Assert.Equal(new[] { "Normal", "Heading2", "Heading3", "Quote" }, view.Layout.Styles.Select(style => style.Id));
        Assert.All(view.Layout.Styles, style => Assert.True(style.CanApply && style.Editable));

        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input, new("applyStyle", "Heading1", [0])));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input,
            new("updateStyle", "Heading1", Properties: new(Size: 22))));

        view.Paragraphs[0] = view.Paragraphs[0] with { Style = "heading2" };
        view.Paragraphs[1] = view.Paragraphs[1] with { Style = "heading1" };
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.Apply(input, view.Paragraphs));

        view.Paragraphs[1] = view.Paragraphs[1] with { Style = "normal" };
        input.Position = 0;
        using var direct = WordEditingPackage.Apply(input, view.Paragraphs);
        input.Position = 0;
        using var native = WordEditingPackage.EditStyle(input, new("applyStyle", "Heading2", [0]));
        foreach (var output in new[] { direct, native })
        {
            var reopened = WordEditingPackage.ReadView(output);
            Assert.Equal(view.Layout.Styles, reopened.Layout.Styles);
            Assert.Equal("heading2", reopened.Paragraphs[0].Style);
            Assert.DoesNotContain("Heading1", StyleIds(output));
            Assert.Null(ReadStyle(output, "Normal").Attribute(Word + "default"));
            Assert.Equal(ReadPart(input, "word/header1.xml"), ReadPart(output, "word/header1.xml"));
            Assert.True(XNode.DeepEquals(ReadBody(input)[1], ReadBody(output)[1]));
        }
    }

    [Fact]
    public void DanglingNormalInAStylelessFileDisablesTheGalleryAndStillAllowsTextEdits()
    {
        using var input = CreateSimplePackage(
            header: """<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr><w:r><w:t>Untouched</w:t></w:r></w:p>""");
        var view = WordEditingPackage.ReadView(input);
        Assert.Empty(view.Layout.Styles);
        Assert.False(view.Layout.UseBasicStyles);
        Assert.False(view.Layout.Blocks[0].Paragraph?.CanApplyStyle is true);

        view.Paragraphs[0] = view.Paragraphs[0] with { Style = "quote" };
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.Apply(input, view.Paragraphs));

        view.Paragraphs[0] = view.Paragraphs[0] with { Style = "normal", Runs = [new WordRunProjection("Edited body")] };
        input.Position = 0;
        using var output = WordEditingPackage.Apply(input, view.Paragraphs);
        var reopened = WordEditingPackage.ReadView(output);
        Assert.Equal("Edited body", Assert.Single(reopened.Paragraphs[0].Runs).Text);
        Assert.False(reopened.Layout.UseBasicStyles);
        Assert.Empty(reopened.Layout.Styles);
        Assert.Equal(ReadPart(input, "word/header1.xml"), ReadPart(output, "word/header1.xml"));
    }

    [Fact]
    public void EditsAMissingHeadingWithItsImportedBaseAndLeavesOtherStylesAndParagraphsAlone()
    {
        using var input = CreatePackage();
        var view = WordEditingPackage.ReadView(input);
        Assert.Equal(new[] { "Normal", "Heading1", "Heading2", "Heading3", "Quote" },
            view.Layout.Styles.Take(5).Select(style => style.Id));
        var heading = view.Layout.Styles[3];
        Assert.Equal(13, heading.Paragraph?.Size);
        Assert.Equal(1.25, heading.Paragraph?.LineHeight);
        Assert.Contains(view.Layout.Styles, style => style.Id == "Note" && style.CanApply);
        Assert.Contains(view.Layout.Styles, style => style.Id == "Locked" && !style.Editable && !style.CanApply);

        input.Position = 0;
        using var unchanged = WordEditingPackage.EditStyle(input, new("updateStyle", "Heading3", Properties: new(Size: 13)));
        Assert.Equal(input.ToArray(), unchanged.ToArray());

        input.Position = 0;
        using var updated = WordEditingPackage.EditStyle(input, new("updateStyle", "Heading3",
            Properties: new(Size: 21, BeforeTwips: 180, Italic: true, Align: "center")));
        var reopened = WordEditingPackage.ReadView(updated);
        var edited = Assert.Single(reopened.Layout.Styles, style => style.Id == "Heading3");
        Assert.Equal(21, edited.Paragraph?.Size);
        Assert.Equal(9, edited.Paragraph?.Before);
        Assert.Equal(1.25, edited.Paragraph?.LineHeight);
        Assert.True(edited.Paragraph?.Italic);
        Assert.Equal("center", edited.Align);
        Assert.Equal(ReadPart(input, "word/document.xml"), ReadPart(updated, "word/document.xml"));
        Assert.Equal(OtherStyles(input, "Heading3"), OtherStyles(updated, "Heading3"));
        Assert.Equal(StyleIds(input).Append("Heading3"), StyleIds(updated));
        AssertValid(updated);
    }

    [Fact]
    public void WritesOnlyTheSelectedBuiltInAndItsMissingBase()
    {
        using var input = CreateSimplePackage("""
            <w:style w:type="paragraph" w:styleId="Custom" w:customStyle="1"><w:name w:val="Custom"/></w:style>
            """);
        var view = WordEditingPackage.ReadView(input);
        var quote = Assert.Single(view.Layout.Styles, style => style.Id == "Quote");
        Assert.True(quote.CanApply);

        input.Position = 0;
        using var output = WordEditingPackage.EditStyle(input, new("applyStyle", "Quote", [1]));
        var reopened = WordEditingPackage.ReadView(output);
        Assert.Equal(new[] { "Custom", "Normal", "Quote" }, StyleIds(output));
        Assert.Null(ReadStyle(output, "Normal").Attribute(Word + "default"));
        Assert.Equal("Normal", (string?)ReadStyle(output, "Quote").Element(Word + "basedOn")?.Attribute(Word + "val"));
        Assert.Equal(view.Layout.Styles, reopened.Layout.Styles);
        Assert.Null(reopened.Layout.Blocks[0].Paragraph?.StyleId);
        Assert.Equal("Quote", reopened.Layout.Blocks[1].Paragraph?.StyleId);
        Assert.True(XNode.DeepEquals(ReadBody(input)[0], ReadBody(output)[0]));
        Assert.True(XNode.DeepEquals(ReadStyle(input, "Custom"), ReadStyle(output, "Custom")));
        AssertValid(output);
    }

    [Fact]
    public void KeepsImportedStylesAndDoesNotActivateConflictsOrDanglingStoryReferences()
    {
        using var input = CreateSimplePackage("""
            <w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/></w:style>
            <w:style w:type="paragraph" w:styleId="ImportedTitle">
              <w:name w:val="heading 1"/><w:rPr><w:sz w:val="44"/></w:rPr>
            </w:style>
            <w:style w:type="paragraph" w:styleId="SideNote" w:customStyle="1">
              <w:name w:val="Side note"/><w:aliases w:val="Remark, Heading 3"/>
            </w:style>
            <w:style w:type="character" w:styleId="QUOTE"><w:rPr><w:i/></w:rPr></w:style>
            """, header: """<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Untouched</w:t></w:r></w:p>""");
        var styles = WordEditingPackage.ReadView(input).Layout.Styles;
        Assert.Equal(new[] { "Normal", "ImportedTitle", "SideNote" }, styles.Select(style => style.Id));
        Assert.Equal(22, styles[1].Paragraph?.Size);
        Assert.All(styles, style => Assert.True(style.CanApply && style.Editable));
        foreach (var id in new[] { "Heading1", "Heading2", "Heading3", "Quote" })
        {
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input, new("applyStyle", id, [0])));
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input,
                new("updateStyle", id, Properties: new(Size: 22))));
        }
    }

    [Theory]
    [InlineData("<w:locked/>", false)]
    [InlineData("<w:rPr><w:vanish/></w:rPr>", false)]
    [InlineData("<w:pPr><w:numPr><w:numId w:val=\"1\"/></w:numPr></w:pPr>", true)]
    public void DoesNotOfferBuiltInsThatWouldInheritAnUnsafeBase(string normalProperties, bool editable)
    {
        using var input = CreateSimplePackage($"""
            <w:style w:type="paragraph" w:styleId="Normal" w:default="1">
              <w:name w:val="Normal"/>{normalProperties}
            </w:style>
            """);
        var normal = Assert.Single(WordEditingPackage.ReadView(input).Layout.Styles);
        Assert.Equal("Normal", normal.Id);
        Assert.Equal(editable, normal.Editable);
        Assert.False(normal.CanApply);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input, new("applyStyle", "Heading2", [0])));
    }

    [Theory]
    [InlineData("<w:documentProtection w:edit=\"readOnly\" w:enforcement=\"1\"/>")]
    [InlineData("<w:trackRevisions/>")]
    public void DoesNotOfferMissingBuiltInsWhenStyleEditsAreBlocked(string settings)
    {
        using var input = CreateSimplePackage("""
            <w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/></w:style>
            """, settings);
        var normal = Assert.Single(WordEditingPackage.ReadView(input).Layout.Styles);
        Assert.False(normal.CanApply);
        Assert.False(normal.Editable);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input,
            new("updateStyle", "Heading2", Properties: new(Size: 22))));
    }

    [Fact]
    public void RespectsLatentStyleRestrictionsAndKeepsDanglingStyleBasesUnresolved()
    {
        using var input = CreateSimplePackage("""
            <w:latentStyles>
              <w:lsdException w:name="heading 1" w:locked="1"/>
              <w:lsdException w:name="heading 2" w:semiHidden="1"/>
            </w:latentStyles>
            <w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/></w:style>
            <w:style w:type="paragraph" w:styleId="Imported"><w:basedOn w:val="Heading3"/></w:style>
            """);
        var styles = WordEditingPackage.ReadView(input).Layout.Styles;
        Assert.Equal(new[] { "Normal", "Quote", "Imported" }, styles.Select(style => style.Id));
        Assert.False(styles[2].CanApply);
        foreach (var id in new[] { "Heading1", "Heading2", "Heading3" })
        {
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input,
                new("updateStyle", id, Properties: new(Size: 22))));
        }
    }

    [Fact]
    public void ReservesStyleIdsAndNamesInBothMarkupCompatibilityBranches()
    {
        using var input = CreateSimplePackage("""
            <w:style w:type="paragraph" w:styleId="Normal" w:default="1"/>
            <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                                 xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
              <mc:Choice Requires="w14">
                <w:style w:type="paragraph" w:styleId="Heading2"/>
              </mc:Choice>
              <mc:Fallback>
                <w:style w:type="paragraph" w:styleId="Imported"><w:name w:val="heading 3"/></w:style>
              </mc:Fallback>
            </mc:AlternateContent>
            """);
        Assert.Equal(new[] { "Normal", "Heading1", "Quote" },
            WordEditingPackage.ReadView(input).Layout.Styles.Select(s => s.Id));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input, new("applyStyle", "Heading2", [0])));
        input.Position = 0;
        using var output = WordEditingPackage.EditStyle(input, new("applyStyle", "Quote", [0]));
        var alternate = XNamespace.Get("http://schemas.openxmlformats.org/markup-compatibility/2006") + "AlternateContent";
        Assert.True(XNode.DeepEquals(ReadXml(input, "word/styles.xml").Element(alternate),
            ReadXml(output, "word/styles.xml").Element(alternate)));
    }

    [Fact]
    public void ReservesAlternativeNamesAndAliasesWithinAnImportedStyle()
    {
        using var input = CreateSimplePackage("""
            <w:style w:type="paragraph" w:styleId="Normal" w:default="1"/>
            <w:style w:type="paragraph" w:styleId="Imported">
              <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                                   xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
                <mc:Choice Requires="w14"><w:name w:val="heading 2"/></mc:Choice>
                <mc:Fallback><w:aliases w:val="Other title, Heading 3"/></mc:Fallback>
              </mc:AlternateContent>
            </w:style>
            """);
        var gallery = WordEditingPackage.ReadView(input).Layout.Styles;
        Assert.Contains(gallery, style => style.Id == "Heading1");
        foreach (var id in new[] { "Heading2", "Heading3" })
        {
            Assert.DoesNotContain(gallery, style => style.Id == id);
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input, new("applyStyle", id, [0])));
        }
    }

    [Theory]
    [InlineData(4077, true)]
    [InlineData(4078, false)]
    public void CountsCharacterStylesAndAGeneratedBaseAgainstTheWordLimit(int characters, bool spaceForNormal)
    {
        var styles = string.Concat(Enumerable.Range(1, characters).Select(index =>
            $"""<w:style w:type="character" w:styleId="C{index}"/>"""));
        using var input = CreateSimplePackage("""<w:style w:type="paragraph" w:styleId="Custom"/>""" + styles);
        var gallery = WordEditingPackage.ReadView(input).Layout.Styles;
        Assert.Equal(spaceForNormal, gallery.Any(style => style.Id == "Normal"));
        Assert.DoesNotContain(gallery, style => style.Id == "Heading1");
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input, new("applyStyle", "Heading1", [0])));
        if (!spaceForNormal) return;
        input.Position = 0;
        using var output = WordEditingPackage.EditStyle(input, new("applyStyle", "Normal", [1]));
        Assert.Equal(4079, StyleIds(output).Length);
        Assert.Equal("Normal", WordEditingPackage.ReadView(output).Layout.Blocks[1].Paragraph?.StyleId);
        Assert.True(XNode.DeepEquals(ReadBody(input)[0], ReadBody(output)[0]));
    }

    [Fact]
    public void KeepsNativeEntriesWithinTheGalleryLimit()
    {
        var styles = string.Concat(Enumerable.Range(1, 1_023).Select(index =>
            $"""<w:style w:type="paragraph" w:styleId="Custom{index}" w:customStyle="1"/>"""));
        using var input = CreateSimplePackage(styles);
        var initial = WordEditingPackage.ReadView(input).Layout.Styles;
        Assert.Equal(1_024, initial.Length);
        Assert.Equal("Normal", initial[0].Id);
        Assert.Equal("Custom1023", initial[^1].Id);

        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input, new("applyStyle", "Heading2", [0])));
        input.Position = 0;
        using var output = WordEditingPackage.EditStyle(input, new("applyStyle", "Normal", [0]));
        var reopened = WordEditingPackage.ReadView(output).Layout.Styles;
        Assert.Equal(initial, reopened);
    }

    [Fact]
    public void AppliesNativeStyleToSeveralParagraphsAndPreservesItAcrossTextEdits()
    {
        using var input = CreatePackage();
        var view = WordEditingPackage.ReadView(input);
        Assert.Equal("heading2", view.Paragraphs[0].Style);
        Assert.Equal("Lead", view.Layout.Blocks[0].Paragraph?.StyleId);
        Assert.Equal("Normal", view.Layout.Blocks[2].Paragraph?.StyleId);
        Assert.True(view.Layout.Blocks[0].Paragraph?.CanApplyStyle);
        Assert.False(view.Layout.Blocks[1].Paragraph?.CanApplyStyle);
        var note = Assert.Single(view.Layout.Styles, style => style.Id == "Note");
        Assert.Equal("Project note", note.Name);
        Assert.True(note.CanApply);
        Assert.True(note.Editable);
        Assert.DoesNotContain(view.Layout.Styles, style => style.Id == "Emphasis");

        input.Position = 0;
        using var styled = WordEditingPackage.EditStyle(input, new("applyStyle", "Note", [0, 2]));
        var styledView = WordEditingPackage.ReadView(styled);
        Assert.Equal(new[] { "Note", "Note", "Note", "Lead" }, styledView.Layout.Blocks.Select(block => block.Paragraph?.StyleId));
        Assert.Equal("normal", styledView.Paragraphs[0].Style);
        Assert.Equal("right", styledView.Paragraphs[0].Align);
        Assert.True(Assert.Single(styledView.Paragraphs[0].Runs).Underline);
        Assert.Equal(ReadBody(input)[1].ToString(), ReadBody(styled)[1].ToString());
        Assert.Equal(ReadPart(input, "word/styles.xml"), ReadPart(styled, "word/styles.xml"));

        var paragraphs = styledView.Paragraphs;
        paragraphs[0] = paragraphs[0] with { Runs = [paragraphs[0].Runs[0] with { Text = "Edited nearby" }] };
        styled.Position = 0;
        using var edited = WordEditingPackage.Apply(styled, paragraphs);
        var editedView = WordEditingPackage.ReadView(edited);
        Assert.Equal("Edited nearby", Assert.Single(editedView.Paragraphs[0].Runs).Text);
        Assert.Equal("Note", editedView.Layout.Blocks[0].Paragraph?.StyleId);
        Assert.Equal(ReadBody(input)[1].ToString(), ReadBody(edited)[1].ToString());
        Assert.Equal(ReadBody(input)[3].ToString(), ReadBody(edited)[3].ToString());
        AssertValid(edited);
    }

    [Fact]
    public void UpdatesOnlyTheSelectedStyleDefinitionIncludingItsFieldParagraphs()
    {
        using var input = CreatePackage();
        using var edited = WordEditingPackage.EditStyle(input, new("updateStyle", "Note", Properties: new(
            Font: "Georgia", Size: 14.5, Bold: false, Italic: true, Color: "#764212", Align: "center",
            BeforeTwips: 100, AfterTwips: 80, LineRule: "exact", LineTwips: 340, KeepNext: false,
            KeepLines: true, PageBreakBefore: true, Fill: "#aabbcc", LeftBorder: new(2.5, "#bbccdd", 6),
            BottomBorder: new(1, "#123456"), OutlineLevel: 1)));
        var view = WordEditingPackage.ReadView(edited);
        var note = Assert.Single(view.Layout.Styles, style => style.Id == "Note");
        var preview = Assert.IsType<WordParagraphLayout>(note.Paragraph);
        Assert.Equal("center", note.Align);
        Assert.Equal("Georgia", preview.Font);
        Assert.Equal(14.5, preview.Size);
        Assert.Equal("#764212", preview.Color);
        Assert.False(preview.Bold);
        Assert.True(preview.Italic);
        Assert.False(preview.KeepNext);
        Assert.True(preview.KeepLines);
        Assert.True(preview.BreakBefore);
        Assert.Equal(5, preview.Before);
        Assert.Equal(4, preview.After);
        Assert.Equal(17, preview.ExactLineHeight);
        Assert.Equal("#aabbcc", preview.Fill);
        Assert.Equal(new WordParagraphBorder(2.5, "#bbccdd", 6), preview.LeftBorder);
        Assert.Equal(new WordParagraphBorder(1, "#123456", 0), preview.Bottom);
        Assert.NotNull(preview.Top);
        Assert.Equal(1, preview.OutlineLevel);
        Assert.Equal(preview, view.Layout.Blocks[1].Paragraph);
        Assert.Equal(ReadPart(input, "word/document.xml"), ReadPart(edited, "word/document.xml"));
        Assert.Equal(OtherStyles(input), OtherStyles(edited));
        AssertValid(edited);

        edited.Position = 0;
        using var cleared = WordEditingPackage.EditStyle(edited, new("updateStyle", "Note", Properties: new(
            LineRule: "inherit", Fill: "none", LeftBorder: new(0))));
        var inherited = Assert.Single(WordEditingPackage.ReadView(cleared).Layout.Styles, style => style.Id == "Note").Paragraph!;
        Assert.Equal(1.25, inherited.LineHeight);
        Assert.Null(inherited.Fill);
        Assert.Null(inherited.LeftBorder);
        Assert.Equal(preview.Bottom, inherited.Bottom);
        Assert.Equal(preview.Top, inherited.Top);
        Assert.Equal(1, inherited.OutlineLevel);
        AssertValid(cleared);
    }

    [Fact]
    public void ChangesInheritedHeadingLevelAndContentsEligibilityWithoutChangingParagraphMarkup()
    {
        using var input = CreatePackage(directOutline: """<w:outlineLvl w:val="7"/>""");
        var initial = WordEditingPackage.ReadView(input);
        var lead = Assert.Single(initial.Layout.Styles, style => style.Id == "Lead");
        Assert.Equal(2, lead.Paragraph?.OutlineLevel);
        Assert.True(JsonSerializer.SerializeToElement(lead, JsonSerializerOptions.Web).GetProperty("canEditOutlineLevel").GetBoolean());

        var headingEdit = JsonSerializer.Deserialize<WordStyleEdit>(
            """{"kind":"updateStyle","id":"Lead","properties":{"outlineLevel":9}}""", JsonSerializerOptions.Web)!;
        input.Position = 0;
        using var heading = WordEditingPackage.EditStyle(input, headingEdit);
        var headingView = WordEditingPackage.ReadView(heading);
        Assert.Equal(9, Assert.Single(headingView.Layout.Styles, style => style.Id == "Lead").Paragraph?.OutlineLevel);
        Assert.Equal(8, headingView.Layout.Blocks[0].Paragraph?.OutlineLevel);
        Assert.Equal(9, headingView.Layout.Blocks[3].Paragraph?.OutlineLevel);
        var definition = ReadStyle(heading, "Lead");
        Assert.Equal(new[] { "name", "basedOn", "pPr", "rPr" }, definition.Elements().Select(element => element.Name.LocalName));
        Assert.Equal("8", (string?)definition.Element(Word + "pPr")?.Element(Word + "outlineLvl")?.Attribute(Word + "val"));
        Assert.Equal(ReadPart(input, "word/document.xml"), ReadPart(heading, "word/document.xml"));
        Assert.Equal(OtherStyles(input, "Lead"), OtherStyles(heading, "Lead"));
        AssertValid(heading);

        WordReferenceEdit contents = new("setContents", -1, Entries: [new(3, "Another section")]);
        heading.Position = 0;
        using var withContents = WordEditingPackage.EditReference(heading, contents);
        var contentsView = WordEditingPackage.ReadView(withContents);
        Assert.Equal(new WordReferenceLayout("entry", "Another section", 4, 1), contentsView.Layout.Blocks[0].Reference);

        heading.Position = 0;
        using var body = WordEditingPackage.EditStyle(heading, new("updateStyle", "Lead", Properties: new(OutlineLevel: 0)));
        var bodyView = WordEditingPackage.ReadView(body);
        Assert.Null(Assert.Single(bodyView.Layout.Styles, style => style.Id == "Lead").Paragraph!.OutlineLevel);
        Assert.Equal(8, bodyView.Layout.Blocks[0].Paragraph?.OutlineLevel);
        Assert.Null(bodyView.Layout.Blocks[3].Paragraph!.OutlineLevel);
        Assert.Equal("9", (string?)ReadStyle(body, "Lead").Element(Word + "pPr")?.Element(Word + "outlineLvl")?.Attribute(Word + "val"));
        Assert.Equal(ReadPart(input, "word/document.xml"), ReadPart(body, "word/document.xml"));
        Assert.Equal(OtherStyles(input, "Lead"), OtherStyles(body, "Lead"));
        AssertValid(body);

        body.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditReference(body, contents));

        var formatting = JsonSerializer.Deserialize<WordStyleEdit>(
            """{"kind":"updateStyle","id":"Lead","properties":{"keepLines":true,"outlineLevel":null}}""", JsonSerializerOptions.Web)!;
        body.Position = 0;
        using var formatted = WordEditingPackage.EditStyle(body, formatting);
        var paragraphProperties = ReadStyle(formatted, "Lead").Element(Word + "pPr")!;
        Assert.Equal(new[] { "keepLines", "outlineLvl" }, paragraphProperties.Elements().Select(element => element.Name.LocalName));
        Assert.Equal("9", (string?)paragraphProperties.Element(Word + "outlineLvl")?.Attribute(Word + "val"));
        AssertValid(formatted);
    }

    [Fact]
    public void RejectsOutlineEditsForProtectedOrUnsupportedStylesAndInvalidLevels()
    {
        using var input = CreatePackage("""
            <w:style w:type="paragraph" w:styleId="DefaultBody" w:default="true"/>
            <w:style w:type="paragraph" w:styleId="NamedHeading"><w:name w:val="heading 7"/></w:style>
            <w:style w:type="paragraph" w:styleId="OpaqueOutline"><w:pPr><w:outlineLvl w:val="2" w:extra="1"/></w:pPr></w:style>
            <w:style w:type="paragraph" w:styleId="InvalidOutline"><w:pPr><w:outlineLvl w:val="10"/></w:pPr></w:style>
            """, normalIsDefault: false);
        var before = input.ToArray();
        var styles = WordEditingPackage.ReadView(input).Layout.Styles.ToDictionary(style => style.Id);
        Assert.True(styles["Lead"].CanEditOutlineLevel);
        Assert.True(styles["Note"].CanEditOutlineLevel);
        Assert.True(styles["Heading2"].Editable);
        foreach (var id in new[] { "Normal", "DefaultBody", "Heading2", "NamedHeading", "Locked", "OpaqueOutline", "InvalidOutline" })
        {
            Assert.False(styles[id].CanEditOutlineLevel);
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input,
                new("updateStyle", id, Properties: new(OutlineLevel: 1))));
        }
        foreach (var level in new[] { -1, 10 })
        {
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input,
                new("updateStyle", "Lead", Properties: new(OutlineLevel: level))));
        }
        Assert.Equal(before, input.ToArray());
    }

    [Fact]
    public void RejectsUnsupportedStylesTargetsAndProperties()
    {
        using var input = CreatePackage("""
            <w:style w:type="paragraph" w:styleId="Cycle"><w:basedOn w:val="Cycle"/></w:style>
            """);
        var before = input.ToArray();
        foreach (var edit in new WordStyleEdit[]
        {
            new("applyStyle", "Note", [0, 1]),
            new("applyStyle", "Note", [0, 0]),
            new("applyStyle", "Note", [-1]),
            new("applyStyle", "Note", []),
            new("applyStyle", "Note", [0], new(Font: "Arial")),
            new("applyStyle", "Emphasis", [0]),
            new("applyStyle", "Locked", [0]),
            new("applyStyle", "Cycle", [0]),
            new("applyStyle", "note", [0]),
            new("updateStyle", "Note", [0], new(Font: "Arial")),
            new("updateStyle", "Note", Properties: new()),
            new("updateStyle", "Note", Properties: new(Fill: "red")),
            new("updateStyle", "Note", Properties: new(BottomBorder: new(15, "#123456"))),
            new("updateStyle", "Note", Properties: new(LineSpacing: 1.5, LineRule: "exact", LineTwips: 120)),
            new("updateStyle", "Note", Properties: new(AfterTwips: -1)),
            new("updateStyle", "Automatic", Properties: new(AfterTwips: 60)),
            new("renameStyle", "Note")
        })
        {
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input, edit));
            Assert.Equal(before, input.ToArray());
        }

        input.Position = 0;
        using var unchanged = WordEditingPackage.EditStyle(input, new("applyStyle", "Lead", [0]));
        Assert.Equal(before, unchanged.ToArray());
    }

    [Theory]
    [InlineData("""{"kind":"updateStyle","id":"Note","properties":{"name":"Renamed"}}""")]
    [InlineData("""{"kind":"updateStyle","id":"Note","properties":{"size":"14"}}""")]
    [InlineData("""{"kind":"updateStyle","id":"Note","properties":{"outlineLevel":"2"}}""")]
    [InlineData("""{"kind":"updateStyle","id":"Note","properties":{"outlineLevel":2.5}}""")]
    [InlineData("""{"kind":"updateStyle","id":"Note","properties":{"leftBorder":{"color":"#000000"}}}""")]
    [InlineData("""{"kind":"applyStyle","id":"Note","source":[0]}""")]
    [InlineData("""{"kind":"applyStyle","id":"Note","sources":["0"]}""")]
    public void RequiresStrictJson(string json) =>
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<WordStyleEdit>(json, new JsonSerializerOptions(JsonSerializerDefaults.Web)));

    private static MemoryStream CreatePackage(string extraStyles = "", string directOutline = "", bool normalIsDefault = true)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            Feed(main, $"""
                <w:document xmlns:w="{Word}"><w:body>
                  <w:p><w:pPr><w:pStyle w:val="Lead"/><w:jc w:val="right"/>{directOutline}</w:pPr>
                    <w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>Opening</w:t></w:r>
                  </w:p>
                  <w:p><w:pPr><w:pStyle w:val="Note"/></w:pPr>
                    <w:r><w:t>Figure </w:t></w:r>
                    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
                    <w:r><w:instrText xml:space="preserve"> SEQ Figure </w:instrText></w:r>
                    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
                    <w:r><w:t>1</w:t></w:r>
                    <w:r><w:fldChar w:fldCharType="end"/></w:r>
                  </w:p>
                  <w:p><w:r><w:t>Closing</w:t></w:r></w:p>
                  <w:p><w:pPr><w:pStyle w:val="Lead"/></w:pPr><w:r><w:t>Another section</w:t></w:r></w:p>
                </w:body></w:document>
                """);
            Feed(main.AddNewPart<StyleDefinitionsPart>(), $"""
                <w:styles xmlns:w="{Word}">
                  <w:style w:type="paragraph" w:styleId="Normal" w:default="{(normalIsDefault ? "1" : "0")}">
                    <w:name w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:line="300" w:lineRule="auto"/></w:pPr>
                    <w:rPr><w:b/></w:rPr>
                  </w:style>
                  <w:style w:type="paragraph" w:styleId="Heading2">
                    <w:name w:val="heading 2"/><w:basedOn w:val="Normal"/>
                  </w:style>
                  <w:style w:type="paragraph" w:styleId="Lead" w:customStyle="1">
                    <w:name w:val="Section introduction"/><w:basedOn w:val="Heading2"/>
                    <w:rPr><w:lang w:val="en-GB"/></w:rPr>
                  </w:style>
                  <w:style w:type="paragraph" w:styleId="Note" w:customStyle="1">
                    <w:name w:val="Project note"/><w:basedOn w:val="Normal"/>
                    <w:pPr><w:pBdr><w:top w:val="single" w:sz="8" w:color="224466"/></w:pBdr>
                      <w:shd w:val="clear" w:fill="DFEFE9"/><w:ind w:left="240"/></w:pPr>
                    <w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="MS Gothic"/><w:lang w:val="en-GB"/></w:rPr>
                  </w:style>
                  <w:style w:type="character" w:styleId="Emphasis"><w:rPr><w:i/></w:rPr></w:style>
                  <w:style w:type="paragraph" w:styleId="Locked"><w:locked/></w:style>
                  <w:style w:type="paragraph" w:styleId="Automatic">
                    <w:pPr><w:spacing w:afterAutospacing="1"/></w:pPr>
                  </w:style>
                  {extraStyles}
                </w:styles>
                """);
        }
        stream.Position = 0;
        return stream;
    }

    private static MemoryStream CreateSimplePackage(string? styles = null, string? settings = null, string? header = null)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            Feed(main, $"""
                <w:document xmlns:w="{Word}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <w:body>
                    <w:p><w:r><w:t>Opening</w:t></w:r></w:p>
                    <w:p><w:r><w:t>Section</w:t></w:r></w:p>
                    <w:p><w:r><w:t>Body</w:t></w:r></w:p>
                    {(header is null ? "" : """<w:sectPr><w:headerReference w:type="default" r:id="header"/></w:sectPr>""")}
                  </w:body>
                </w:document>
                """);
            if (styles is not null)
                Feed(main.AddNewPart<StyleDefinitionsPart>(), $"""<w:styles xmlns:w="{Word}">{styles}</w:styles>""");
            if (settings is not null)
                Feed(main.AddNewPart<DocumentSettingsPart>(), $"""<w:settings xmlns:w="{Word}">{settings}</w:settings>""");
            if (header is not null)
                Feed(main.AddNewPart<HeaderPart>("header"), $"""<w:hdr xmlns:w="{Word}">{header}</w:hdr>""");
        }
        stream.Position = 0;
        return stream;
    }

    private static void Feed(OpenXmlPart part, string xml)
    {
        using var content = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        part.FeedData(content);
    }

    private static byte[] ReadPart(MemoryStream package, string path)
    {
        using var copy = new MemoryStream(package.ToArray());
        using var archive = new ZipArchive(copy);
        using var part = archive.GetEntry(path)!.Open();
        using var output = new MemoryStream();
        part.CopyTo(output);
        return output.ToArray();
    }

    private static XElement[] ReadBody(MemoryStream package) =>
        ReadXml(package, "word/document.xml").Element(Word + "body")!.Elements().ToArray();

    private static XElement ReadStyle(MemoryStream package, string id) =>
        Assert.Single(ReadXml(package, "word/styles.xml").Elements(Word + "style"), style => (string?)style.Attribute(Word + "styleId") == id);

    private static string[] StyleIds(MemoryStream package) =>
        ReadXml(package, "word/styles.xml").Elements(Word + "style").Select(style => style.Attribute(Word + "styleId")!.Value).ToArray();

    private static string[] OtherStyles(MemoryStream package, string id = "Note") =>
        ReadXml(package, "word/styles.xml").Elements(Word + "style")
            .Where(style => (string?)style.Attribute(Word + "styleId") != id).Select(style => style.ToString()).ToArray();

    private static XElement ReadXml(MemoryStream package, string path)
    {
        using var content = new MemoryStream(ReadPart(package, path));
        return XDocument.Load(content).Root!;
    }

    private static void AssertValid(MemoryStream package)
    {
        package.Position = 0;
        using var document = WordprocessingDocument.Open(package, isEditable: false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document).Select(error => error.Description));
    }
}
