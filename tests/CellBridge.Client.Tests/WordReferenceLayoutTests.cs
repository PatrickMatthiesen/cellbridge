using System.Text;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Tests;

public sealed class WordReferenceLayoutTests
{
    private const string Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string Link = """<w:p><w:hyperlink w:anchor="summary"><w:r><w:t>Jump</w:t></w:r></w:hyperlink></w:p>""";
    private const string Target = """
        <w:p><w:bookmarkStart w:id="1" w:name="summary"/><w:r><w:t>Summary</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>
        """;
    private const string LabelRun = """
        <w:r><w:rPr><w:rStyle w:val="LinkedText"/></w:rPr><w:t>Summary section</w:t></w:r>
        """;
    private const string LabelStyle = """
        <w:style w:type="character" w:styleId="LinkedText">
            <w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:color w:val="12665E"/></w:rPr>
        </w:style>
        """;
    private const string Reference = """<w:footnoteReference w:id="42"/>""";
    private const string Note = """
        <w:footnote w:id="42"><w:p>
            <w:r><w:footnoteRef/></w:r><w:r><w:t> The note. </w:t></w:r>
            <w:r><w:rPr><w:vanish/></w:rPr><w:t>Secret</w:t></w:r>
        </w:p></w:footnote>
        """;

    [Fact]
    public void ReadsReferencesWithoutChangingTheBodyProjectionOrSave()
    {
        var paragraph = $"""<w:p><w:r><w:t>Before</w:t>{Reference}<w:t> after</w:t></w:r></w:p>""";
        const string editable = "<w:p><w:r><w:t>Editable</w:t></w:r></w:p>";
        using var input = Package(Link + Target + paragraph + editable, Note);

        var view = WordEditingPackage.ReadView(input);
        Assert.Equal(1, view.Layout.Blocks[0].BookmarkLink);
        Assert.Equal(1, view.Layout.Blocks[1].Bookmark);
        Assert.Equal(new WordFootnoteLayout(6, 1, "The note."), Assert.Single(view.Layout.Blocks[2].Footnotes!));
        Assert.Equal(new[] { "Jump", "Summary", "Before after", "Editable" },
            view.Paragraphs.Select(p => Assert.Single(p.Runs).Text));
        Assert.True(view.Paragraphs[0].ReadOnly);
        Assert.False(view.Paragraphs[1].ReadOnly);
        Assert.True(view.Paragraphs[2].ReadOnly);

        input.Position = 0;
        using var unchanged = WordEditingPackage.Apply(input, view.Paragraphs);
        Assert.Equal(input.ToArray(), unchanged.ToArray());
    }

    [Fact]
    public void BookmarkedHeadingsKeepTheirOutlineLevelAndEditNormally()
    {
        const string style = """<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>""";
        var target = Target.Replace("<w:p>", """<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>""",
            StringComparison.Ordinal);
        using var input = Package(Link + target, styles: style);
        var view = WordEditingPackage.ReadView(input);
        Assert.Equal("heading1", view.Paragraphs[1].Style);
        Assert.False(view.Paragraphs[1].ReadOnly);
        Assert.Equal(1, view.Layout.Blocks[1].Paragraph?.OutlineLevel);
        Assert.Equal(new WordReferenceLayout("heading", "Summary"), view.Layout.Blocks[1].Reference);
        Assert.Equal(1, view.Layout.Blocks[0].BookmarkLink);
        input.Position = 0;
        using var unchanged = WordEditingPackage.Apply(input, view.Paragraphs);
        Assert.Equal(input.ToArray(), unchanged.ToArray());

        var paragraph = view.Paragraphs[1];
        view.Paragraphs[1] = paragraph with { Style = "normal", Runs = [new("Updated", SourceRun: 0)] };
        input.Position = 0;
        using var updated = WordEditingPackage.Apply(input, view.Paragraphs);
        var reopened = WordEditingPackage.ReadView(updated);
        Assert.Equal("normal", reopened.Paragraphs[1].Style);
        Assert.Equal("Updated", Assert.Single(reopened.Paragraphs[1].Runs).Text);
        Assert.False(reopened.Paragraphs[1].ReadOnly);
        Assert.Equal(1, reopened.Layout.Blocks[0].BookmarkLink);
        Assert.Equal(1, reopened.Layout.Blocks[1].Bookmark);
        Assert.Null(reopened.Layout.Blocks[1].Reference);
    }

    [Fact]
    public void SplitsAndMovesTheSourceWithoutDroppingOrCopyingItsBookmark()
    {
        const string style = """<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>""";
        var target = Target.Replace("<w:p>", """<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>""",
            StringComparison.Ordinal);
        const string normal = "<w:p><w:r><w:t>Body</w:t></w:r></w:p>";
        using var input = Package(ContentsRow().Replace("Summary section", "Summary", StringComparison.Ordinal) + target + normal,
            styles: style + LabelStyle);
        var original = WordEditingPackage.ReadView(input).Paragraphs;

        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.Apply(input, [original[0], original[2]]));

        input.Position = 0;
        var continuation = new WordParagraphProjection(null, "heading1", "left", [new("mary")], SplitFrom: 1);
        using var edited = WordEditingPackage.Apply(input,
            [original[0], original[2], original[1] with { Runs = [new("Sum", SourceRun: 0)] }, continuation]);
        var view = WordEditingPackage.ReadView(edited);
        Assert.Equal(2, view.Layout.Blocks[0].BookmarkLink);
        Assert.Equal(new WordReferenceLayout("entry", "Sum", 2, 17), view.Layout.Blocks[0].Reference);
        Assert.Equal(2, view.Layout.Blocks[2].Bookmark);
        Assert.Null(view.Layout.Blocks[3].Bookmark);
        Assert.Equal("mary", Assert.Single(view.Paragraphs[3].Runs).Text);
    }

    [Theory]
    [InlineData("<w:r><w:t>Prefix</w:t></w:r>", "", "")]
    [InlineData("", "<w:r><w:t>Suffix</w:t></w:r>", "")]
    [InlineData("", "", "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"another\"/><w:bookmarkEnd w:id=\"1\"/></w:p>")]
    [InlineData("", "", "<w:p><w:bookmarkStart w:id=\"2\" w:name=\"Summary\"/><w:bookmarkEnd w:id=\"2\"/></w:p>")]
    [InlineData("<w:bookmarkStart w:id=\"2\" w:name=\"crossing\"/>", "", "<w:p><w:bookmarkEnd w:id=\"2\"/></w:p>")]
    public void KeepsPartialCrossingAndAmbiguousBookmarksReadOnly(string before, string after, string other)
    {
        const string style = """<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>""";
        var target = Target.Replace("<w:p>", $"""<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>{before}""",
            StringComparison.Ordinal).Replace("</w:p>", after + "</w:p>", StringComparison.Ordinal);
        using var input = Package(Link + target + other, styles: style);

        var view = WordEditingPackage.ReadView(input);
        Assert.True(view.Paragraphs[1].ReadOnly);
        Assert.Null(view.Layout.Blocks[0].BookmarkLink);
        Assert.Null(view.Layout.Blocks[1].Reference);
    }

    [Fact]
    public void SkipsExternalLinksAndAmbiguousOrHiddenTargets()
    {
        using var external = Package(Link.Replace("<w:hyperlink ", """<w:hyperlink r:id="remote" """,
            StringComparison.Ordinal) + Target, Note);
        Assert.Null(WordEditingPackage.ReadView(external).Layout.Blocks[0].BookmarkLink);

        using var duplicate = Package(Link + ContentsRow() + Target + Target.Replace("w:id=\"1\"", "w:id=\"2\"",
            StringComparison.Ordinal), Note, LabelStyle);
        Assert.All(WordEditingPackage.ReadView(duplicate).Layout.Blocks, block =>
        {
            Assert.Null(block.Bookmark);
            Assert.Null(block.BookmarkLink);
        });

        using var hidden = Package(Link + Target.Replace("<w:r>", "<w:r><w:rPr><w:webHidden/></w:rPr>",
            StringComparison.Ordinal), Note);
        Assert.Null(WordEditingPackage.ReadView(hidden).Layout.Blocks[0].BookmarkLink);
    }

    [Theory]
    [InlineData(" PAGEREF summary ")]
    [InlineData(@" PAGEREF summary \h ")]
    public void ReadsAContentsLabelAndMatchingCachedPageWithoutMakingTheRowEditable(string instruction)
    {
        using var input = Package(ContentsRow(instruction) + Target + $"<w:p>{LabelRun}</w:p>", styles: LabelStyle);

        var view = WordEditingPackage.ReadView(input);
        Assert.Equal("Summary section\t17", Assert.Single(view.Paragraphs[0].Runs).Text);
        Assert.Equal("Summary section", Assert.Single(view.Paragraphs[2].Runs).Text);
        Assert.Equal(1, view.Layout.Blocks[0].BookmarkLink);
        Assert.Equal(1, view.Layout.Blocks[1].Bookmark);
        Assert.True(view.Paragraphs[0].ReadOnly);
        Assert.False(view.Paragraphs[1].ReadOnly);
        Assert.True(view.Paragraphs[2].ReadOnly);

        input.Position = 0;
        using var unchanged = WordEditingPackage.Apply(input, view.Paragraphs);
        Assert.Equal(input.ToArray(), unchanged.ToArray());

        var row = view.Paragraphs[0];
        view.Paragraphs[0] = row with { Runs = [Assert.Single(row.Runs) with { Text = "Rewritten" }] };
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.Apply(input, view.Paragraphs));
    }

    [Theory]
    [InlineData("MissingStyle", "", "\t17")]
    [InlineData("DefaultParagraphFont", """<w:style w:type="character" w:styleId="DefaultParagraphFont"><w:rPr><w:vanish/></w:rPr></w:style>""", "\t17")]
    [InlineData("DefaultParagraphFont", """<w:style w:type="paragraph" w:styleId="DefaultParagraphFont"/>""", "\t17")]
    [InlineData("DefaultParagraphFont", """<w:style w:type="character" w:styleId="DefaultParagraphFont"><w:basedOn w:val="LinkedText"/></w:style>""", "\t17")]
    [InlineData("DefaultParagraphFont", """<w:style w:type="character" w:default="1" w:styleId="DocumentFont"><w:rPr><w:webHidden/></w:rPr></w:style>""", "Word content")]
    [InlineData("DefaultParagraphFont", """<w:docDefaults><w:rPrDefault><w:rPr><w:vanish/></w:rPr></w:rPrDefault></w:docDefaults>""", "Word content")]
    public void PreservesVisibilityGuardsWhenResolvingTheCharacterStyle(string parent, string styles, string display)
    {
        using var input = Package(ContentsRow() + Target,
            styles: styles + LabelStyle.Replace("DefaultParagraphFont", parent, StringComparison.Ordinal));

        var view = WordEditingPackage.ReadView(input);
        Assert.Equal(display, Assert.Single(view.Paragraphs[0].Runs).Text);
        Assert.Null(view.Layout.Blocks[0].BookmarkLink);
    }

    [Theory]
    [InlineData("LinkedText", "DefaultParagraphFont", "\t17")]
    [InlineData("<w:rStyle", "<w:vanish/><w:rStyle", "\t17")]
    [InlineData(LabelRun, "<w:del w:id=\"2\">" + LabelRun + "</w:del>", "\t17")]
    [InlineData("PAGEREF summary", "PAGEREF different", "Summary section\t17")]
    [InlineData("PAGEREF summary", "PAGE summary", "Summary section\t17")]
    [InlineData(@"\h", @"\h \p", "Summary section\t17")]
    [InlineData(">17<", ">xvii<", "Summary section\txvii")]
    [InlineData("<w:tab/>", "<w:tab/><w:t>Extra</w:t>", "Summary section\tExtra17")]
    [InlineData("<w:hyperlink ", """<w:hyperlink r:id="remote" """, "Summary section\t17")]
    public void DisplaysCachedContentsWithoutLinkingUnsupportedRows(string original, string replacement, string display)
    {
        using var input = Package(ContentsRow().Replace(original, replacement, StringComparison.Ordinal) + Target,
            styles: LabelStyle);

        var view = WordEditingPackage.ReadView(input);
        Assert.Equal(display, Assert.Single(view.Paragraphs[0].Runs).Text);
        Assert.True(view.Paragraphs[0].ReadOnly);
        Assert.Null(view.Layout.Blocks[0].BookmarkLink);
    }

    [Fact]
    public void SkipsHiddenOrDeletedReferencesAndHiddenOrAmbiguousNotes()
    {
        var body = $"""
            <w:p><w:r><w:t>A</w:t></w:r><w:r><w:rPr><w:vanish/></w:rPr>{Reference}</w:r></w:p>
            <w:p><w:r><w:t>B</w:t></w:r><w:del w:id="1"><w:r>{Reference}</w:r></w:del></w:p>
            """;
        using var hiddenReference = Package(body, Note);
        Assert.All(WordEditingPackage.ReadView(hiddenReference).Layout.Blocks, block => Assert.Null(block.Footnotes));

        var visible = $"""<w:p><w:r><w:t>A</w:t>{Reference}</w:r></w:p>""";
        using var hiddenNote = Package(visible, Note.Replace("<w:p>", "<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr>",
            StringComparison.Ordinal));
        Assert.Null(Assert.Single(WordEditingPackage.ReadView(hiddenNote).Layout.Blocks).Footnotes);
        using var duplicateNote = Package(visible, Note + Note);
        Assert.Null(Assert.Single(WordEditingPackage.ReadView(duplicateNote).Layout.Blocks).Footnotes);
    }

    [Fact]
    public void BoundsRepeatedReferencesAndIgnoresMalformedOptionalXml()
    {
        var paragraph = $"""<w:p><w:r><w:t>A</w:t>{Reference}</w:r></w:p>""";
        using var repeated = Package(string.Concat(Enumerable.Repeat(paragraph, 80)), Note);
        var blocks = WordEditingPackage.ReadView(repeated).Layout.Blocks;
        Assert.Equal(64, blocks.Count(block => block.Footnotes is not null));
        Assert.All(blocks[..64], block => Assert.Equal(1, Assert.Single(block.Footnotes!).Number));
        using var malformed = Package(paragraph, "<w:footnote");
        Assert.Null(Assert.Single(WordEditingPackage.ReadView(malformed).Layout.Blocks).Footnotes);
    }

    private static string ContentsRow(string instruction = @" PAGEREF summary \h ") => $"""
        <w:p>
            <w:hyperlink w:anchor="summary" w:history="1">{LabelRun}</w:hyperlink>
            <w:r><w:tab/></w:r>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText xml:space="preserve">{instruction}</w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:t xml:space="preserve">17</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:p>
        """;

    private static MemoryStream Package(string body, string? notes = null, string? styles = null)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            Feed(main, $"""
                <w:document xmlns:w="{Word}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                    <w:body>{body}</w:body>
                </w:document>
                """);
            if (notes is not null)
                Feed(main.AddNewPart<FootnotesPart>(), $"""<w:footnotes xmlns:w="{Word}">{notes}</w:footnotes>""");
            if (styles is not null)
                Feed(main.AddNewPart<StyleDefinitionsPart>(), $"""<w:styles xmlns:w="{Word}">{styles}</w:styles>""");
            main.AddHyperlinkRelationship(new Uri("https://example.invalid"), true, "remote");
        }
        stream.Position = 0;
        return stream;
    }

    private static void Feed(OpenXmlPart part, string xml)
    {
        using var data = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        part.FeedData(data);
    }
}
