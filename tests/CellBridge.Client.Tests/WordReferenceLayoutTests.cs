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
        Assert.All(view.Paragraphs[..3], p => Assert.True(p.ReadOnly));

        input.Position = 0;
        using var unchanged = WordEditingPackage.Apply(input, view.Paragraphs);
        Assert.Equal(input.ToArray(), unchanged.ToArray());
    }

    [Fact]
    public void SkipsExternalLinksAndAmbiguousOrHiddenTargets()
    {
        using var external = Package(Link.Replace("<w:hyperlink ", """<w:hyperlink r:id="remote" """,
            StringComparison.Ordinal) + Target, Note);
        Assert.Null(WordEditingPackage.ReadView(external).Layout.Blocks[0].BookmarkLink);

        using var duplicate = Package(Link + Target + Target.Replace("w:id=\"1\"", "w:id=\"2\"",
            StringComparison.Ordinal), Note);
        Assert.All(WordEditingPackage.ReadView(duplicate).Layout.Blocks, block =>
        {
            Assert.Null(block.Bookmark);
            Assert.Null(block.BookmarkLink);
        });

        using var hidden = Package(Link + Target.Replace("<w:r>", "<w:r><w:rPr><w:webHidden/></w:rPr>",
            StringComparison.Ordinal), Note);
        Assert.Null(WordEditingPackage.ReadView(hidden).Layout.Blocks[0].BookmarkLink);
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

    private static MemoryStream Package(string body, string notes)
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
            Feed(main.AddNewPart<FootnotesPart>(), $"""<w:footnotes xmlns:w="{Word}">{notes}</w:footnotes>""");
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
