using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Tests;

public sealed class WordNoteAnchorTests
{
    private static readonly XNamespace Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly JsonSerializerOptions JsonOptions = new(JsonSerializerDefaults.Web);
    private const string OtherParagraph = """
        <w:p><w:r><w:rPr><w:lang w:val="da-DK"/></w:rPr><w:t>Other paragraph</w:t></w:r></w:p>
        """;
    private const string ProtectedParagraph = """<w:p><w:r><w:br w:type="page"/></w:r></w:p>""";

    [Fact]
    public void EditsTextAndMovesMarkersWithoutChangingTheirNativeRuns()
    {
        using var input = Package(AnchoredParagraph() + OtherParagraph);
        var view = WordEditingPackage.ReadView(input);
        var paragraph = view.Paragraphs[0];
        Assert.False(paragraph.ReadOnly);
        Assert.Equal(new[] { "abc", "de", "f" }, paragraph.Runs.Select(run => run.Text));
        Assert.Equal(new int?[] { 0, 1, 2 }, paragraph.Runs.Select(run => run.SourceRun));
        Assert.Equal(new WordNoteAnchorProjection[] { new("footnote", 42, 3), new("endnote", 42, 5) }, paragraph.NoteAnchors);
        Assert.Equal(paragraph.NoteAnchors, view.Layout.Blocks[0].Footnotes!.Select(note => new WordNoteAnchorProjection(note.Kind, note.Id!.Value, note.Offset)));
        Assert.True(view.Layout.Blocks[0].CanInsertNote);

        input.Position = 0;
        using (var unchanged = WordEditingPackage.Apply(input, RoundTrip(view.Paragraphs)))
            Assert.Equal(input.ToArray(), unchanged.ToArray());

        view.Paragraphs[0] = paragraph with
        {
            Runs = [paragraph.Runs[0] with { Text = "A😀bc", Italic = true }, paragraph.Runs[1], paragraph.Runs[2]],
            NoteAnchors = [paragraph.NoteAnchors![0], paragraph.NoteAnchors[1] with { Offset = 3 }]
        };
        input.Position = 0;
        var (saved, read) = WordEditingPackage.PrepareParagraphSave(input, RoundTrip(view.Paragraphs));
        using (saved)
        {
            var candidate = read!(null);
            saved.Position = 0;
            Assert.Equal(JsonSerializer.Serialize(candidate, JsonOptions),
                JsonSerializer.Serialize(WordEditingPackage.ReadView(saved), JsonOptions));
            Assert.Equal(view.Paragraphs[0].NoteAnchors, candidate.Paragraphs[0].NoteAnchors);
            Assert.Equal("A😀bcdef", string.Concat(candidate.Paragraphs[0].Runs.Select(run => run.Text)));
            Assert.Equal(new[] { "footnote", "endnote" }, candidate.Layout.Blocks[0].Footnotes!.Select(note => note.Kind));
            Assert.All(candidate.Layout.Blocks[0].Footnotes!, note => Assert.Equal(3, note.Offset));
            var before = ReadPart(input, "word/document.xml");
            var after = ReadPart(saved, "word/document.xml");
            Assert.Equal(MarkerRuns(before), MarkerRuns(after));
            Assert.True(XNode.DeepEquals(before.Descendants(Word + "p").Last(), after.Descendants(Word + "p").Last()));
            Assert.True(XNode.DeepEquals(ReadPart(input, "word/footnotes.xml"), ReadPart(saved, "word/footnotes.xml")));
            Assert.True(XNode.DeepEquals(ReadPart(input, "word/endnotes.xml"), ReadPart(saved, "word/endnotes.xml")));
        }
    }

    [Fact]
    public void RetainsNativeMarkersAcrossParagraphSplitAndJoin()
    {
        using var input = Package(AnchoredParagraph() + OtherParagraph);
        var original = WordEditingPackage.Read(input);
        var paragraph = original[0];
        var split = new WordParagraphProjection(null, "normal", "left", [new("def")], SplitFrom: 0,
            NoteAnchors: [paragraph.NoteAnchors![0] with { Offset = 0 }, paragraph.NoteAnchors[1] with { Offset = 2 }]);
        input.Position = 0;
        using var savedSplit = WordEditingPackage.Apply(input, RoundTrip(
            [paragraph with { Runs = [paragraph.Runs[0]], NoteAnchors = null }, split, original[1]]));
        var afterSplit = WordEditingPackage.ReadView(savedSplit);
        Assert.Null(afterSplit.Paragraphs[0].NoteAnchors);
        Assert.Equal(split.NoteAnchors, afterSplit.Paragraphs[1].NoteAnchors);
        Assert.Equal("Note 42", afterSplit.Layout.Blocks[1].Footnotes![0].Text);

        var join = afterSplit.Paragraphs[0] with { Runs = [new("abcdef")], NoteAnchors = paragraph.NoteAnchors };
        savedSplit.Position = 0;
        using var savedJoin = WordEditingPackage.Apply(savedSplit, RoundTrip([join, afterSplit.Paragraphs[2]]));
        var afterJoin = WordEditingPackage.ReadView(savedJoin);
        Assert.Equal(paragraph.NoteAnchors, afterJoin.Paragraphs[0].NoteAnchors);
        Assert.Equal("abcdef", string.Concat(afterJoin.Paragraphs[0].Runs.Select(run => run.Text)));
        Assert.Equal(MarkerRuns(ReadPart(input, "word/document.xml")), MarkerRuns(ReadPart(savedJoin, "word/document.xml")));
    }

    [Fact]
    public void RejectsMarkerChangesAndIncompatibleDestinations()
    {
        const string bookmark = """
            <w:p><w:bookmarkStart w:id="1" w:name="bookmark"/><w:r><w:t>Bookmarked</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>
            """;
        using var input = Package(AnchoredParagraph() + bookmark + ProtectedParagraph + OtherParagraph);
        var paragraphs = WordEditingPackage.Read(input);
        var paragraph = paragraphs[0];
        var anchors = paragraph.NoteAnchors!;
        Assert.False(paragraphs[1].ReadOnly);
        Assert.True(paragraphs[2].ReadOnly);

        Reject(paragraph with { NoteAnchors = null });
        Reject(paragraph with { NoteAnchors = [anchors[0], anchors[0], anchors[1]] });
        Reject(paragraph with { NoteAnchors = [anchors[0] with { Id = 99 }, anchors[1]] });
        Reject(paragraph with { NoteAnchors = [anchors[1] with { Offset = 3 }, anchors[0] with { Offset = 5 }] });
        Reject(paragraph with { NoteAnchors = [anchors[0] with { Offset = -1 }, anchors[1]] });
        Reject(paragraph with { NoteAnchors = [anchors[0], anchors[1] with { Offset = 7 }] });
        Reject(paragraph with { Runs = [new("A😀bcdef")], NoteAnchors = [anchors[0] with { Offset = 2 }, anchors[1]] });
        Reject(paragraph with { Runs = [new("abcdef", Link: "https://example.test/")] });
        for (var destination = 1; destination < paragraphs.Length; destination++)
        {
            var updated = paragraphs.ToArray();
            updated[0] = paragraph with { NoteAnchors = null };
            updated[destination] = updated[destination] with { NoteAnchors = anchors };
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.Apply(input, RoundTrip(updated)));
        }

        void Reject(WordParagraphProjection edit)
        {
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.Apply(input, RoundTrip([edit, .. paragraphs.Skip(1)])));
        }
    }

    [Fact]
    public void KeepsMixedAndAmbiguousMarkersProtected()
    {
        const string mixed = """<w:p><w:r><w:t>Mixed</w:t><w:footnoteReference w:id="43"/></w:r></w:p>""";
        const string repeated = """<w:p><w:r><w:footnoteReference w:id="42"/></w:r></w:p>""";
        using var input = Package(AnchoredParagraph() + mixed + repeated, footnoteCount: 2);
        var view = WordEditingPackage.ReadView(input);
        Assert.All(view.Paragraphs, paragraph =>
        {
            Assert.True(paragraph.ReadOnly);
            Assert.Null(paragraph.NoteAnchors);
        });
        Assert.Equal(2, view.Layout.Blocks[0].Footnotes!.Length);
        Assert.Single(view.Layout.Blocks[1].Footnotes!);
        input.Position = 0;
        using var unchanged = WordEditingPackage.Apply(input, RoundTrip(view.Paragraphs));
        Assert.Equal(input.ToArray(), unchanged.ToArray());
    }

    [Fact]
    public void DoesNotExceedTheEditableParagraphNoteLimit()
    {
        var firstMarkers = string.Concat(Enumerable.Range(42, 8).Select(id =>
            $"""<w:r><w:footnoteReference w:id="{id}"/></w:r>"""));
        const string secondMarker = """<w:r><w:footnoteReference w:id="50"/></w:r>""";
        using var input = Package($"<w:p>{firstMarkers}</w:p><w:p>{secondMarker}</w:p>", footnoteCount: 9);
        var view = WordEditingPackage.ReadView(input);
        Assert.All(view.Paragraphs, paragraph => Assert.False(paragraph.ReadOnly));
        Assert.Equal(8, view.Paragraphs[0].NoteAnchors!.Length);
        Assert.False(view.Layout.Blocks[0].CanInsertNote);
        Assert.True(view.Layout.Blocks[1].CanInsertNote);

        var joined = view.Paragraphs[0] with { NoteAnchors = [.. view.Paragraphs[0].NoteAnchors!, .. view.Paragraphs[1].NoteAnchors!] };
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.Apply(input, [joined]));
    }

    private static string AnchoredParagraph() => """
        <w:p>
          <w:r><w:t>abc</w:t></w:r>
          <w:r w:rsidR="12345678"><w:rPr><w:vertAlign w:val="superscript"/><w:lang w:val="da-DK"/></w:rPr><w:footnoteReference w:id="42"/></w:r>
          <w:r><w:rPr><w:b/></w:rPr><w:t>de</w:t></w:r>
          <w:r><w:rPr><w:color w:val="2468AD"/></w:rPr><w:endnoteReference w:id="42"/></w:r>
          <w:r><w:t>f</w:t></w:r>
        </w:p>
        """;

    private static MemoryStream Package(string body, int footnoteCount = 1)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            Feed(main, $"""<w:document xmlns:w="{Word}"><w:body>{body}</w:body></w:document>""");
            Feed(main.AddNewPart<FootnotesPart>(), NotePart("footnote", footnoteCount));
            Feed(main.AddNewPart<EndnotesPart>(), NotePart("endnote", 1));
        }
        stream.Position = 0;
        return stream;

        static string NotePart(string kind, int count)
        {
            var notes = string.Concat(Enumerable.Range(42, count).Select(id => $"""
                <w:{kind} w:id="{id}"><w:p><w:r><w:{kind}Ref/></w:r><w:r><w:t>Note {id}</w:t></w:r></w:p></w:{kind}>
                """));
            return $"""<w:{kind}s xmlns:w="{Word}">{notes}</w:{kind}s>""";
        }

        static void Feed(OpenXmlPart part, string xml)
        {
            using var data = new MemoryStream(Encoding.UTF8.GetBytes(xml));
            part.FeedData(data);
        }
    }

    private static WordParagraphProjection[] RoundTrip(WordParagraphProjection[] paragraphs) =>
        JsonSerializer.Deserialize<WordParagraphProjection[]>(JsonSerializer.Serialize(paragraphs, JsonOptions), JsonOptions)!;

    private static XDocument ReadPart(MemoryStream package, string path)
    {
        using var copy = new MemoryStream(package.ToArray());
        using var zip = new ZipArchive(copy);
        using var data = zip.GetEntry(path)!.Open();
        return XDocument.Load(data);
    }

    private static string[] MarkerRuns(XDocument body) => body.Descendants(Word + "r")
        .Where(run => run.Element(Word + "footnoteReference") is not null || run.Element(Word + "endnoteReference") is not null)
        .Select(run => run.ToString(SaveOptions.DisableFormatting)).ToArray();
}
