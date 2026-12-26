using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.Client.Tests;

public sealed class WordNoteEditingTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string TextParagraph = "<w:p><w:r><w:t>Body</w:t></w:r></w:p>";

    [Theory]
    [InlineData(0)]
    [InlineData(35)]
    public void DanglingFootnoteStyleIsReservedWithOrWithoutAParsedNoteTree(int wrappers)
    {
        const string paragraph = """<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Note</w:t></w:r></w:p>""";
        var nested = string.Concat(Enumerable.Repeat("<w:customXml>", wrappers)) + paragraph +
            string.Concat(Enumerable.Repeat("</w:customXml>", wrappers));
        using var original = Package(TextParagraph, footnotes: $"""<w:footnote w:id="1">{nested}</w:footnote>""");
        var view = View(original);
        Assert.False(view.Layout.UseBasicStyles);
        Assert.Equal(new[] { "Normal", "Heading2", "Heading3", "Quote" }, view.Layout.Styles.Select(style => style.Id));

        original.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(original, new("applyStyle", "Heading1", [0])));
        original.Position = 0;
        using var saved = WordEditingPackage.EditStyle(original, new("applyStyle", "Heading2", [0]));
        Assert.Equal(Entry(original, "word/footnotes.xml"), Entry(saved, "word/footnotes.xml"));
        Assert.Equal(view.Layout.Styles, View(saved).Layout.Styles);
    }

    [Fact]
    public void PreparedNoteEditReturnsTheSameBytesAndProjectsTheSavedNote()
    {
        using var original = Package(TextParagraph);
        var edit = new WordReferenceEdit("insertFootnote", 0, "A note", Offset: 2);
        using var direct = Edit(original, edit);
        original.Position = 0;
        var (candidate, read) = WordEditingPackage.PrepareReferenceEdit(original, edit);
        using var saved = candidate;
        Assert.Equal(direct.ToArray(), saved.ToArray());

        var structure = new List<string?>();
        var view = Assert.IsType<Func<Action<string?>?, WordEditingView>>(read)(structure.Add);
        Assert.Equal(new WordFootnoteLayout(2, "1", "A note", Id: 1, CanEdit: true),
            Assert.Single(view.Layout.Blocks[0].Footnotes!));
        Assert.Equal("/word/document.xml", structure[0]);
        Assert.Equal(direct.ToArray(), saved.ToArray());
    }

    [Fact]
    public void CreatesNativePartsAndUsesUtf16OffsetsAndSeparateNumbering()
    {
        const string body = """
            <w:p><w:r w:rsidR="00AA00BB"><w:rPr><w:b/><w:color w:val="112233"/></w:rPr><w:t>A😀B</w:t></w:r></w:p>
            <w:p/>
            """;
        using var original = Package(body);
        Assert.All(View(original).Layout.Blocks, block => Assert.True(block.CanInsertNote));

        using var footnote = Edit(original, new("insertFootnote", 0, " First footnote ", Offset: 3));
        using var endnote = Edit(footnote, new("insertEndnote", 0, "First endnote", Offset: 4));
        using var empty = Edit(endnote, new("insertEndnote", 1, "Second endnote", Offset: 0));
        using var earlier = Edit(empty, new("insertFootnote", 0, "Earlier footnote", Offset: 0));
        using var saved = Edit(earlier, new("editEndnote", 1, "Second endnote edited", NoteId: 2));
        var view = View(saved);

        Assert.Collection(view.Layout.Blocks[0].Footnotes!,
            note => Assert.Equal(new(0, "1", "Earlier footnote", "footnote", 2, true), note),
            note => Assert.Equal(new(3, "2", "First footnote", "footnote", 1, true), note),
            note => Assert.Equal(new(4, "i", "First endnote", "endnote", 1, true), note));
        Assert.Equal(new WordFootnoteLayout(0, "ii", "Second endnote edited", "endnote", 2, true),
            Assert.Single(view.Layout.Blocks[1].Footnotes!));
        Assert.Equal("A😀B", string.Concat(view.Paragraphs[0].Runs.Select(run => run.Text)));

        using (var document = WordprocessingDocument.Open(new MemoryStream(saved.ToArray()), isEditable: false))
        {
            var main = document.MainDocumentPart!;
            Assert.IsType<FootnotesPart>(main.FootnotesPart);
            Assert.IsType<EndnotesPart>(main.EndnotesPart);
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
        }
        var actual = Part(saved, "word/document.xml").Descendants(W + "p").First();
        var originalRun = Part(original, "word/document.xml").Descendants(W + "r").Single();
        var textRuns = actual.Elements(W + "r").Where(run => run.Element(W + "t") is not null).ToArray();
        Assert.Equal(new[] { "A😀", "B" }, textRuns.Select(run => run.Element(W + "t")!.Value));
        Assert.All(textRuns, run =>
        {
            Assert.True(XNode.DeepEquals(originalRun.Element(W + "rPr"), run.Element(W + "rPr")));
            Assert.Equal((string?)originalRun.Attribute(W + "rsidR"), (string?)run.Attribute(W + "rsidR"));
        });
        Assert.Equal(new[] { "separator", "continuationSeparator" }, Part(saved, "word/footnotes.xml").Root!
            .Elements().Select(note => (string?)note.Attribute(W + "type")).OfType<string>());
        Assert.Contains(Part(saved, "word/endnotes.xml").Descendants(W + "endnoteRef"), marker => marker.Parent is not null);
    }

    [Fact]
    public void UsesDocumentNoteNumberingStartsBeforeAndAfterEditing()
    {
        const string body = """
            <w:p><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="42"/></w:r><w:r><w:endnoteReference w:id="7"/></w:r></w:p>
            <w:p><w:r><w:t>More</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>
            """;
        const string footnotes = """
            <w:footnote w:id="1"><w:p><w:r><w:footnoteRef/><w:t>Second footnote</w:t></w:r></w:p></w:footnote>
            <w:footnote w:id="42"><w:p><w:r><w:footnoteRef/><w:t>First footnote</w:t></w:r></w:p></w:footnote>
            """;
        const string endnotes = """
            <w:endnote w:id="7"><w:p><w:r><w:endnoteRef/><w:t>First endnote</w:t></w:r></w:p></w:endnote>
            """;
        const string settings = """
            <w:footnotePr><w:numStart w:val="5"/></w:footnotePr>
            <w:endnotePr><w:numFmt w:val="decimal"/><w:numStart w:val="10"/><w:numRestart w:val="continuous"/></w:endnotePr>
            """;
        using var original = Package(body, footnotes, endnotes, settings);
        var firstFootnote = new WordFootnoteLayout(4, "5", "First footnote", Id: 42, CanEdit: true);
        var firstEndnote = new WordFootnoteLayout(4, "10", "First endnote", "endnote", 7, true);
        var secondFootnote = new WordFootnoteLayout(4, "6", "Second footnote", Id: 1, CanEdit: true);
        var before = View(original).Layout.Blocks;
        Assert.Equal(new[] { firstFootnote, firstEndnote }, before[0].Footnotes!);
        Assert.Equal(secondFootnote, Assert.Single(before[1].Footnotes!));

        using var edited = Edit(original, new("editFootnote", 0, "Changed", NoteId: 42));
        var after = View(edited).Layout.Blocks;
        Assert.Equal(new[] { firstFootnote with { Text = "Changed" }, firstEndnote }, after[0].Footnotes!);
        Assert.Equal(secondFootnote, Assert.Single(after[1].Footnotes!));
        Assert.Equal(Entry(original, "word/settings.xml"), Entry(edited, "word/settings.xml"));
        AssertValid(edited);
    }

    [Theory]
    [InlineData(null, "i")]
    [InlineData("<w:endnotePr><w:numStart w:val='5'/></w:endnotePr>", "v")]
    [InlineData("<w:endnotePr><w:numFmt w:val='lowerRoman'/><w:numStart w:val='49'/></w:endnotePr>", "xlix")]
    [InlineData("<w:endnotePr><w:numStart w:val='3999'/></w:endnotePr>", "mmmcmxcix")]
    [InlineData("<w:endnotePr><w:numStart w:val='4000'/></w:endnotePr>", null)]
    [InlineData("<w:endnotePr><w:numFmt w:val='decimal'/></w:endnotePr>", "1")]
    public void DisplaysEndnoteNumbersUsingWordDefaultsUnlessOverridden(string? settings, string? expected)
    {
        const string body = """<w:p><w:r><w:t>Body</w:t><w:endnoteReference w:id="7"/></w:r></w:p>""";
        const string endnotes = """<w:endnote w:id="7"><w:p><w:r><w:endnoteRef/><w:t>Note</w:t></w:r></w:p></w:endnote>""";
        using var original = Package(body, endnotes: endnotes, settings: settings);
        var note = Assert.Single(Assert.Single(View(original).Layout.Blocks).Footnotes!);
        Assert.Equal(expected, note.Number);
    }

    [Theory]
    [InlineData("<w:numFmt w:val='upperRoman'/><w:numStart w:val='5'/>", "")]
    [InlineData("<w:numStart w:val='5'/><w:numRestart w:val='eachPage'/>", "")]
    [InlineData("<w:numStart w:val='5'/><w:numRestart w:val='eachSect'/>", "")]
    [InlineData("<w:numStart w:val='65536'/>", "")]
    [InlineData("<w:numStart w:val='5'/><w:numStart w:val='6'/>", "")]
    [InlineData("<w:numStart w:val='5'/>", "<w:sectPr><w:footnotePr><w:numStart w:val='10'/></w:footnotePr></w:sectPr>")]
    public void LeavesUnsupportedNoteNumberingUnspecified(string numbering, string section)
    {
        const string body = """<w:p><w:r><w:t>Body</w:t><w:footnoteReference w:id="42"/></w:r></w:p>""";
        const string footnotes = """<w:footnote w:id="42"><w:p><w:r><w:footnoteRef/><w:t>Footnote</w:t></w:r></w:p></w:footnote>""";
        using var original = Package(body + section, footnotes, settings: "<w:footnotePr>" + numbering + "</w:footnotePr>");
        Assert.Equal(new WordFootnoteLayout(4, null, "Footnote", Id: 42, CanEdit: true),
            Assert.Single(Assert.Single(View(original).Layout.Blocks).Footnotes!));
    }

    [Fact]
    public void EditsImportedNotesAndDeletesMixedMarkersWithoutLosingBodyContent()
    {
        const string body = """
            <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r w:rsidR="12345678"><w:rPr><w:b/></w:rPr>
              <w:t xml:space="preserve">Before </w:t><w:footnoteReference w:id="42"/><w:t>middle</w:t>
              <w:endnoteReference w:id="42"/><w:t xml:space="preserve"> after</w:t>
            </w:r></w:p>
            """;
        const string footnotes = """
            <w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
            <w:footnote w:id="42"><w:p>
              <w:r><w:footnoteRef/></w:r><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> Imported </w:t></w:r>
            </w:p></w:footnote>
            """;
        const string endnotes = """
            <w:endnote w:id="42"><w:p><w:r><w:endnoteRef/><w:t>Endnote</w:t></w:r></w:p></w:endnote>
            """;
        using var original = Package(body, footnotes, endnotes);
        var originalBody = Part(original, "word/document.xml");
        Assert.All(View(original).Layout.Blocks[0].Footnotes!, note => Assert.True(note.CanEdit));

        using var edited = Edit(original, new("editFootnote", 0, "Changed", NoteId: 42));
        Assert.Equal(Entry(original, "word/document.xml"), Entry(edited, "word/document.xml"));
        Assert.Equal(Entry(original, "word/endnotes.xml"), Entry(edited, "word/endnotes.xml"));
        Assert.Equal(new WordFootnoteLayout(7, "1", "Changed", Id: 42, CanEdit: true), View(edited).Layout.Blocks[0].Footnotes![0]);
        var oldNotes = Part(original, "word/footnotes.xml").Root!.Elements().ToArray();
        var newNotes = Part(edited, "word/footnotes.xml").Root!.Elements().ToArray();
        Assert.True(XNode.DeepEquals(oldNotes[0], newNotes[0]));
        Assert.Equal(" Changed ", newNotes[1].Descendants(W + "t").Single().Value);
        newNotes[1].Descendants(W + "t").Single().Value = " Imported ";
        Assert.True(XNode.DeepEquals(oldNotes[1], newNotes[1]));
        AssertValid(edited);

        using var noFootnote = Edit(edited, new("deleteFootnote", 0, NoteId: 42));
        Assert.Equal(new WordFootnoteLayout(13, "i", "Endnote", "endnote", 42, true),
            Assert.Single(View(noFootnote).Layout.Blocks[0].Footnotes!));
        Assert.True(XNode.DeepEquals(oldNotes[0], Assert.Single(Part(noFootnote, "word/footnotes.xml").Root!.Elements())));
        using var noNotes = Edit(noFootnote, new("deleteEndnote", 0, NoteId: 42));
        var afterDeletion = View(noNotes);
        Assert.Null(afterDeletion.Layout.Blocks[0].Footnotes);
        Assert.False(afterDeletion.Paragraphs[0].ReadOnly);
        originalBody.Descendants(W + "footnoteReference").Remove();
        originalBody.Descendants(W + "endnoteReference").Remove();
        Assert.True(XNode.DeepEquals(originalBody.Root, Part(noNotes, "word/document.xml").Root));
        AssertValid(noNotes);

        var movedText = afterDeletion.Paragraphs[0] with { Runs = [new("Updated body", Bold: true, SourceRun: 0)] };
        noNotes.Position = 0;
        using var typed = WordEditingPackage.Apply(noNotes, [movedText]);
        Assert.Equal("Updated body", Assert.Single(View(typed).Paragraphs[0].Runs).Text);
        Assert.Equal(Entry(noNotes, "word/footnotes.xml"), Entry(typed, "word/footnotes.xml"));
        Assert.Equal(Entry(noNotes, "word/endnotes.xml"), Entry(typed, "word/endnotes.xml"));
    }

    [Fact]
    public void ReadsComplexOrRepeatedNotesWithoutOfferingMutation()
    {
        const string body = """
            <w:p><w:r><w:t>A</w:t><w:footnoteReference w:id="1"/><w:endnoteReference w:id="1"/></w:r></w:p>
            <w:p><w:r><w:t>B</w:t><w:endnoteReference w:id="1"/></w:r></w:p>
            """;
        const string footnotes = """
            <w:footnote w:id="1"><w:p><w:r><w:t>First</w:t></w:r></w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p></w:footnote>
            """;
        const string endnotes = """<w:endnote w:id="1"><w:p><w:r><w:t>Shared</w:t></w:r></w:p></w:endnote>""";
        using var original = Package(body, footnotes, endnotes);
        var blocks = View(original).Layout.Blocks;

        Assert.Equal(new WordFootnoteLayout(1, "1", "First\nSecond", Id: 1), blocks[0].Footnotes![0]);
        var shared = new WordFootnoteLayout(1, "i", "Shared", "endnote", 1);
        Assert.Equal(shared, blocks[0].Footnotes![1]);
        Assert.Equal(shared, Assert.Single(blocks[1].Footnotes!));
        Assert.Throws<InvalidDataException>(() => Edit(original, new("editFootnote", 0, "Changed", NoteId: 1)));
        Assert.Throws<InvalidDataException>(() => Edit(original, new("deleteFootnote", 0, NoteId: 1)));
        Assert.Throws<InvalidDataException>(() => Edit(original, new("editEndnote", 0, "Changed", NoteId: 1)));
        Assert.Throws<InvalidDataException>(() => Edit(original, new("deleteEndnote", 1, NoteId: 1)));
    }

    [Theory]
    [InlineData("<w:trackRevisions/>")]
    [InlineData("<w:documentProtection w:edit='readOnly' w:enforcement='1'/>")]
    public void RejectsMutatingNotesInTrackedOrProtectedPackages(string settings)
    {
        const string body = """<w:p><w:r><w:t>Note</w:t><w:footnoteReference w:id="2"/></w:r></w:p>""";
        const string footnotes = """<w:footnote w:id="2"><w:p><w:r><w:t>Footnote</w:t></w:r></w:p></w:footnote>""";
        using var original = Package(body + TextParagraph, footnotes, settings: settings);
        var blocks = View(original).Layout.Blocks;
        Assert.False(Assert.Single(blocks[0].Footnotes!).CanEdit);
        Assert.All(blocks, block => Assert.False(block.CanInsertNote));
        Assert.Throws<InvalidDataException>(() => Edit(original, new("insertFootnote", 1, "New", Offset: 1)));
        Assert.Throws<InvalidDataException>(() => Edit(original, new("editFootnote", 0, "Changed", NoteId: 2)));
        Assert.Throws<InvalidDataException>(() => Edit(original, new("deleteFootnote", 0, NoteId: 2)));
    }

    [Fact]
    public void RejectsInvalidCaretAndUnsafeBodyTargets()
    {
        const string body = """
            <w:p><w:r><w:t>A😀B</w:t></w:r></w:p>
            <w:p><w:fldSimple w:instr="PAGE"><w:r><w:t>3</w:t></w:r></w:fldSimple></w:p>
            <w:p><w:permStart w:id="0" w:edGrp="everyone"/><w:r><w:t>Restricted</w:t></w:r><w:permEnd w:id="0"/></w:p>
            """;
        using var original = Package(body);
        Assert.False(View(original).Layout.Blocks[1].CanInsertNote);
        Assert.False(View(original).Layout.Blocks[2].CanInsertNote);
        Assert.Throws<InvalidDataException>(() => Edit(original, new("insertFootnote", 0, "Split surrogate", Offset: 2)));
        Assert.Throws<InvalidDataException>(() => Edit(original, new("insertFootnote", 0, "Out of range", Offset: 5)));
        Assert.Throws<InvalidDataException>(() => Edit(original, new("insertFootnote", 0, "\nTwo lines", Offset: 1)));
        Assert.Throws<InvalidDataException>(() => Edit(original, new("insertFootnote", 0, new string('a', 1025), Offset: 1)));
        Assert.Throws<InvalidDataException>(() => Edit(original, new("insertEndnote", 1, "Field", Offset: 1)));
        Assert.Throws<InvalidDataException>(() => Edit(original, new("insertEndnote", 2, "Permission range", Offset: 1)));
    }

    [Fact]
    public void CountsUnresolvedMarkersAgainstTheParagraphInsertionLimit()
    {
        var markers = string.Concat(Enumerable.Range(1, 8).Select(id => $"""<w:footnoteReference w:id="{id}"/>"""));
        const string footnotes = """<w:footnote w:id="1"><w:p><w:r><w:t>Resolved</w:t></w:r></w:p></w:footnote>""";
        using var original = Package($"<w:p><w:r><w:t>Text</w:t>{markers}</w:r></w:p>", footnotes);
        var block = Assert.Single(View(original).Layout.Blocks);
        Assert.Equal("Resolved", Assert.Single(block.Footnotes!).Text);
        Assert.False(block.CanInsertNote);
        Assert.Throws<InvalidDataException>(() => Edit(original, new("insertFootnote", 0, "Too many", Offset: 2)));
    }

    [Theory]
    [InlineData("""{"kind":"insertFootnote","source":0,"offset":1,"text":"Added","noteId":null}""")]
    [InlineData("""{"kind":"insertEndnote","source":0,"offset":1,"text":"Added","target":0}""")]
    [InlineData("""{"kind":"editFootnote","source":0,"noteId":1,"text":"Changed","offset":null}""")]
    [InlineData("""{"kind":"deleteFootnote","source":0,"noteId":1,"text":null}""")]
    [InlineData("""{"kind":"deleteEndnote","source":0,"noteId":1}""")]
    [InlineData("""{"kind":"deleteFootnote","source":1,"noteId":1}""")]
    [InlineData("""{"kind":"setContents","source":-1,"entries":[],"offset":0}""")]
    [InlineData("""{"kind":"editCaption","source":0,"text":"Caption","noteId":null}""")]
    [InlineData("""{"kind":"editEntry","source":0,"text":"Label","target":0,"offset":null}""")]
    public void RejectsFieldsAndNoteIdsOutsideTheOperationContract(string json)
    {
        using var original = Package(TextParagraph + TextParagraph);
        using var saved = Edit(original, new("insertFootnote", 0, "Before", Offset: 1));
        var edit = JsonSerializer.Deserialize<WordReferenceEdit>(json, JsonSerializerOptions.Web)!;
        Assert.Throws<InvalidDataException>(() => Edit(saved, edit));
        Assert.Equal("Before", Assert.Single(View(saved).Layout.Blocks[0].Footnotes!).Text);
    }

    private static MemoryStream Package(string body, string? footnotes = null, string? endnotes = null, string? settings = null)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            Feed(main, $"""<w:document xmlns:w="{W}"><w:body>{body}</w:body></w:document>""");
            if (footnotes is not null)
                Feed(main.AddNewPart<FootnotesPart>(), $"""<w:footnotes xmlns:w="{W}">{footnotes}</w:footnotes>""");
            if (endnotes is not null)
                Feed(main.AddNewPart<EndnotesPart>(), $"""<w:endnotes xmlns:w="{W}">{endnotes}</w:endnotes>""");
            if (settings is not null)
                Feed(main.AddNewPart<DocumentSettingsPart>(), $"""<w:settings xmlns:w="{W}">{settings}</w:settings>""");
        }
        return new MemoryStream(stream.ToArray(), writable: false);
    }

    private static void Feed(OpenXmlPart part, string xml)
    {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        part.FeedData(stream);
    }

    private static WordEditingView View(MemoryStream stream)
    {
        stream.Position = 0;
        return WordEditingPackage.ReadView(stream);
    }

    private static MemoryStream Edit(MemoryStream stream, WordReferenceEdit edit)
    {
        stream.Position = 0;
        return WordEditingPackage.EditReference(stream, edit);
    }

    private static void AssertValid(MemoryStream stream)
    {
        using var document = WordprocessingDocument.Open(new MemoryStream(stream.ToArray()), isEditable: false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
    }

    private static byte[] Entry(MemoryStream stream, string name)
    {
        using var archive = new ZipArchive(new MemoryStream(stream.ToArray()));
        using var part = archive.GetEntry(name)!.Open();
        using var bytes = new MemoryStream();
        part.CopyTo(bytes);
        return bytes.ToArray();
    }

    private static XDocument Part(MemoryStream stream, string name) =>
        XDocument.Load(new MemoryStream(Entry(stream, name)));
}
