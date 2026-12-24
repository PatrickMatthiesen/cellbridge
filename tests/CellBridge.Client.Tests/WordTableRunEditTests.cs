using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Tests;

public sealed class WordTableRunEditTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string Plain = "<w:p><w:r><w:t>original</w:t></w:r></w:p>";

    [Fact]
    public void SavesNestedFormattedRunsAndPreservesSourcePropertiesAndEmptyRuns()
    {
        const string imported = """
            <w:p>
              <w:pPr><w:jc w:val="center"/></w:pPr>
              <w:proofErr w:type="spellStart"/>
              <w:r w:rsidR="12345678"><w:rPr><w:smallCaps/><w:lang w:val="en-GB"/></w:rPr><w:t>alpha</w:t></w:r>
              <w:proofErr w:type="spellEnd"/>
              <w:r><w:rPr><w:noProof/></w:rPr></w:r>
              <w:r><w:rPr><w:i/><w:highlight w:val="green"/><w:u w:val="double"/></w:rPr><w:t>gamma</w:t></w:r>
            </w:p>
            """;
        using var input = Package(Plain + Table(Plain + Table(imported) + Plain));
        var paragraph = TableParagraph(WordEditingPackage.ReadView(input), source: 1, ordinal: 1);
        Assert.True(paragraph.CanEditRuns);
        Assert.Equal([0, 2], paragraph.Runs.Select(run => run.SourceRun!.Value));
        var json = JsonSerializer.SerializeToElement(paragraph, JsonSerializerOptions.Web);
        Assert.True(json.GetProperty("canEditRuns").GetBoolean());

        input.Position = 0;
        using var unchanged = WordEditingPackage.EditObject(input, new(1, 1, Runs: paragraph.Runs));
        Assert.Equal(input.ToArray(), unchanged.ToArray());

        var edit = JsonSerializer.Deserialize<WordObjectEdit>("""
            {"source":1,"tableParagraph":1,"runs":[
              {"text":"alpha ","sourceRun":0,"bold":true,"italic":true,"underline":true,"strike":true,
                "font":"Aptos","size":12.5,"color":"#1A2B3C","highlight":"yellow","verticalAlign":"subscript"},
              {"text":"beta","sourceRun":0,"bold":true,"verticalAlign":"superscript"},
              {"text":"\tgamma","sourceRun":2,"italic":true,"underline":true},
              {"text":"\r\n fox 🦊 ","underline":true}
            ]}
            """, JsonSerializerOptions.Web)!;
        input.Position = 0;
        using var output = WordEditingPackage.EditObject(input, edit);

        var saved = TableParagraph(WordEditingPackage.ReadView(output), source: 1, ordinal: 1);
        Assert.True(saved.CanEditRuns);
        Assert.Equal("center", saved.Align);
        Assert.Equal(new WordRunProjection[]
        {
            new("alpha ", Bold: true, Italic: true, Underline: true, Strike: true, Font: "Aptos", Size: 12.5,
                Color: "#1a2b3c", SourceRun: 0, Highlight: "yellow", VerticalAlign: "subscript"),
            new("beta", Bold: true, SourceRun: 1, VerticalAlign: "superscript"),
            new("\tgamma", Italic: true, Underline: true, SourceRun: 3, Highlight: "green"),
            new("\n fox 🦊 ", Underline: true, SourceRun: 4)
        }, saved.Runs);

        var before = ReadXml(input);
        var after = ReadXml(output);
        var oldTarget = before.Descendants(W + "p").ElementAt(2);
        var newTarget = after.Descendants(W + "p").ElementAt(2);
        var originalRuns = oldTarget.Elements(W + "r").ToArray();
        var actualRuns = newTarget.Elements(W + "r").ToArray();
        foreach (var run in actualRuns.Take(2))
        {
            Assert.Equal("12345678", (string?)run.Attribute(W + "rsidR"));
            Assert.NotNull(run.Element(W + "rPr")!.Element(W + "smallCaps"));
            Assert.Equal("en-GB", (string?)run.Element(W + "rPr")!.Element(W + "lang")!.Attribute(W + "val"));
        }
        Assert.True(XNode.DeepEquals(originalRuns[1], actualRuns[2]));
        Assert.True(XNode.DeepEquals(originalRuns[2].Element(W + "rPr"), actualRuns[3].Element(W + "rPr")));
        Assert.Equal(["spellStart", "spellEnd"], newTarget.Elements(W + "proofErr").Select(mark => (string?)mark.Attribute(W + "type")));
        Assert.NotNull(actualRuns[3].Element(W + "tab"));
        Assert.NotNull(actualRuns[4].Element(W + "br"));
        Assert.Equal("preserve", (string?)actualRuns[4].Element(W + "t")!.Attribute(XNamespace.Xml + "space"));
        newTarget.ReplaceWith(new XElement(oldTarget));
        Assert.True(XNode.DeepEquals(before, after));
    }

    [Fact]
    public void ClearsAndRefillsFormattedParagraphRuns()
    {
        using var input = Package(Table(Plain));
        using var cleared = WordEditingPackage.EditObject(input, new(0, 0, Runs: []));
        var empty = TableParagraph(WordEditingPackage.ReadView(cleared));
        Assert.True(empty.CanEditRuns);
        Assert.Empty(empty.Runs);

        cleared.Position = 0;
        using var refilled = WordEditingPackage.EditObject(cleared, new(0, 0, Runs: [new("New", Bold: true)]));
        Assert.Equal(new WordRunProjection("New", Bold: true, SourceRun: 0),
            Assert.Single(TableParagraph(WordEditingPackage.ReadView(refilled)).Runs));
    }

    [Fact]
    public void KeepsCachedPageBreakParagraphsOnTheTextPath()
    {
        using var input = Package(Table("<w:p><w:r><w:lastRenderedPageBreak/><w:t>original</w:t></w:r></w:p>"));
        var paragraph = TableParagraph(WordEditingPackage.ReadView(input));
        Assert.True(paragraph.CanEditText);
        Assert.False(paragraph.CanEditRuns);
        Assert.Null(Assert.Single(paragraph.Runs).SourceRun);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, 0, Runs: [])));

        input.Position = 0;
        using var cleared = WordEditingPackage.EditObject(input, new(0, 0, Text: ""));
        Assert.Single(ReadXml(cleared).Descendants(W + "lastRenderedPageBreak"));
    }

    [Theory]
    [InlineData("<w:documentProtection w:enforcement='1'/>")]
    [InlineData("<w:trackRevisions/>")]
    public void BlocksFormattedRunsInProtectedAndTrackedDocuments(string settings)
    {
        using var input = Package(Table(Plain), settings);
        var view = WordEditingPackage.ReadView(input);
        Assert.False(Assert.Single(Assert.Single(view.Layout.Blocks[0].Table!.Cells()).Paragraphs).CanEditRuns);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, 0, Runs: [new("new")])));
    }

    [Theory]
    [InlineData("<w:bookmarkStart w:id='2' w:name='anchor'/>", "<w:bookmarkEnd w:id='2'/>")]
    [InlineData("<w:permStart w:id='2' w:edGrp='everyone'/>", "<w:permEnd w:id='2'/>")]
    public void BlocksFormattedRunsAcrossBodyRanges(string open, string close)
    {
        using var input = Package($"<w:p>{open}</w:p>{Table(Plain)}<w:p>{close}</w:p>");
        Assert.Null(WordEditingPackage.ReadView(input).Layout.Blocks[1].Table);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(1, 0, Runs: [new("new")])));
    }

    [Theory]
    [InlineData("<w:bookmarkStart w:id='2' w:name='anchor'/><w:r><w:t>text</w:t></w:r><w:bookmarkEnd w:id='2'/>")]
    [InlineData("<w:fldSimple w:instr='TEST'><w:r><w:t>field</w:t></w:r></w:fldSimple>")]
    [InlineData("<w:ins w:id='2'><w:r><w:t>tracked</w:t></w:r></w:ins>")]
    [InlineData("<w:hyperlink w:anchor='anchor'><w:r><w:t>linked</w:t></w:r></w:hyperlink>")]
    [InlineData("<w:r><w:rPr><w:vanish/></w:rPr><w:t>hidden</w:t></w:r>")]
    public void RefusesFormattedEditsToSpecialInlineContent(string content)
    {
        using var input = Package(Table($"<w:p>{content}</w:p>"));
        var view = WordEditingPackage.ReadView(input);
        Assert.False(view.Layout.Blocks[0].Table?.Cells().SelectMany(cell => cell.Paragraphs).Any(p => p.CanEditRuns) ?? false);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, 0, Runs: [new("new")])));
    }

    [Fact]
    public void RejectsMixedPayloadsInvalidRunsAndExcessiveGrowth()
    {
        using var input = Package(Table(Plain));
        WordObjectEdit[] invalid =
        [
            new(0, Runs: []), new(0, -1, Runs: []), new(0, 1, Runs: []),
            new(0, 0, Text: "text", Runs: []), new(0, 0, Width: 72, Runs: []), new(0, 0, Data: "", Runs: []),
            new(0, 0, Runs: [null!]), new(0, 0, Runs: [new(null!)]), new(0, 0, Runs: [new("\0")]),
            new(0, 0, Runs: [new("new", SourceRun: -1)]), new(0, 0, Runs: [new("new", SourceRun: 1)]),
            new(0, 0, Runs: [new("new", Link: "https://example.com/")]), new(0, 0, Runs: [new("new", Font: " ")]),
            new(0, 0, Runs: [new("new", Size: double.NaN)]), new(0, 0, Runs: [new("new", Color: "orange")]),
            new(0, 0, Runs: [new("new", Highlight: "orange")]), new(0, 0, Runs: [new("new", VerticalAlign: "top")]),
            new(0, 0, Runs: [new(new string('a', 16_384)), new(new string('b', 16_385))]),
            new(0, 0, Runs: Enumerable.Repeat(new WordRunProjection(""), 16_001).ToArray()),
            new(0, 0, Runs: [new(new string('\t', 16_000))])
        ];
        var original = input.ToArray();
        foreach (var edit in invalid)
        {
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, edit));
            Assert.Equal(original, input.ToArray());
        }
    }

    private static WordTableParagraph TableParagraph(WordEditingView view, int source = 0, int ordinal = 0) =>
        view.Layout.Blocks[source].Table!.SelfAndDescendants().SelectMany(table => table.Cells())
            .SelectMany(cell => cell.Paragraphs).Single(paragraph => paragraph.TableParagraph == ordinal);

    private static string Table(string content) => $"<w:tbl><w:tr><w:tc>{content}</w:tc></w:tr></w:tbl>";

    private static MemoryStream Package(string body, string? settings = null)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            using var xml = new MemoryStream(Encoding.UTF8.GetBytes($"<w:document xmlns:w='{W}'><w:body>{body}</w:body></w:document>"));
            main.FeedData(xml);
            if (settings is not null)
            {
                using var settingsXml = new MemoryStream(Encoding.UTF8.GetBytes($"<w:settings xmlns:w='{W}'>{settings}</w:settings>"));
                main.AddNewPart<DocumentSettingsPart>().FeedData(settingsXml);
            }
        }
        stream.Position = 0;
        return stream;
    }

    private static XDocument ReadXml(Stream stream)
    {
        stream.Position = 0;
        using var document = WordprocessingDocument.Open(stream, false);
        using var xml = document.MainDocumentPart!.GetStream();
        return XDocument.Load(xml);
    }
}
