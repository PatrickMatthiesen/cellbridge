using System.Text;
using System.Xml.Linq;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.Client.Tests;

public sealed class WordCaretInsertionTests
{
    private const string Png = "iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAAAAADRSSBWAAAAC0lEQVR42mOsZwAAAQQAgZPs07IAAAAASUVORK5CYII=";
    private const string Plain = "<w:p><w:r><w:t>abc</w:t></w:r></w:p>";
    private static readonly XNamespace Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace Word2010 = "http://schemas.microsoft.com/office/word/2010/wordml";
    private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InsertsBetweenStyledParagraphFragmentsAndPreservesBodyMarkup(bool picture)
    {
        using var input = CreatePackage("""
            <w:p><w:r><w:t>Before</w:t></w:r></w:p>
            <w:p w14:paraId="000000A1">
              <w:pPr><w:keepNext/><w:spacing w:after="100"/><w:jc w:val="center"/></w:pPr>
              <w:r><w:rPr><w:b/></w:rPr><w:t>Left</w:t><w:tab/><w:br/></w:r>
              <w:r w:rsidR="000000A1"><w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> T🙂 right</w:t><w:t>!</w:t></w:r>
              <w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>Rejoin</w:t></w:r>
            </w:p>
            <w:p><w:r><w:t>After</w:t></w:r></w:p>
            """);
        var (original, _) = ReadBody(input);
        using var output = Insert(input, picture, 1, "Left\t\n T🙂".Length);
        var view = WordEditingPackage.ReadView(output);
        AssertObject(view, picture, 2);
        Assert.Equal("Left\t\n T🙂", string.Concat(view.Paragraphs[1].Runs.Select(run => run.Text)));
        Assert.Equal(" right!Rejoin", string.Concat(view.Paragraphs[3].Runs.Select(run => run.Text)));
        Assert.False(view.Paragraphs[1].ReadOnly);
        Assert.False(view.Paragraphs[3].ReadOnly);

        var (body, _) = ReadBody(output, validate: true);
        var originalBlocks = original.Elements().ToArray();
        var blocks = body.Elements().ToArray();
        Assert.Equal(["p", "p", picture ? "p" : "tbl", "p", "p", "sectPr"], blocks.Select(block => block.Name.LocalName));
        Assert.True(XNode.DeepEquals(originalBlocks[0], blocks[0]));
        Assert.True(XNode.DeepEquals(originalBlocks[2], blocks[4]));
        Assert.True(XNode.DeepEquals(originalBlocks[3], blocks[5]));
        Assert.Equal("000000A1", (string?)blocks[1].Attribute(Word2010 + "paraId"));
        Assert.Null(blocks[3].Attribute(Word2010 + "paraId"));
        Assert.All(new[] { blocks[1], blocks[3] },
            block => Assert.True(XNode.DeepEquals(originalBlocks[1].Element(Word + "pPr"), block.Element(Word + "pPr"))));
        var originalRuns = originalBlocks[1].Elements(Word + "r").ToArray();
        var left = blocks[1].Elements(Word + "r").ToArray();
        var right = blocks[3].Elements(Word + "r").ToArray();
        Assert.True(XNode.DeepEquals(originalRuns[0], left[0]));
        Assert.True(XNode.DeepEquals(originalRuns[2], right[1]));
        Assert.All(new[] { left[1], right[0] }, run =>
        {
            Assert.Equal("000000A1", (string?)run.Attribute(Word + "rsidR"));
            Assert.True(XNode.DeepEquals(originalRuns[1].Element(Word + "rPr"), run.Element(Word + "rPr")));
            Assert.Equal("preserve", (string?)run.Element(Word + "t")!.Attribute(XNamespace.Xml + "space"));
        });
    }

    [Theory]
    [InlineData(false, 0, "abc", 0)]
    [InlineData(true, 0, "abc", 0)]
    [InlineData(false, 3, "abc", 1)]
    [InlineData(true, 3, "abc", 1)]
    [InlineData(false, 0, "", 1)]
    [InlineData(true, 0, "", 1)]
    public void InsertsAtEitherEdgeWithoutSplittingTheParagraph(bool picture, int offset, string text, int index)
    {
        using var input = CreatePackage($"<w:p><w:pPr><w:jc w:val='center'/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>");
        var (original, _) = ReadBody(input);
        using var output = Insert(input, picture, 0, offset);
        AssertObject(WordEditingPackage.ReadView(output), picture, index);
        var (body, _) = ReadBody(output, validate: true);
        var blocks = body.Elements().ToArray();
        Assert.Equal(3, blocks.Length);
        Assert.True(XNode.DeepEquals(original.Elements().First(), blocks[1 - index]));
        Assert.Equal(Word + "sectPr", blocks[^1].Name);
    }

    [Fact]
    public void SplitsAnEditableHyperlinkWithoutChangingItsRelationshipOrNeighboringMarkup()
    {
        var target = new Uri("https://example.invalid/link");
        using var input = CreatePackage("""
            <w:p>
              <w:proofErr w:type="spellStart"/><w:r><w:t>First</w:t></w:r><w:proofErr w:type="spellEnd"/>
              <w:hyperlink r:id="rIdLink" w:tooltip="Keep this link">
                <w:r><w:t>Linked text</w:t></w:r>
              </w:hyperlink>
            </w:p>
            """, link: target);
        using var output = Insert(input, false, 0, "FirstLinked".Length);
        var view = WordEditingPackage.ReadView(output);
        Assert.Equal(target.AbsoluteUri, view.Paragraphs[0].Runs[1].Link);
        Assert.Equal(target.AbsoluteUri, Assert.Single(view.Paragraphs[2].Runs).Link);
        var (body, link) = ReadBody(output, validate: true);
        Assert.Equal(target, link);
        Assert.Equal(2, body.Descendants(Word + "proofErr").Count());
        var links = body.Descendants(Word + "hyperlink").ToArray();
        Assert.Equal(["Linked", " text"], links.Select(element => element.Element(Word + "r")!.Element(Word + "t")!.Value));
        Assert.All(links, element =>
        {
            Assert.Equal("rIdLink", (string?)element.Attribute(Relationships + "id"));
            Assert.Equal("Keep this link", (string?)element.Attribute(Word + "tooltip"));
        });
    }

    [Theory]
    [InlineData(-1, 0)]
    [InlineData(0, -1)]
    [InlineData(1, 0)]
    [InlineData(0, 4)]
    public void RejectsInvalidCaretSourcesAndOffsets(int source, int offset)
    {
        AssertRejected(Plain, source, offset);
    }

    [Theory]
    [InlineData("<w:p><w:r><w:t>a🙂c</w:t></w:r></w:p>", 2)]
    [InlineData("<w:p><w:r><w:t>a&#xD;&#xA;b</w:t></w:r></w:p>", 2)]
    [InlineData("<w:p><w:r><w:t>a&#x1;b</w:t></w:r></w:p>", 1)]
    [InlineData("<w:p><w:r><w:t>a&#xD800;b</w:t></w:r></w:p>", 1)]
    [InlineData("<w:p><w:fldSimple w:instr='DATE'><w:r><w:t>abc</w:t></w:r></w:fldSimple></w:p>", 0)]
    [InlineData("<w:p><w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:t>abc</w:t></w:r></w:p>", 1)]
    [InlineData("<w:p><w:pPr><w:rPr><w:del w:id='2' w:author='Author'/></w:rPr></w:pPr><w:r><w:t>abc</w:t></w:r></w:p>", 3)]
    [InlineData("<w:p><w:ins w:id='2' w:author='Author'><w:r><w:t>abc</w:t></w:r></w:ins></w:p>", 1)]
    [InlineData("<w:p><w:commentRangeStart w:id='2'/><w:r><w:t>abc</w:t></w:r><w:commentRangeEnd w:id='2'/></w:p>", 1)]
    [InlineData("<w:p><w:proofErr w:type='spellStart'/><w:r><w:t>abc</w:t></w:r><w:proofErr w:type='spellEnd'/></w:p>", 1)]
    [InlineData("<w:tbl><w:tr><w:tc><w:p><w:r><w:t>abc</w:t></w:r></w:p></w:tc></w:tr></w:tbl>", 0)]
    public void RejectsUnsafeCaretAnchors(string body, int offset)
    {
        AssertRejected(body, 0, offset);
    }

    [Fact]
    public void RejectsAnAnchorAfterARevisedParagraphMarkAndTrackChanges()
    {
        AssertRejected("<w:p><w:pPr><w:rPr><w:del w:id='2' w:author='Author'/></w:rPr></w:pPr></w:p>" + Plain, 1, 1);
        AssertRejected(Plain, 0, 1, settings: "<w:trackRevisions/>");
    }

    [Fact]
    public void ReservesTheExtraTopLevelBlockNeededForAnInteriorCaret()
    {
        var body = Plain + string.Concat(Enumerable.Repeat("<w:p/>", 9_998));
        AssertRejected(body, 0, 1);
    }

    [Fact]
    public void RejectsOffsetForTableEditsOtherThanTopLevelInsertion()
    {
        using var input = CreatePackage(Plain);
        using var table = WordEditingPackage.EditTable(input, new("insert", -1));
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditTable(table, new("insertRow", 1, Offset: 0)));
    }

    private static void AssertRejected(string body, int source, int offset, string settings = "")
    {
        using var input = CreatePackage(body, settings: settings);
        Assert.Throws<InvalidDataException>(() => Insert(input, false, source, offset));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => Insert(input, true, source, offset));
    }

    private static MemoryStream Insert(MemoryStream input, bool picture, int source, int offset)
    {
        input.Position = 0;
        return picture ? WordEditingPackage.InsertPicture(input, new(source, Png, "Inserted picture", 32, 32, offset))
            : WordEditingPackage.EditTable(input, new("insert", source, Rows: 2, Columns: 2, Offset: offset));
    }

    private static void AssertObject(WordEditingView view, bool picture, int index)
    {
        if (picture)
            Assert.True(view.Layout.Blocks[index].Picture!.CanEdit);
        else
            Assert.True(view.Layout.Blocks[index].Table!.CanEditStructure);
    }

    private static (XElement Body, Uri? Link) ReadBody(Stream stream, bool validate = false)
    {
        stream.Position = 0;
        using var package = WordprocessingDocument.Open(stream, false);
        if (validate)
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(package).Select(error => error.Description));
        var main = package.MainDocumentPart!;
        using var xml = main.GetStream();
        return (XDocument.Load(xml, LoadOptions.PreserveWhitespace).Root!.Element(Word + "body")!,
            main.HyperlinkRelationships.SingleOrDefault()?.Uri);
    }

    private static MemoryStream CreatePackage(string body, Uri? link = null, string settings = "")
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            using var xml = new MemoryStream(Encoding.UTF8.GetBytes($"""
                <w:document xmlns:w="{Word}" xmlns:w14="{Word2010}" xmlns:r="{Relationships}"
                  xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14">
                  <w:body>{body}<w:sectPr/></w:body>
                </w:document>
                """));
            main.FeedData(xml);
            if (link is not null)
                main.AddHyperlinkRelationship(link, true, "rIdLink");
            if (settings.Length != 0)
            {
                using var settingsXml = new MemoryStream(Encoding.UTF8.GetBytes($"""
                    <w:settings xmlns:w="{Word}">{settings}</w:settings>
                    """));
                main.AddNewPart<DocumentSettingsPart>().FeedData(settingsXml);
            }
        }
        stream.Position = 0;
        return stream;
    }
}
