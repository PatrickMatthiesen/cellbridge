using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Tests;

public sealed class WordObjectEditTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly byte[] Png = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAAAAADRSSBWAAAAC0lEQVR42mOsZwAAAQQAgZPs07IAAAAASUVORK5CYII=");
    private const string Plain = "<w:p><w:r><w:t>original</w:t></w:r></w:p>";
    private const string Picture = """
        <w:p><w:r><w:drawing><wp:inline>
          <wp:extent cx="1828800" cy="914400"/>
          <wp:docPr id="1" name="Photo" title="Title" descr="Before"/>
          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic>
              <pic:nvPicPr><pic:cNvPr id="0" name="Image"/><pic:cNvPicPr/></pic:nvPicPr>
              <pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
              <pic:spPr>
                <a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
                <a:prstGeom prst="rect"/>
              </pic:spPr>
            </pic:pic>
          </a:graphicData></a:graphic>
        </wp:inline></w:drawing></w:r></w:p>
        """;

    [Fact]
    public void ReplacesPlainTableTextWithSourceFormattingAndStableOrdinals()
    {
        using var input = Package(Plain + """
            <w:tbl>
              <w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>
                <w:p><w:pPr><w:jc w:val="center"/></w:pPr>
                  <w:r><w:rPr><w:b/></w:rPr><w:t>prefix cat</w:t></w:r>
                  <w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> dog suffix</w:t></w:r>
                </w:p>
              </w:tc></w:tr>
              <w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
                <w:tc><w:p><w:r><w:t>other</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
            """);
        var view = WordEditingPackage.ReadView(input);
        Assert.Equal([0, 2], Paragraphs(view, 1).Select(p => p.TableParagraph!.Value));
        Assert.All(Paragraphs(view, 1), p => Assert.True(p.CanEditText));
        input.Position = 0;
        using var output = WordEditingPackage.EditObject(input, new(1, 0, "prefix 🦊\tfox\r\n suffix"));

        var paragraphs = Paragraphs(WordEditingPackage.ReadView(output), 1);
        Assert.Collection(paragraphs[0].Runs,
            run => { Assert.True(run.Bold); Assert.Equal("prefix 🦊\t", run.Text); },
            run => { Assert.True(run.Italic); Assert.Equal("fox\n suffix", run.Text); });
        Assert.Equal("center", paragraphs[0].Align);
        Assert.Equal("other", Assert.Single(paragraphs[1].Runs).Text);
        Assert.Equal(2, paragraphs[1].TableParagraph);
        Assert.Equal("prefix 🦊\tfox\n suffix".Length + 2, paragraphs[1].Offset);
        AssertOnlyDocumentChanged(input, output);

        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(1, 1, "hidden continuation")));
    }

    [Fact]
    public void CanClearAndRefillTheOnlyParagraphInATable()
    {
        using var input = Package(Table(Plain));
        using var cleared = WordEditingPackage.EditObject(input, new(0, 0, ""));
        var paragraph = Assert.Single(Paragraphs(WordEditingPackage.ReadView(cleared), 0));
        Assert.Empty(paragraph.Runs);
        Assert.True(paragraph.CanEditText);
        cleared.Position = 0;
        using var refilled = WordEditingPackage.EditObject(cleared, new(0, 0, " <text> "));
        Assert.Equal(" <text> ", Assert.Single(Assert.Single(Paragraphs(WordEditingPackage.ReadView(refilled), 0)).Runs).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EditsOnlyTheSelectedPictureAndPreservesItsMedia(bool inTable)
    {
        var table = Table(Picture.Replace("id=\"1\"", "id=\"2\"", StringComparison.Ordinal));
        using var input = Package(Picture + table, image: true);
        var before = WordEditingPackage.ReadView(input);
        var tableParagraph = Assert.Single(Paragraphs(before, 1));
        Assert.Equal(0, tableParagraph.TableParagraph);
        Assert.False(tableParagraph.CanEditText);
        Assert.True(tableParagraph.Picture!.CanEdit);
        Assert.True(before.Layout.Blocks[0].Picture!.CanEdit);
        input.Position = 0;
        using var output = WordEditingPackage.EditObject(input, new(inTable ? 1 : 0, inTable ? 0 : null,
            Width: 120.5, Height: 90, Alt: "<New> & detailed"));

        var after = WordEditingPackage.ReadView(output);
        var pictures = new[] { after.Layout.Blocks[0].Picture!, Assert.Single(Paragraphs(after, 1)).Picture! };
        var target = inTable ? 1 : 0;
        Assert.Equal(120.5, pictures[target].Width);
        Assert.Equal(90, pictures[target].Height);
        Assert.Equal("<New> & detailed", pictures[target].Alt);
        Assert.Equal("data:image/png;base64," + Convert.ToBase64String(Png), pictures[target].DataUrl);
        Assert.Equal(144, pictures[1 - target].Width);
        Assert.Equal("Before", pictures[1 - target].Alt);
        using var documentStream = new MemoryStream(Parts(output)["word/document.xml"]);
        var document = XDocument.Load(documentStream);
        var extent = document.Descendants(Wp + "extent").ElementAt(target);
        var transform = document.Descendants(A + "ext").ElementAt(target);
        Assert.Equal("1530350", (string?)extent.Attribute("cx"));
        Assert.Equal("1143000", (string?)transform.Attribute("cy"));
        Assert.Equal((string?)extent.Attribute("cx"), (string?)transform.Attribute("cx"));
        AssertOnlyDocumentChanged(input, output);
    }

    [Theory]
    [InlineData("<w:documentProtection w:enforcement='1'/>")]
    [InlineData("<w:trackRevisions/>")]
    public void BlocksEditingWhenProtectedOrTrackingChanges(string settings)
    {
        using var input = Package(Table(Plain + Picture), image: true, settings: settings);
        var paragraphs = Paragraphs(WordEditingPackage.ReadView(input), 0);
        Assert.All(paragraphs, p => Assert.Null(p.TableParagraph));
        Assert.False(paragraphs[0].CanEditText);
        Assert.False(paragraphs[1].Picture!.CanEdit);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, 0, "replace")));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, 1, Alt: "")));
    }

    [Fact]
    public void CanClearAltTextAndChangeDimensionsIndependently()
    {
        using var input = Package(Picture, image: true);
        using var cleared = WordEditingPackage.EditObject(input, new(0, Alt: ""));
        var afterClear = Assert.IsType<WordPictureLayout>(WordEditingPackage.ReadView(cleared).Layout.Blocks[0].Picture);
        Assert.Equal("", afterClear.Alt);
        Assert.Equal(144, afterClear.Width);
        Assert.Equal(72, afterClear.Height);

        cleared.Position = 0;
        using var resized = WordEditingPackage.EditObject(cleared, new(0, Height: 100));
        var afterResize = Assert.IsType<WordPictureLayout>(WordEditingPackage.ReadView(resized).Layout.Blocks[0].Picture);
        Assert.Equal(afterClear with { Height = 100 }, afterResize);
    }

    [Theory]
    [InlineData("<w:p><w:hyperlink><w:r><w:t>linked</w:t></w:r></w:hyperlink></w:p>")]
    [InlineData("<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>hidden</w:t></w:r></w:p>")]
    [InlineData("<w:p><w:ins w:id='2'><w:r><w:t>tracked</w:t></w:r></w:ins></w:p>")]
    [InlineData("<w:p><w:fldSimple w:instr='TEST'><w:r><w:t>field</w:t></w:r></w:fldSimple></w:p>")]
    public void RefusesTableParagraphsWithUnsupportedContent(string paragraph)
    {
        using var input = Package(Table(paragraph));
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, 0, "replace")));
    }

    [Theory]
    [InlineData("<w:bookmarkStart w:id='1' w:name='Name'/>", "<w:bookmarkEnd w:id='1'/>")]
    [InlineData("<w:commentRangeStart w:id='1'/>", "<w:commentRangeEnd w:id='1'/>")]
    [InlineData("<w:r><w:fldChar w:fldCharType='begin'/></w:r>", "<w:r><w:fldChar w:fldCharType='end'/></w:r>")]
    public void RefusesEditsAcrossBlockRanges(string start, string end)
    {
        using var input = Package($"<w:p>{start}</w:p>" + Table(Plain) + Picture + $"<w:p>{end}</w:p>", image: true);
        var view = WordEditingPackage.ReadView(input);
        Assert.Null(view.Layout.Blocks[1].Table);
        Assert.Null(view.Layout.Blocks[2].Picture);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(1, 0, "replace")));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(2, Width: 100)));
    }

    [Theory]
    [InlineData("wp:inline", "wp:anchor")]
    [InlineData("<wp:docPr ", "<wp:docPr hidden=\"1\" ")]
    [InlineData("<a:xfrm>", "<a:xfrm rot=\"5400000\">")]
    [InlineData("<a:ext cx=\"1828800\"", "<a:ext cx=\"1828801\"")]
    public void RefusesUnsupportedOrAmbiguousPictureGeometry(string before, string after)
    {
        using var input = Package(Picture.Replace(before, after, StringComparison.Ordinal), image: true);
        Assert.False(WordEditingPackage.ReadView(input).Layout.Blocks[0].Picture?.CanEdit ?? false);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, Width: 120, Height: 60)));
    }

    [Fact]
    public void RefusesInvalidPayloadsAndTableGrowth()
    {
        using var input = Package(Table(Plain) + Picture, image: true);
        WordObjectEdit[] invalid =
        [
            new(-1, 0, "wrong source"), new(2, 0, "wrong source"), new(0, int.MaxValue, "wrong ordinal"),
            new(0, Text: "missing ordinal"), new(0, -1, "negative ordinal"), new(1, 0, Alt: ""),
            new(0, 0, "mixed", Width: 72), new(1), new(1, Width: double.NaN), new(1, Height: double.PositiveInfinity),
            new(1, Height: 1441), new(1, Width: 0.9), new(1, Alt: new string('a', 257)), new(1, Alt: "\0"),
            new(0, 0, "\0"), new(0, 0, new string('a', 32_769)), new(0, 0, new string('\t', 16_000))
        ];
        var original = input.ToArray();
        foreach (var edit in invalid)
        {
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, edit));
            Assert.Equal(original, input.ToArray());
        }
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<WordObjectEdit>("""{"text":"replacement"}""",
            JsonSerializerOptions.Web));
    }

    [Fact]
    public void RechecksGrowthAgainstTheRemainingTableTextBudgetAfterFailedLayouts()
    {
        var fullTable = Table(TextParagraph(new string('a', 32_768)));
        var failedTable = Table("<w:p><w:fldSimple w:instr='TEST'><w:r><w:t>" + new string('b', 32_758) +
            "</w:t></w:r></w:fldSimple></w:p>");
        using var input = Package(string.Concat(Enumerable.Repeat(fullTable, 7)) + failedTable + Table(Plain));
        var view = WordEditingPackage.ReadView(input);
        Assert.Null(view.Layout.Blocks[7].Table);
        Assert.True(Assert.Single(Paragraphs(view, 8)).CanEditText);
        input.Position = 0;
        using var atLimit = WordEditingPackage.EditObject(input, new(8, 0, "1234567890"));
        Assert.Equal("1234567890", Assert.Single(Assert.Single(Paragraphs(WordEditingPackage.ReadView(atLimit), 8)).Runs).Text);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(8, 0, "12345678901")));
    }

    [Fact]
    public void RechecksGrowthAgainstTheRemainingTableElementBudget()
    {
        const int tabsPerTable = 14_000;
        var tabs = string.Concat(Enumerable.Repeat("<w:tab/>", tabsPerTable));
        var fullTable = Table($"<w:p><w:r>{tabs}</w:r></w:p>");
        using var input = Package(string.Concat(Enumerable.Repeat(fullTable, 7)) + Table(Plain));
        Assert.True(Assert.Single(Paragraphs(WordEditingPackage.ReadView(input), 7)).CanEditText);
        input.Position = 0;
        // Seven preceding tables use 98,028 elements. The target needs four elements plus one per tab.
        using var atLimit = WordEditingPackage.EditObject(input, new(7, 0, new string('\t', 1_968)));
        Assert.Equal(1_968, Assert.Single(Assert.Single(Paragraphs(WordEditingPackage.ReadView(atLimit), 7)).Runs).Text.Length);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(7, 0, new string('\t', 1_969))));
    }

    [Fact]
    public void RechecksGrowthAgainstTheDocumentTextBudgetIncludingLaterBlocks()
    {
        using var input = Package(Table(Plain) + TextParagraph(new string('x', 2 * 1024 * 1024 - "original".Length)));
        Assert.True(Assert.Single(Paragraphs(WordEditingPackage.ReadView(input), 0)).CanEditText);
        input.Position = 0;
        var error = Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, 0, "original!")));
        Assert.Equal("The document exceeds the browser's text or formatting limit.", error.Message);
    }

    [Fact]
    public void UnchangedTextReturnsTheOriginalPackage()
    {
        using var input = Package(Table(Plain));
        using var output = WordEditingPackage.EditObject(input, new(0, 0, "original"));
        Assert.Equal(input.ToArray(), output.ToArray());
    }

    private static WordTableParagraph[] Paragraphs(WordEditingView view, int source) =>
        Assert.IsType<WordTableLayout>(view.Layout.Blocks[source].Table).Rows.SelectMany(row => row.Cells)
            .SelectMany(cell => cell.Paragraphs).ToArray();

    private static string Table(string content) => $"<w:tbl><w:tr><w:tc>{content}</w:tc></w:tr></w:tbl>";

    private static string TextParagraph(string text) => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";

    private static MemoryStream Package(string body, bool image = false, string? settings = null)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            using var xml = new MemoryStream(Encoding.UTF8.GetBytes($"""
                <w:document xmlns:w="{W}" xmlns:wp="{Wp}" xmlns:a="{A}" xmlns:pic="{Pic}" xmlns:r="{R}">
                  <w:body>{body}</w:body>
                </w:document>
                """));
            main.FeedData(xml);
            if (image)
            {
                using var media = new MemoryStream(Png);
                main.AddImagePart(ImagePartType.Png, "rIdImage").FeedData(media);
            }
            if (settings is not null)
            {
                using var data = new MemoryStream(Encoding.UTF8.GetBytes($"<w:settings xmlns:w=\"{W}\">{settings}</w:settings>"));
                main.AddNewPart<DocumentSettingsPart>().FeedData(data);
            }
        }
        stream.Position = 0;
        return stream;
    }

    private static void AssertOnlyDocumentChanged(MemoryStream input, MemoryStream output)
    {
        var before = Parts(input);
        var after = Parts(output);
        Assert.Equal(before.Keys.Order(), after.Keys.Order());
        Assert.NotEqual(before["word/document.xml"], after["word/document.xml"]);
        foreach (var name in before.Keys.Where(name => name != "word/document.xml"))
            Assert.Equal(before[name], after[name]);
    }

    private static Dictionary<string, byte[]> Parts(MemoryStream package)
    {
        using var copy = new MemoryStream(package.ToArray());
        using var zip = new ZipArchive(copy);
        return zip.Entries.ToDictionary(entry => entry.FullName, entry =>
        {
            using var data = entry.Open();
            using var buffer = new MemoryStream();
            data.CopyTo(buffer);
            return buffer.ToArray();
        });
    }
}
