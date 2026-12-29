using System.Xml.Linq;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsWordXmlTests
{
    [Fact]
    public void ReadsScriptSpecificFontsAndPreservesUnchangedXml()
    {
        const string cjk = "<w:p w14:paraId='0000000A' w14:textId='0000000B'>" +
            "<w:r><w:rPr><w:rFonts w:hint='eastAsia' w:ascii='MS Gothic' w:hAnsi='MS Gothic' " +
            "w:eastAsia='MS Gothic' w:cs='MS Gothic'/></w:rPr><w:t>逆</w:t></w:r></w:p>";
        const string emoji = "<w:p><w:r><w:rPr><w:rFonts w:ascii='Segoe UI Emoji' " +
            "w:hAnsi='Segoe UI Emoji' w:cs='Segoe UI Emoji'/></w:rPr><w:t>😀</w:t></w:r></w:p>";
        var original = Read(DocumentXml(cjk + emoji));
        var model = original.Document;
        var cjkFont = new OcsWordFonts("MS Gothic", "MS Gothic", "MS Gothic", "MS Gothic", OcsWordFontHint.EastAsia);
        var emojiFont = new OcsWordFonts("Segoe UI Emoji", "Segoe UI Emoji", ComplexScript: "Segoe UI Emoji");
        Assert.Equal(cjkFont, Assert.Single(model.Paragraphs[0].Runs).Style.Fonts);
        Assert.Equal(emojiFont, Assert.Single(model.Paragraphs[1].Runs).Style.Fonts);
        model.Paragraphs[1] = model.Paragraphs[1] with { Runs = [new("😀😀", new(Fonts: emojiFont, Bold: true))] };

        var xml = Write(original, model);
        Assert.Contains(cjk, xml, StringComparison.Ordinal);
        var updated = Read(xml).Document;
        Assert.Equal((0xAu, 0xBu), ReadIds(updated)[0]);
        Assert.Equal(emojiFont, Assert.Single(updated.Paragraphs[1].Runs).Style.Fonts);
        Assert.True(Assert.Single(updated.Paragraphs[1].Runs).Style.Bold);
        var fonts = XDocument.Parse(xml).Descendants(W + "rFonts").Last();
        Assert.Null(fonts.Attribute(W + "eastAsia"));
        Assert.Null(fonts.Attribute(W + "hint"));
    }

    [Fact]
    public void RoundTripsNewFontsAndFontRemovalThroughBinaryAndXml()
    {
        const string body = """
            <w:p w14:paraId="0000000A" w14:textId="0000000B">
              <w:r><w:rPr><w:rFonts w:ascii="Former font"/></w:rPr><w:t>plain</w:t></w:r>
            </w:p>
            """;
        var original = Read(DocumentXml(body));
        var model = original.Document;
        var mark = new OcsWordStyle(Fonts: new(ComplexScript: "Name & Family", Hint: OcsWordFontHint.ComplexScript));
        var cjk = new OcsWordStyle(Fonts: new("MS Gothic", "MS Gothic", "MS Gothic", "MS Gothic", OcsWordFontHint.EastAsia));
        var emoji = new OcsWordStyle(Fonts: new("Segoe UI Emoji", "Segoe UI Emoji", ComplexScript: "Segoe UI Emoji"));
        model.Paragraphs[0] = model.Paragraphs[0] with
        {
            Runs = [new("plain"), new("逆", cjk), new("😀", emoji)],
            Mark = mark,
            TextId = 0xC
        };
        using var word = new MemoryStream();
        using var table = new MemoryStream();
        using var styles = new MemoryStream();
        using var fonts = new MemoryStream();
        using var dop = new MemoryStream();
        using var ids = new MemoryStream();
        OcsWordBinaryWriter.Write(model, new(word, table, styles, fonts, dop, ids), default);
        var streams = new Dictionary<string, MemoryStream>
        {
            ["Stsh"] = styles, ["Sttbfffn"] = fonts, ["Dop"] = dop, ["Parids"] = ids
        };
        var fromBinary = OcsWordBinaryReader.Read(word, table, default,
            name => streams.TryGetValue(name, out var contents) ? new MemoryStream(contents.ToArray()) : null,
            model.Defaults);
        Assert.Equal(mark, fromBinary.Paragraphs[0].Mark);
        Assert.Equal(model.Paragraphs[0].Runs, fromBinary.Paragraphs[0].Runs);
        var xml = Write(original, fromBinary);
        Assert.Contains("w:hint=\"cs\"", xml, StringComparison.Ordinal);
        Assert.Contains("Name &amp; Family", xml, StringComparison.Ordinal);
        Assert.DoesNotContain("Former font", xml, StringComparison.Ordinal);
        var reread = Read(xml).Document;
        Assert.Equal((0xAu, 0xCu), ReadIds(reread)[0]);
        Assert.Equal(mark, reread.Paragraphs[0].Mark);
        Assert.Equal(model.Paragraphs[0].Runs, reread.Paragraphs[0].Runs);
    }

    [Fact]
    public void AcceptsHintOnlyAndTreatsDefaultHintAsInheritedFormatting()
    {
        const string body = """
            <w:p><w:r><w:rPr><w:rFonts w:hint="default"/></w:rPr><w:t>first</w:t></w:r>
              <w:r><w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr><w:t>second</w:t></w:r></w:p>
            """;
        var original = Read(DocumentXml(body));
        var model = original.Document;
        Assert.Null(model.Paragraphs[0].Runs[0].Style.Fonts);
        Assert.Equal(new OcsWordFonts(Hint: OcsWordFontHint.EastAsia), model.Paragraphs[0].Runs[1].Style.Fonts);
        model.Paragraphs[0].Runs[0] = new("first", new(Fonts: new OcsWordFonts()));
        using var output = new MemoryStream();
        Assert.False(original.Write(model, output, default));
        Assert.Equal(0, output.Length);
    }

    [Theory]
    [InlineData("<w:rFonts w:ascii='Face' w:asciiTheme='majorHAnsi'/>")]
    [InlineData("<w:rFonts w:eastAsiaTheme='minorEastAsia'/>")]
    [InlineData("<w:rFonts w:cstheme='minorBidi'/>")]
    [InlineData("<w:rFonts w:hint='other'/>")]
    [InlineData("<w:rFonts ascii='Bad namespace'/>")]
    [InlineData("<w:rFonts w:val='Unsupported'/>")]
    [InlineData("<w:rFonts w:eastAsia=''/>")]
    [InlineData("<w:rFonts w:cs=' Leading space'/>")]
    [InlineData("<w:rFonts w:ascii='Control&#x9;Character'/>")]
    [InlineData("<w:rFonts><w:b/></w:rFonts>")]
    [InlineData("<w:rFonts w:ascii='First'/><w:rFonts w:ascii='Second'/>")]
    public void RejectsUnsupportedFontMarkup(string properties)
    {
        var body = $"<w:p><w:r><w:rPr>{properties}</w:rPr><w:t>text</w:t></w:r></w:p>";
        Assert.Throws<InvalidDataException>(() => Read(DocumentXml(body)));
    }

    [Fact]
    public void EnforcesTheFfnFontNameLimitInUtf16CodeUnits()
    {
        var original = Read(DocumentXml("<w:p/>"));
        var face = new string('a', 105) + "𐀀";
        var valid = new OcsWordStyle(Fonts: new(Ascii: face));
        var xml = Write(original, new([new([new("text", valid)])]));
        Assert.Equal(valid, Assert.Single(Assert.Single(Read(xml).Document.Paragraphs).Runs).Style);

        using var output = new MemoryStream();
        foreach (var invalid in new OcsWordFonts[]
        {
            new(Ascii: face + "a"), new(HighAnsi: "Trailing "), new(EastAsia: "Invalid\uD800"),
            new(ComplexScript: "Invalid\u0001"), new(Hint: (OcsWordFontHint)255)
        })
            Assert.Throws<InvalidDataException>(() => original.Write(new([new([new("text", new(Fonts: invalid))])]), output, default));
        Assert.Equal(0, output.Length);
    }
}
