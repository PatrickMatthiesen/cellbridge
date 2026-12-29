using System.Text;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.FssHttpB.Tests;

public sealed partial class OcsWordBinaryWriterTests
{
    [Fact]
    public void WritesEachFontOverrideAndHintOnItsOwn()
    {
        var defaults = new OcsWordDefaults(FontName: "Aptos");
        var runs = new OcsWordRun[]
        {
            new("A", new(Fonts: new(Ascii: "Latin"))),
            new("é", new(Fonts: new(HighAnsi: "Latin"))),
            new("逆", new(Fonts: new(EastAsia: "東アジア"))),
            new("ع", new(Fonts: new(ComplexScript: "Script"))),
            new("B", new(Fonts: new(Ascii: defaults.FontName))),
            new("C", new(Fonts: new(Hint: OcsWordFontHint.EastAsia))),
            new("D", new(Fonts: new(Hint: OcsWordFontHint.ComplexScript))),
            new("E", new(Fonts: new()))
        };
        var streams = Write(new([new(runs)]) { Defaults = defaults });
        Assert.Equal(["Aptos", "Latin", "東アジア", "Script"], ReadFontNames(streams.Fonts));
        Assert.Equal(0, I32(streams.Word, 154 + 15 * 8));
        Assert.Equal(streams.Fonts.Length, I32(streams.Word, 158 + 15 * 8));
        var properties = ReadFormatting(streams.Word, streams.Table, 2048, (runs.Length + 1) * 2, paragraph: false);
        Assert.Equal(
            [
                new byte[] { 0x4F, 0x4A, 1, 0 },
                [0x51, 0x4A, 1, 0],
                [0x50, 0x4A, 2, 0],
                [0x5E, 0x4A, 3, 0],
                [0x4F, 0x4A, 0, 0],
                [0x6F, 0x28, 1],
                [0x6F, 0x28, 2],
                [],
                []
            ],
            properties.Select(range => range.Properties).ToArray());
    }

    [Fact]
    public void RoundTripsFontsOnRunsAndMarksAndKeepsInheritedFormatting()
    {
        var defaults = new OcsWordDefaults(FontName: "Aptos", HalfPoints: 24);
        var cjk = new OcsWordStyle(Bold: true, Italic: true, Underline: true, Strike: true, HalfPoints: 31,
            ColorRgb: 0x1265AC, Fonts: new("Latin", "Ansi", "東アジア", "Script", OcsWordFontHint.EastAsia));
        var emoji = new OcsWordStyle(Fonts: new("Emoji", "Emoji", ComplexScript: "Emoji"));
        var mark = new OcsWordStyle(Italic: true, Fonts: new(Ascii: "Empty Line"));
        var document = new OcsWordDocument([
            new([new("逆", cjk), new("🙂", emoji), new("plain")], mark),
            new([], new(Fonts: new(Hint: OcsWordFontHint.ComplexScript)))
        ]) { Defaults = defaults };

        var streams = Write(document);
        var repeat = Write(document);
        Assert.Equal(streams.Fonts, repeat.Fonts);
        Assert.Equal(streams.Word, repeat.Word);
        Assert.Equal(["Aptos", "Latin", "東アジア", "Ansi", "Script", "Emoji", "Empty Line"],
            ReadFontNames(streams.Fonts));
        Assert.Equal(
            [0x4F, 0x4A, 5, 0, 0x51, 0x4A, 5, 0, 0x5E, 0x4A, 5, 0],
            ReadFormatting(streams.Word, streams.Table, 2048, I32(streams.Word, 76) * 2, paragraph: false)[1].Properties);

        var decoded = Read(streams, defaults);
        Assert.Equal(document.Paragraphs.Length, decoded.Paragraphs.Length);
        for (var i = 0; i < document.Paragraphs.Length; i++)
        {
            Assert.Equal(document.Paragraphs[i].Runs, decoded.Paragraphs[i].Runs);
            Assert.Equal(document.Paragraphs[i].Mark, decoded.Paragraphs[i].Mark);
        }
    }

    [Fact]
    public void OmitsUnusedFacesOnEmptyRuns()
    {
        var streams = Write(new([new([new("", new(Fonts: new(Ascii: "Unused"))), new("text")])]));
        Assert.Equal(["Times New Roman"], ReadFontNames(streams.Fonts));
    }

    [Theory]
    [InlineData("")]
    [InlineData("  ")]
    [InlineData("A\0B")]
    [InlineData("A\tB")]
    [InlineData("A\uFFFFB")]
    public void RejectsUnrepresentableDirectFonts(string fontName)
    {
        AssertRejected(new([new([new("text", new(Fonts: new(Ascii: fontName)))])]));
    }

    [Fact]
    public void RejectsInvalidDirectFontsOnMarksAndEmptyRuns()
    {
        AssertRejected(new([new([], new(Fonts: new(HighAnsi: new string('x', 108))))]));
        AssertRejected(new([new([], new(Fonts: new(Hint: (OcsWordFontHint)3)))]));
        AssertRejected(new([new([new("", new(Fonts: new(EastAsia: "\uD800")))])]));
    }

    [Fact]
    public void Accepts64KiBOfFontRecordsAndRejectsFurtherGrowth()
    {
        // The default contributes 72 bytes after the four-byte table header.
        // Add 255 records of 256 bytes and one of 180 to reach 65536 bytes.
        var runs = Enumerable.Range(0, 255)
            .Select(i => new OcsWordRun("a", new(Fonts: new(Ascii: $"Font {i}".PadRight(107, 'x')))))
            .Append(new("b", new(Fonts: new(Ascii: new string('z', 69)))))
            .ToArray();
        var streams = Write(new([new(runs)]));
        Assert.Equal(64 * 1024, streams.Fonts.Length);
        Assert.Equal(257, ReadFontNames(streams.Fonts).Count);
        AssertRejected(new([new([.. runs, new("c", new(Fonts: new(Ascii: "One more")))])]));
    }

    [Fact]
    public void ChecksCancellationWhileWritingTheFontCatalog()
    {
        using var cancellation = new CancellationTokenSource();
        using var fonts = new ForwardOnlyStream(cancellation.Cancel);
        using var dop = new ForwardOnlyStream();
        var document = new OcsWordDocument([new([new("text", new(Fonts: new(Ascii: "Latin")))])]);
        var output = OcsWordOutput.Discard with { Fonts = fonts, DocumentProperties = dop };

        Assert.Throws<OperationCanceledException>(() => OcsWordBinaryWriter.Write(document, output, cancellation.Token));
        Assert.Equal(4, fonts.Bytes.Length); // The header, before the first font record.
        Assert.Empty(dop.Bytes);
    }

    private static List<string> ReadFontNames(byte[] fonts)
    {
        var names = new List<string>();
        var count = U16(fonts, 0);
        Assert.Equal(0, U16(fonts, 2)); // No extra data.
        var offset = 4;
        for (var i = 0; i < count; i++)
        {
            var length = fonts[offset++];
            Assert.Equal(0, U16(fonts, offset + length - 2));
            names.Add(Encoding.Unicode.GetString(fonts, offset + 39, length - 41));
            offset += length;
        }
        Assert.Equal(fonts.Length, offset);
        return names;
    }
}
