using System.Buffers.Binary;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.FssHttpB.Tests;

public sealed class OcsWordBinaryReaderStylesTests
{
    [Theory]
    [InlineData(0)]
    [InlineData(0x0409)]
    public void ReadsGeneratedNormalDefaults(int language)
    {
        var defaults = new OcsWordDefaults("Arial", 24, 80, 160, 278, 2, (ushort)language);
        var (styles, fonts) = GenerateTables(defaults);

        Validate(styles, fonts, defaults);
    }

    [Fact]
    public void MergeCanToggleTheUndefinedStyleCacheBitButCannotChangeTheStyle()
    {
        var (styles, _) = GenerateTables(new());
        int normal = 4 + BinaryPrimitives.ReadUInt16LittleEndian(styles);
        var revised = (byte[])styles.Clone();
        revised[normal + 1] ^= 0x40;
        using var prior = new MemoryStream(styles);
        using var incoming = new MemoryStream(revised);
        OcsWordBinaryReader.ValidateStyleChanges(prior, incoming, default);
        revised[normal + 1] ^= 0x01;
        Assert.Throws<InvalidDataException>(() => OcsWordBinaryReader.ValidateStyleChanges(prior, incoming, default));
    }

    [Fact]
    public void AStyleSheetWithOnlyOneDefaultGroupIsTruncated()
    {
        var (styles, fonts) = GenerateTables(new());
        int normal = 2 + BinaryPrimitives.ReadUInt16LittleEndian(styles);
        byte[] truncated = [.. styles.AsSpan(0, normal - 4), .. styles.AsSpan(normal)];
        BinaryPrimitives.WriteUInt16LittleEndian(truncated, (ushort)(normal - 6));
        Assert.Throws<InvalidDataException>(() => Validate(truncated, fonts, new()));
    }

    [Fact]
    public void RejectsChangesToInheritedFormatting()
    {
        var defaults = new OcsWordDefaults("Aptos", 24, 80, 160, 278, 2, 0x0409);
        var (styles, fonts) = GenerateTables(defaults);
        OcsWordDefaults[] changed =
        [
            defaults with { FontName = "Arial" },
            defaults with { HalfPoints = 20 },
            defaults with { KernHalfPoints = 0 },
            defaults with { SpaceBefore = 0 },
            defaults with { SpaceAfter = 0 },
            defaults with { Line = 240 },
            defaults with { Language = 0x0406 }
        ];

        foreach (var other in changed)
            Assert.Throws<InvalidDataException>(() => Validate(styles, fonts, other));
    }

    [Fact]
    public void RejectsUnknownNormalFormattingAndInvalidFontIndices()
    {
        var defaults = new OcsWordDefaults();
        var (styles, fonts) = GenerateTables(defaults);
        int normal = 4 + BinaryPrimitives.ReadUInt16LittleEndian(styles);
        int papx = normal + 10 + 2 * ("Normal".Length + 2);
        int chpx = papx + 2 + BinaryPrimitives.ReadUInt16LittleEndian(styles.AsSpan(papx)) + 2;
        var unsupported = (byte[])styles.Clone();
        BinaryPrimitives.WriteUInt16LittleEndian(unsupported.AsSpan(chpx), 0x4845); // Baseline shift.
        Assert.Throws<InvalidDataException>(() => Validate(unsupported, fonts, defaults));

        var invalidFont = (byte[])styles.Clone();
        BinaryPrimitives.WriteUInt16LittleEndian(invalidFont.AsSpan(chpx + 10), 1); // ASCII font.
        Assert.Throws<InvalidDataException>(() => Validate(invalidFont, fonts, defaults));
    }

    [Fact]
    public void RejectsTruncatedStylesAndFonts()
    {
        var defaults = new OcsWordDefaults();
        var (styles, fonts) = GenerateTables(defaults);

        Assert.Throws<InvalidDataException>(() => Validate(styles[..^1], fonts, defaults));
        Assert.Throws<InvalidDataException>(() => Validate(styles, fonts[..^1], defaults));
    }

    [Fact]
    public void RejectsOversizedStyleTables()
    {
        var defaults = new OcsWordDefaults();
        var (styles, fonts) = GenerateTables(defaults);
        byte[] oversized = new byte[64 * 1024 + 1];

        Assert.Contains("exceeds the supported size",
            Assert.Throws<InvalidDataException>(() => Validate(oversized, fonts, defaults)).Message);
        Assert.Contains("exceeds the supported size",
            Assert.Throws<InvalidDataException>(() => Validate(styles, oversized, defaults)).Message);
    }

    private static void Validate(byte[] styles, byte[] fonts, OcsWordDefaults defaults)
    {
        using var stylesheet = new MemoryStream(styles);
        using var fontTable = new MemoryStream(fonts);
        OcsWordBinaryReader.ValidateStyles(stylesheet, fontTable, defaults, CancellationToken.None);
    }

    private static (byte[] Styles, byte[] Fonts) GenerateTables(OcsWordDefaults defaults)
    {
        var document = new OcsWordDocument([new([new("Word")])]) { Defaults = defaults };
        using var styles = new MemoryStream();
        using var fonts = new MemoryStream();
        OcsWordBinaryWriter.Write(document, OcsWordOutput.Discard with { Styles = styles, Fonts = fonts },
            CancellationToken.None);
        return (styles.ToArray(), fonts.ToArray());
    }
}
