namespace CellBridge.FssHttpB.OfficeCollaboration;

internal static partial class OcsWordBinaryWriter
{
    private const int FixedStyleCount = 15;
    private const string NormalStyleName = "Normal";
    private const int StyleHeaderLength = 18 + 2 + 2 + 4 + 8; // Stshif, ftcBi, one LSD, and empty StshiB.
    private const int StyleBaseLength = 10;
    private const int NormalPapxLength = 2 + 6 + 4 + 4; // istd, LSPD Prl, and two spacing Prls.
    private const int CharacterPrlLength = 2 + 2;

    private static void ValidateDefaults(OcsWordDefaults defaults)
    {
        if (defaults is null)
            throw new InvalidDataException("The Word document defaults are missing.");
        if (defaults.HalfPoints is < 2 or > 1638 || defaults.KernHalfPoints is < 0 or > 1638)
            throw new InvalidDataException("The Word default font size or kerning threshold is out of range.");
        if (defaults.SpaceBefore is < 0 or > 31680 || defaults.SpaceAfter is < 0 or > 31680 ||
            defaults.Line is < 1 or > 31680)
            throw new InvalidDataException("The Word default paragraph spacing is out of range.");
        if (defaults.CompatibilityMode is not (0 or 11 or 12 or 14 or 15))
            throw new InvalidDataException("Unsupported Word compatibility mode.");
    }

    private static int StylesheetLength(OcsWordDefaults defaults) =>
        2 + StyleHeaderLength + FixedStyleCount * 2 + NormalStyleLength(defaults);

    private static int NormalStyleLength(OcsWordDefaults defaults) =>
        StyleBaseLength + 2 * (NormalStyleName.Length + 2) + 2 + NormalPapxLength + 2 + NormalChpxLength(defaults);

    private static int NormalChpxLength(OcsWordDefaults defaults) =>
        (defaults.Language == 0 ? 7 : 9) * CharacterPrlLength;

    private static void WriteStylesheet(BinaryWriter writer, OcsWordDefaults defaults)
    {
        writer.Write((ushort)StyleHeaderLength); // LPStshi.cbStshi
        writer.Write((ushort)FixedStyleCount); // Stshif.cstd
        writer.Write((ushort)StyleBaseLength); // cbSTDBaseInFile
        writer.Write((ushort)1); // fStdStylenamesWritten
        writer.Write((ushort)1); // stiMaxWhenSaved: Normal is the only defined built-in style.
        writer.Write((ushort)FixedStyleCount); // istdMaxFixedWhenSaved
        writer.Write((ushort)0); // nVerBuiltInNamesWhenSaved
        writer.Write(0); // ftcAsci and ftcFE: font index zero.
        writer.Write(0); // ftcOther and ftcBi: font index zero.
        writer.Write((ushort)4); // StshiLsd.cbLSD
        writer.Write(0); // One default latent style record.
        // Word reads both lengths in OCSB2. Omitting the second lets the
        // Normal style record supply unintended paragraph defaults.
        writer.Write(0); // StshiB default character properties.
        writer.Write(0); // StshiB default paragraph properties.

        var normalLength = (ushort)NormalStyleLength(defaults);
        writer.Write(normalLength); // LPStd.cbStd
        writer.Write((ushort)0); // StdfBase.sti: Normal.
        writer.Write((ushort)0xFFF1); // Paragraph style with no parent.
        writer.Write((ushort)2); // Two UPXs. New paragraphs use Normal.
        writer.Write(normalLength); // bchUpe
        writer.Write((ushort)0); // grfstd
        writer.Write((ushort)NormalStyleName.Length);
        writer.Write(NormalStyleName.AsSpan());
        writer.Write((ushort)0); // Xstz terminator.
        WriteNormalParagraphProperties(writer, defaults);
        WriteNormalCharacterProperties(writer, defaults);
        WriteZeros(writer.BaseStream, (FixedStyleCount - 1) * sizeof(ushort));
    }

    private static void WriteNormalParagraphProperties(BinaryWriter writer, OcsWordDefaults defaults)
    {
        writer.Write((ushort)NormalPapxLength); // LPUpxPapx.cbUpx
        writer.Write((ushort)0); // UpxPapx.istd: Normal.
        writer.Write((ushort)0x6412); // sprmPDyaLine
        writer.Write((ushort)defaults.Line); // LSPD.dyaLine
        writer.Write((ushort)1); // LSPD.fMultLinespace: dyaLine is in 240ths of a line.
        WriteShortProperty(writer, 0xA413, defaults.SpaceBefore); // sprmPDyaBefore
        WriteShortProperty(writer, 0xA414, defaults.SpaceAfter); // sprmPDyaAfter
    }

    private static void WriteNormalCharacterProperties(BinaryWriter writer, OcsWordDefaults defaults)
    {
        writer.Write((ushort)NormalChpxLength(defaults)); // LPUpxChpx.cbUpx
        WriteShortProperty(writer, 0x4A43, defaults.HalfPoints); // sprmCHps
        WriteShortProperty(writer, 0x484B, defaults.KernHalfPoints); // sprmCHpsKern
        WriteShortProperty(writer, 0x4A4F, 0); // sprmCRgFtc0
        WriteShortProperty(writer, 0x4A50, 0); // sprmCRgFtc1
        WriteShortProperty(writer, 0x4A51, 0); // sprmCRgFtc2
        WriteShortProperty(writer, 0x4A5E, 0); // sprmCFtcBi
        WriteShortProperty(writer, 0x4A61, defaults.HalfPoints); // sprmCHpsBi
        if (defaults.Language != 0)
        {
            WriteShortProperty(writer, 0x486D, defaults.Language); // sprmCRgLid0_80
            WriteShortProperty(writer, 0x4873, defaults.Language); // sprmCRgLid0
        }
    }

    private static void WriteShortProperty(BinaryWriter writer, ushort sprm, int operand)
    {
        writer.Write(sprm);
        writer.Write((ushort)operand);
    }
}
