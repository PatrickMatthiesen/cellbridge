namespace CellBridge.FssHttpB.OfficeCollaboration;

// Only document content represented by both the Word binary stream and
// WordprocessingML belongs here. The package owns the rest of the document.
internal sealed record OcsWordDocument(OcsWordParagraph[] Paragraphs)
{
    internal uint DocumentId { get; init; }
    internal OcsWordDefaults Defaults { get; init; } = new();
    internal OcsWordSection Section { get; init; } = new();
    internal const int MaxCharacters = 256 * 1024;
    internal const int MaxParagraphs = 8192;
    internal const int MaxRuns = 32768;
    internal const int MaxRunCharacters = 8192;
    internal const int MaxStreamBytes = 1024 * 1024;
}

// Normal style inheritance is shared by the whole story. Direct run formatting
// stays separate, so editing one word does not flatten inherited formatting.
internal sealed record OcsWordDefaults(string FontName = "Times New Roman", int HalfPoints = 20,
    int SpaceBefore = 0, int SpaceAfter = 0, int Line = 240, int KernHalfPoints = 0,
    ushort Language = 0, int CompatibilityMode = 0);

// Section geometry is in twips. These defaults apply when a document has no
// explicit page setup. Native documents normally specify their dimensions.
internal sealed record OcsWordSection(int Width = 12240, int Height = 15840, bool Landscape = false,
    int Top = 1440, int Right = 1440, int Bottom = 1440, int Left = 1440, int Header = 720, int Footer = 720,
    int Gutter = 0, int ColumnSpace = 720, int LinePitch = 360);

internal sealed record OcsWordOutput(Stream Body, Stream Table, Stream Styles, Stream Fonts,
    Stream DocumentProperties, Stream Paragraphs)
{
    internal static OcsWordOutput Discard { get; } =
        new(Stream.Null, Stream.Null, Stream.Null, Stream.Null, Stream.Null, Stream.Null);
}

internal enum OcsWordAlignment { Left, Center, Right, Justify }

internal sealed record OcsWordParagraph(OcsWordRun[] Runs, OcsWordStyle Mark = default,
    OcsWordAlignment Alignment = OcsWordAlignment.Left)
{
    internal uint ParagraphId { get; init; }
    internal uint TextId { get; init; }
}

internal sealed record OcsWordRun(string Text, OcsWordStyle Style = default);

// A direct font override is script-specific. An omitted face inherits from Normal.
internal sealed record OcsWordFonts(string? Ascii = null, string? HighAnsi = null,
    string? EastAsia = null, string? ComplexScript = null, OcsWordFontHint Hint = OcsWordFontHint.Default);

internal enum OcsWordFontHint : byte { Default, EastAsia, ComplexScript }

internal readonly record struct OcsWordStyle(bool Bold = false, bool Italic = false,
    bool Underline = false, bool Strike = false, int? HalfPoints = null, uint? ColorRgb = null,
    OcsWordFonts? Fonts = null);
