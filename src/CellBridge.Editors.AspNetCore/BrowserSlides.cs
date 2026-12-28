using System.Globalization;
using System.Text.Json.Serialization;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Client;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserDeck(double Width, double Height, BrowserSlide[] Slides, bool ReadOnly = false,
    [property: JsonIgnore] BrowserImage[]? Pictures = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool SlideManagementReadOnly = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideThemePalette[]? ThemePalettes = null)
{
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string[]? Images { get; init; }
}
internal sealed record BrowserSlideThemePalette(string Id, string Name, string[] Colors);
internal sealed record BrowserSlide(uint SlideId, BrowserShape[] Shapes, bool HasUnsupportedContent,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Background = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideGradient? BackgroundGradient = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? SectionName = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideNotes? Notes = null,
    bool CanChangeLayout = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanRenameSection = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string[]? ThemeColors = null);
internal sealed record BrowserSlideNotes(string Text,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool ReadOnly = false);
internal sealed record BrowserShape(int Id, double X, double Y, double Width, double Height, double FontSize,
    bool Bold, string? Color, BrowserSlideParagraph[] Paragraphs, int? Role,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideDrawing? Drawing = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideTextBox? TextBox = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideMatrix? GroupMatrix = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] uint[]? GroupPath = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideTable? Table = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideTransform? GroupTransform = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserWorkbookChart? Chart = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] int[]? ChartSeriesIds = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Placeholder = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideTransform? ChartTransform = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanEditLink = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Link = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideChartLabelEdits? ChartLabelEdits = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanAddText = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanEditTextBox = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideChartSeriesEdits? ChartSeriesEdits = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanDeleteChart = false);
internal sealed record BrowserSlideTransform(bool CanMove, bool CanResize);
internal sealed record BrowserSlideParagraph(string Text, bool ReadOnly,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideFormat? Format = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] bool? Mixed = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? FormatFingerprint = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string[]? MixedProperties = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Typeface = null);
internal sealed record BrowserSlideChange(int Slide, int Shape, int Paragraph, string Text,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideFormat? Format = null);
internal sealed record BrowserSlideFormat(
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] bool? Bold = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] bool? Italic = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    [property: JsonNumberHandling(JsonNumberHandling.Strict)] double? FontSize = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Color = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Align = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] bool? Underline = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? FontFamily = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] bool? Strike = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? List = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    [property: JsonNumberHandling(JsonNumberHandling.Strict)] double? CharacterSpacing = null);

internal static partial class BrowserSlides
{
    private const int Title = -1;
    private const int Body = -2;
    private const int MaxSlides = 256;
    private const int MaxChanges = 1_000;
    private const int MaxParagraphText = 32_767;
    private const int MaxParagraphBreaks = 256;
    private const int MaxSaveBreaks = 4_096;
    private const int MaxText = 2 * 1024 * 1024;
    private const int MaxShapes = 20_000;
    private const int MaxParagraphs = 20_000;
    private const double EmuPerPoint = 12_700;
    private const string TitleName = "CellBridge Title";
    private const string BodyName = "CellBridge Body";
    private static readonly OfficePackageLimits Limits = new()
    {
        MaxPackageBytes = 32 * 1024 * 1024,
        MaxExpandedBytes = 64 * 1024 * 1024,
        MaxPartBytes = 16 * 1024 * 1024,
        MaxEntries = 2_048,
        MaxXmlDepth = 64
    };

    internal static BrowserDeck Read(Stream input, BrowserMergeScope? scope = null) =>
        WithPackage(input, deck =>
        {
            if (scope is not null)
                deck.AppendMergeScope(scope);
            return deck.Project();
        }, projectSavedPackage: true);

    internal static MemoryStream Apply(Stream input, BrowserSlideChange[] changes) =>
        WithPackage(input, deck => deck.Apply(changes));

    // The endpoint projects the serialized candidate before committing it.
    internal static MemoryStream ApplyForSave(Stream input, BrowserSlideChange[] changes) =>
        WithPackage(input, deck => deck.Apply(changes, validateProjection: false));

    private static T WithPackage<T>(Stream input, Func<Deck, T> action, bool projectSavedPackage = false)
    {
        var inputPackage = RawOfficeZip.EditorInput.Read(input, Limits.MaxPackageBytes,
            "The presentation exceeds the browser's file size limit.", projectSavedPackage);
        var budget = new PackageMemoryBudget(Limits.MaxSessionBytes);
        budget.Charge(inputPackage.AllocatedBytes + inputPackage.BufferCapacity);
        try
        {
            using var zip = new RawOfficeZip(inputPackage, Limits, budget);
            var manifest = OfficePackageView.ReadManifest(zip, budget, Limits.MaxXmlDepth);
            using var view = OfficePackageView.Open(zip, budget, manifest);
            using var package = PresentationDocument.Open(view, new OpenSettings
            {
                MaxCharactersInPart = Limits.MaxPartBytes,
                MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.NoProcess, FileFormatVersions.Office2013)
            });
            if (package.DocumentType is not (PresentationDocumentType.Presentation or PresentationDocumentType.MacroEnabledPresentation) ||
                package.PresentationPart is not { } main)
                throw new InvalidDataException("Open a .pptx or .pptm presentation to use the browser editor.");
            var macroReadOnly = package.DocumentType == PresentationDocumentType.MacroEnabledPresentation &&
                OfficeMacroPackage.RequiresReadOnly(main, zip, budget, Limits.MaxXmlDepth, manifest);
            return action(new Deck(main, zip, budget, manifest, macroReadOnly));
        }
        catch (Exception error) when (error is not InvalidDataException && error is
            (XmlException or IOException or ArgumentException or InvalidOperationException or FormatException or
                OverflowException or NotSupportedException or OpenXmlPackageException))
        {
            throw new InvalidDataException("Open a valid, unencrypted .pptx or .pptm within the browser's package limits.", error);
        }
    }

    private static int? Number(XElement? element, string name) =>
        int.TryParse((string?)element?.Attribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value)
            ? value : null;

    private static uint Id(XElement? element) =>
        uint.TryParse((string?)element?.Attribute("id"), NumberStyles.None, CultureInfo.InvariantCulture, out var id)
            ? id : 0;

    private static bool IsOn(string? value) => value is "1" or "true" or "on";

    private static void VerifyTextCharacters(string text)
    {
        try
        {
            XmlConvert.VerifyXmlChars(text);
        }
        catch (XmlException)
        {
            throw new InvalidDataException("Remove unsupported control characters from the edited text.");
        }
    }

    private sealed partial class Deck
    {
        private readonly List<Slide> _slides = [];
        private readonly bool _locked;
        private readonly double _width;
        private readonly double _height;

        internal BrowserDeck Project()
        {
            using var fingerprint = new ParagraphFingerprint();
            var validSections = TryReadSlideSections(out var sections);
            var slides = ReadSlides(fingerprint, sections)!;
            var slideManagementReadOnly = !validSections || slides.Length == 0 && sections is { OnlySlideList: null };
            return new BrowserDeck(_width, _height, slides, _locked, _images.Count == 0 ? null : _images.ToArray(),
                slideManagementReadOnly, ReadThemePalettes());
        }

        private BrowserSlide[]? ReadSlides(ParagraphFingerprint? fingerprint, SlideSections? sections = null)
        {
            var remainingText = MaxText;
            var remainingShapes = MaxShapes;
            var remainingParagraphs = MaxParagraphs;
            _remainingArtwork = MaxArtwork;
            var result = fingerprint is null ? null : new BrowserSlide[_slides.Count];
            using var notes = result is null || result.Length == 0 ? null : OpenNotesPackage();
            for (var index = 0; index < _slides.Count; index++)
            {
                var slide = _slides[index];
                var shapes = result is null ? null : new List<BrowserShape>();
                var (background, gradient) = ReadBackground(slide, out var unsupported);
                ReadTree(slide.Tree, null);

                if (shapes is not null)
                {
                    if (HasVirtualShape(slide, Title))
                        shapes.Insert(0, VirtualShape(Title));
                    if (HasVirtualShape(slide, Body))
                        shapes.Add(VirtualShape(Body));
                    result![index] = new BrowserSlide(slide.Id, shapes.ToArray(), unsupported, background, gradient,
                        ReadSectionName(sections?.SlideReferences[index]), ReadSpeakerNotes(notes, slide.Id),
                        ReadLayoutChange(slide) is not null, CanRenameSlideSection(sections?.SlideReferences[index]),
                        ReadSlideThemeColors(slide));
                }

                void ReadTree(XElement tree, GroupFrame? parent)
                {
                    foreach (var element in ShapeElements(tree))
                    {
                        if (--remainingShapes < 0)
                            throw new InvalidDataException("The presentation exceeds the browser's shape limit.");
                        if (IsHidden(element))
                            continue;
                        if (element.Name == P + "grpSp")
                        {
                            if (ReadGroupFrame(slide, element, parent) is not { } group)
                            {
                                unsupported = true;
                                continue;
                            }
                            var properties = element.Element(P + "grpSpPr");
                            unsupported |= properties?.Element(A + "effectLst")?.HasElements == true ||
                                properties?.Element(A + "effectDag") is not null;
                            ReadTree(element, group);
                            continue;
                        }

                        var shape = ReadShape(slide, element, fingerprint, parent, ref remainingText,
                            ref remainingParagraphs, out var incomplete);
                        if (shape is not null)
                            shapes?.Add(shape);
                        unsupported |= incomplete;
                    }
                }
            }
            return result;
        }

        internal MemoryStream Apply(BrowserSlideChange[] changes, bool validateProjection = true)
        {
            if (changes is null || changes.Length > MaxChanges)
                throw new InvalidDataException("Send at most 1,000 paragraph changes per save.");
            if (changes.Length == 0)
                return _zip.UnchangedForEditor();
            if (_locked)
                throw new InvalidDataException("Open this protected or signed presentation in PowerPoint to edit it.");

            var remainingText = MaxText;
            var remainingBreaks = MaxSaveBreaks;
            var addresses = new HashSet<(int Slide, int Shape, int Paragraph)>();
            foreach (var change in changes)
            {
                if (change is null || change.Text is null || change.Text.Length > MaxParagraphText ||
                    (remainingText -= change.Text.Length) < 0 ||
                    !addresses.Add((change.Slide, change.Shape, change.Paragraph)))
                    throw new InvalidDataException("Send distinct paragraph changes within the browser's text limit.");

                ValidateFormat(change.Format);
                if (change.Shape == 0 && change.Slide == _slides.Count && change.Paragraph == 0 &&
                    change.Text.Length == 0 && change.Format is null)
                {
                    EditSlide(new BrowserSlideEdit("slideInsert", Math.Max(0, _slides.Count - 1)));
                    continue;
                }
                if (change.Slide < 0 || change.Slide >= _slides.Count || change.Paragraph < 0 || change.Shape == 0)
                    throw new InvalidDataException("Choose a slide and an editable paragraph.");

                VerifyTextCharacters(change.Text);
                var text = change.Text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
                var breaks = text.AsSpan().Count('\n');
                if (breaks > MaxParagraphBreaks || (remainingBreaks -= breaks) < 0)
                    throw new InvalidDataException("Use at most 256 line breaks per paragraph and 4,096 per save.");
                var slide = _slides[change.Slide];
                if (change.Shape is Title or Body && change.Paragraph == 0 && HasVirtualShape(slide, change.Shape))
                {
                    Materialize(slide, change.Shape, text, change.Format);
                    continue;
                }

                if (change.Shape < 1 || !slide.Shapes.TryGetValue((uint)change.Shape, out var shape) ||
                    EditableShapeLayout(slide, shape) is not { } formatting || shape.Element(P + "txBody") is not { } body ||
                    body.Elements(A + "p").ElementAtOrDefault(change.Paragraph) is not { } paragraph ||
                    !CanEditBody(shape, body) || !CanEditParagraph(paragraph, allowBreaks: true))
                    throw new InvalidDataException("Choose a slide and an editable paragraph.");

                var changed = ReplaceParagraphText(paragraph, text);
                if (ApplyFormat(paragraph, change.Format, body, formatting) || changed)
                    MarkChanged(slide.Path);
            }

            if (_changes.Count == 0)
                return _zip.UnchangedForEditor();
            if (validateProjection)
                ReadSlides(fingerprint: null);
            return _zip.RewriteForEditor(_changes, new HashSet<string>(), Limits, _budget);
        }

        private static string ValidateText(string text)
        {
            VerifyTextCharacters(text);
            if (text.Contains('\n') || text.Contains('\r'))
                throw new InvalidDataException("Use one line of text in each edited paragraph.");
            return text;
        }

        private static string PlaceholderName(int id) => id == Title ? TitleName : BodyName;

        private bool HasVirtualShape(Slide slide, int id)
        {
            if (HasExplicitSlideLayout(slide.Tree) || slide.BrowserPlaceholders.Contains(id))
                return false;
            return slide.BrowserPlaceholders.Count != 0 || !ShapeElements(slide.Tree).Any();
        }

        private BrowserShape VirtualShape(int id)
        {
            var bounds = PlaceholderBounds(id == Title);
            var size = id == Title ? 40 : 24;
            var bold = id == Title;
            return new BrowserShape(id, bounds.X, bounds.Y, bounds.Width, bounds.Height, size,
                bold, null, [new("", _locked, new(Bold: bold, Italic: false, FontSize: size, Align: "left"))], id);
        }

        private void Materialize(Slide slide, int id, string text, BrowserSlideFormat? format)
        {
            uint realId = 2;
            while (slide.Ids.Contains(realId))
                realId++;
            var placeholder = VirtualShape(id);
            var paragraph = new XElement(A + "p", new XElement(A + "r",
                new XElement(A + "rPr", new XAttribute("sz", (int)(placeholder.FontSize * 100)),
                    new XAttribute("b", placeholder.Bold ? "1" : "0")),
                new XElement(A + "t", "")));
            ReplaceParagraphText(paragraph, text);
            var body = new XElement(P + "txBody",
                new XElement(A + "bodyPr", new XAttribute("lIns", "0"), new XAttribute("tIns", "0"),
                    new XAttribute("rIns", "0"), new XAttribute("bIns", "0")),
                new XElement(A + "lstStyle"), paragraph);
            var shape = new XElement(P + "sp",
                new XElement(P + "nvSpPr",
                    new XElement(P + "cNvPr", new XAttribute("id", realId), new XAttribute("name", PlaceholderName(id))),
                    new XElement(P + "cNvSpPr", new XAttribute("txBox", "1")),
                    new XElement(P + "nvPr")),
                new XElement(P + "spPr",
                    new XElement(A + "xfrm",
                        new XElement(A + "off", Emu("x", placeholder.X), Emu("y", placeholder.Y)),
                        new XElement(A + "ext", Emu("cx", placeholder.Width), Emu("cy", placeholder.Height))),
                    new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))),
                body);
            if (format is not null)
                ApplyFormat(paragraph, format, body, ShapeLayout(slide, shape, grouped: false));
            if (slide.Tree.Element(P + "extLst") is { } extension)
                extension.AddBeforeSelf(shape);
            else
                slide.Tree.Add(shape);
            slide.Ids.Add(realId);
            slide.BrowserPlaceholders.Add(id);
            MarkChanged(slide.Path);
        }

        private static XAttribute Emu(string name, double value) => new(name, (long)Math.Round(value * EmuPerPoint));
    }
}
