using System.Globalization;
using System.Text;
using System.Text.Json.Serialization;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Word;

internal sealed record WordParagraphProjection(int? Source, string Style, string Align, WordRunProjection[] Runs, bool ReadOnly = false,
    string? List = null, WordProjectionRestriction? Restriction = null, double? LineSpacing = null,
    string? LineRule = null, int? LineTwips = null, WordParagraphSettings? Settings = null,
    WordParagraphSettingLocks SettingLocks = WordParagraphSettingLocks.None, int? SplitFrom = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] WordNoteAnchorProjection[]? NoteAnchors = null);
internal sealed record WordRunProjection(string Text, bool Bold = false, bool Italic = false, bool Underline = false, bool Strike = false,
    string? Font = null, double? Size = null, string? Color = null, int? SourceRun = null, string? Highlight = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Link = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? VerticalAlign = null);
internal enum WordProjectionRestriction { Table, UnsupportedRevisions, UnsupportedContent, TrackedChanges, Comments }

internal static partial class WordEditingPackage
{
    private const string Transitional = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string Strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    private const string ContentTypesPath = "[Content_Types].xml";
    private const string RootRelationshipsPath = "_rels/.rels";
    private const string StylesContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";
    private const int MaxParagraphs = 10_000;
    private const int MaxRuns = 50_000;
    private const int MaxText = 2 * 1024 * 1024;
    private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
    private static readonly XNamespace MarkupCompatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private const string ProjectionPackageError = "Open a valid, unencrypted .docx within the browser's package limits.";
    private const string ReviewPackageError = "Open a valid, unencrypted .docx within the Word review package limits.";
    private static readonly OfficePackageLimits ProjectionLimits = new()
    {
        MaxPackageBytes = 32 * 1024 * 1024,
        MaxExpandedBytes = 64 * 1024 * 1024,
        MaxPartBytes = 8 * 1024 * 1024,
        MaxEntries = 2_048,
        MaxXmlDepth = 64
    };
    private static readonly OfficePackageLimits ReviewLimits = new()
    {
        MaxPartBytes = 32 * 1024 * 1024,
        MaxEntries = 8_192
    };

    private static readonly string[] ParagraphPropertyOrder =
    [
        "pStyle", "keepNext", "keepLines", "pageBreakBefore", "widowControl", "numPr", "suppressLineNumbers",
        "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct",
        "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
        "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "rPr"
    ];
    private static readonly HashSet<string> ParagraphProperties = new(ParagraphPropertyOrder, StringComparer.Ordinal);

    private static readonly HashSet<string> RangeStarts = new(StringComparer.Ordinal)
    {
        "bookmark", "commentRange", "moveFromRange", "moveToRange", "customXmlInsRange", "customXmlDelRange",
        "customXmlMoveFromRange", "customXmlMoveToRange"
    };

    internal static WordParagraphProjection[] Read(Stream input) =>
        WithProjectionDocument(input, static document => document.Read(), LayoutMode.Paragraph, projectSavedPackage: true);

    internal static MemoryStream Apply(Stream input, WordParagraphProjection[] paragraphs) =>
        WithProjectionDocument(input, document => document.Apply(paragraphs), LayoutMode.Paragraph);

    private enum LayoutMode { None, Display, ObjectEdit, PictureInsert, NoteEdit, Paragraph }

    private static T WithProjectionDocument<T>(Stream input, Func<Document, T> action,
        LayoutMode layout = LayoutMode.None, bool projectSavedPackage = false)
    {
        var package = RawOfficeZip.EditorInput.Read(input, ProjectionLimits.MaxPackageBytes,
            "The Word document exceeds the browser's file size limit.", projectSavedPackage);
        return WithDocument(package.Bytes, ProjectionLimits, MaxParagraphs, ProjectionPackageError,
            action, package.BufferCapacity, layout, package);
    }

    private static T WithDocument<T>(byte[] bytes, OfficePackageLimits limits, int maxBlocks, string packageError,
        Func<Document, T> action, int inputBufferCapacity = 0, LayoutMode layout = LayoutMode.None,
        RawOfficeZip.EditorInput? editorInput = null)
    {
        if (bytes.LongLength > limits.MaxPackageBytes)
            throw new InvalidDataException(packageError);
        var budget = new PackageMemoryBudget(limits.MaxSessionBytes);
        budget.Charge(bytes.LongLength + inputBufferCapacity);
        using var zip = PackageOperation(() => editorInput is null
            ? new RawOfficeZip(bytes, limits.MaxExpandedBytes, budget, limits.MaxPartBytes, limits.MaxEntries)
            : new RawOfficeZip(editorInput, limits, budget), packageError);
        var document = PackageOperation(() => new Document(bytes, zip, budget, limits, maxBlocks, packageError, layout), packageError);
        return action(document);
    }

    private static T PackageOperation<T>(Func<T> action, string message)
    {
        try
        {
            return action();
        }
        catch (Exception error) when (error is InvalidDataException or IOException or XmlException or ArgumentException or
            InvalidOperationException or FormatException or OverflowException or NotSupportedException or OpenXmlPackageException)
        {
            throw new InvalidDataException(message);
        }
    }

    private static bool IsStyle(string? value) => value is "normal" or "heading1" or "heading2" or "heading3" or "quote";

    private static string? KnownStyle(string? value) => value?.ToLowerInvariant() switch
    {
        "normal" => "normal",
        "heading1" or "heading 1" => "heading1",
        "heading2" or "heading 2" => "heading2",
        "heading3" or "heading 3" => "heading3",
        "quote" => "quote",
        _ => null
    };

    private static string? ProjectionAlignment(string? value) => value switch
    {
        "left" or "start" => "left",
        "center" => "center",
        "right" or "end" => "right",
        "both" => "justify",
        _ => null
    };

    private static bool IsOn(string? value) => value is null or "1" or "true" or "on";

    private static bool IsOff(string? value) => value is "0" or "false" or "off";

    private static string NormalizeLineBreaks(string text) =>
        text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');

    private static void CountRun(WordRunProjection run, ref int remainingRuns, ref int remainingText)
    {
        remainingText -= run.Text.Length + (run.Link?.Length ?? 0);
        if (--remainingRuns < 0 || remainingText < 0)
            throw new InvalidDataException("The document exceeds the browser's text or formatting limit.");
    }

    private sealed partial class Document
    {
        private readonly RawOfficeZip _zip;
        private readonly PackageMemoryBudget _budget;
        private readonly OfficePackageLimits _limits;
        private readonly string _packageError;
        private readonly XDocument _types;
        private readonly string _documentPath;
        private readonly XDocument _document;
        private readonly XElement _body;
        private readonly XElement? _section;
        private readonly XElement[] _blocks;
        private readonly XNamespace _word;
        private readonly bool _locked;
        private readonly bool _trackChanges;
        private string? _stylesPath;
        private XDocument? _styles;
        private readonly Dictionary<string, XElement> _stylesById = new(StringComparer.Ordinal);
        private readonly Dictionary<string, string> _idsByStyle = new(StringComparer.Ordinal);
        private readonly HashSet<string> _stylesWithHiddenFormatting = new(StringComparer.Ordinal);
        private readonly Dictionary<(string Id, string Type, bool AllowImplicitCharacterBase), bool> _displayableStyles = new();
        private readonly Dictionary<string, StyleInheritance> _styleInheritance = new(StringComparer.Ordinal);
        private readonly Dictionary<string, XDocument> _changes = new(StringComparer.OrdinalIgnoreCase);
        private string? _defaultStyleId;
        private string? _defaultCharacterStyleId;
        private string? _defaultTableStyleId;
        private bool _displayableDefaults = true;
        private BlockRange[]? _blockRanges;

        internal Document(byte[] bytes, RawOfficeZip zip, PackageMemoryBudget budget, OfficePackageLimits limits,
            int maxBlocks, string packageError, LayoutMode layout)
        {
            _zip = zip;
            _budget = budget;
            _limits = limits;
            _packageError = packageError;
            _types = ReadXml(ContentTypesPath, ContentTypes + "Types");
            var rootRelationships = ReadXml(RootRelationshipsPath, Relationships + "Relationships");
            using var stream = new MemoryStream(bytes, writable: false);
            using var package = WordprocessingDocument.Open(stream, false, new OpenSettings
            {
                MaxCharactersInPart = limits.MaxPartBytes,
                MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.NoProcess, FileFormatVersions.Office2013)
            });
            if (package.DocumentType != WordprocessingDocumentType.Document || package.MainDocumentPart is not { } main)
                throw new InvalidDataException();

            _documentPath = PartPath(main);
            _document = _zip.ReadXml(_documentPath, budget, limits.MaxXmlDepth);
            _word = _document.Root?.Name.Namespace ?? XNamespace.None;
            if (_word.NamespaceName is not (Transitional or Strict) || _document.Root?.Name != W("document") ||
                _document.Root.Elements(W("body")).SingleOrDefault() is not { } body)
                throw new InvalidDataException();
            _body = body;
            _section = body.Elements(W("sectPr")).SingleOrDefault();
            if (_section?.ElementsAfterSelf().Any() == true)
                throw new InvalidDataException();
            _blocks = body.Elements().Where(block => block != _section).Take(maxBlocks + 1).ToArray();
            if (_blocks.Length > maxBlocks)
                throw new InvalidDataException();
            LoadNumbering(main.NumberingDefinitionsPart);

            _locked = _zip.ContainsPathPrefix("_xmlsignatures/") || rootRelationships.Root!.Elements().Any(relationship =>
                ((string?)relationship.Attribute("Type"))?.StartsWith(Relationships.NamespaceName + "/digital-signature/",
                    StringComparison.Ordinal) == true) || _types.Root!.Elements().Any(type =>
                ((string?)type.Attribute("ContentType"))?.Contains("digital-signature", StringComparison.OrdinalIgnoreCase) == true);
            var settings = main.DocumentSettingsPart is { } settingsPart
                ? ReadXml(PartPath(settingsPart), W("settings")).Root! : null;
            if (settings is not null)
            {
                _locked |= settings.Descendants().Any(setting => setting.Name == W("writeProtection") ||
                    setting.Name == W("documentProtection") && !IsOff((string?)setting.Attribute(W("enforcement"))));
                _trackChanges = settings.Descendants().Any(setting =>
                    setting.Name == W("trackRevisions") && !IsOff(AttributeValue(setting)));
                _specialPageSettings = settings.Descendants().Any(IsSpecialPageSetting);
                _evenAndOddHeaders = settings.Descendants(W("evenAndOddHeaders")).Take(2).ToArray() switch
                {
                    [] => false,
                    [var setting] => !IsInactivePageStoryToggle(setting),
                    _ => true
                };
            }
            if (main.StyleDefinitionsPart is { } stylesPart)
            {
                _stylesPath = PartPath(stylesPart);
                _styles = ReadXml(_stylesPath, W("styles"));
                _hasStylesWithEffects = main.StylesWithEffectsPart is not null;
                _displayableDefaults = !HasHiddenFormatting(_styles.Root!.Element(W("docDefaults")));
                IndexStyles();
            }
            LoadComments(main);
            if (layout == LayoutMode.PictureInsert)
                IndexPictureStoryPaths(package);
            if (layout is LayoutMode.Display or LayoutMode.ObjectEdit)
                IndexPictures(main, includeDataUrls: layout == LayoutMode.Display);
            if (layout is LayoutMode.Display or LayoutMode.NoteEdit ||
                layout == LayoutMode.Paragraph && (main.FootnotesPart is not null || main.EndnotesPart is not null))
                IndexNotes(main, settings);
            if (layout == LayoutMode.Display)
            {
                IndexCharts(main);
                IndexPageParts(main);
                IndexReferences();
            }
        }

        private XName W(string name) => _word + name;

        private static string PartPath(OpenXmlPart part) => part.Uri.OriginalString.TrimStart('/');

        private string? AttributeValue(XElement? element) => (string?)element?.Attribute(W("val"));

        private XDocument ReadXml(string path, XName root)
        {
            var xml = _zip.ReadXml(path, _budget, _limits.MaxXmlDepth);
            return xml.Root?.Name == root ? xml : throw new InvalidDataException();
        }

        internal WordParagraphProjection[] Read() => Project();

        private WordParagraphProjection[] Project(bool[]? restrictedGaps = null, WordBlockLayout[]? layouts = null,
            ParagraphReuse? reuse = null)
        {
            var paragraphs = new WordParagraphProjection[_blocks.Length];
            var remainingRuns = MaxRuns;
            var remainingText = MaxText;
            var ranges = BlockRanges;
            var tableBudget = new TableLayoutBudget();
            for (var index = 0; index < _blocks.Length; index++)
            {
                var range = ranges[index];
                if (restrictedGaps is not null)
                    restrictedGaps[index + 1] = range.ContinuesRange;
                string? display = null;
                var paragraph = paragraphs[index] = range.Isolated && reuse?.At(index, _blocks[index]) is { } previous
                    ? previous : ProjectBlock(index, range, out display);
                if (layouts is not null)
                {
                    var block = _blocks[index];
                    var blockLayout = ReadBlockLayout(block, paragraph, range.Isolated, display, ref tableBudget);
                    layouts[index] = CanInsertNote(index, block, paragraph, blockLayout.Footnotes)
                        ? blockLayout with { CanInsertNote = true } : blockLayout;
                }
                foreach (var run in paragraph.Runs)
                    CountRun(run, ref remainingRuns, ref remainingText);
            }
            if (layouts is not null)
                ResolveBookmarkLinks(layouts, paragraphs);
            return paragraphs;
        }

        private WordParagraphProjection ProjectBlock(int index, BlockRange range, out string? display)
        {
            var block = _blocks[index];
            var paragraph = range.Isolated && block.Name == W("p")
                ? ReadParagraph(index, block) ?? ReadParagraphWithNoteAnchors(index, block) ?? ReviewParagraph(index, block) : null;
            display = paragraph is null && range.CanDisplay ? ReadDisplayText(block) : null;
            return paragraph ?? ReadOnlyBlock(index, block, display);
        }

        private readonly record struct BlockRange(bool Isolated, bool CanDisplay, bool ContinuesRange, bool ContinuesPermission);

        private BlockRange[] BlockRanges => _blockRanges ??= ScanBlockRanges(_blocks.Length);

        private BlockRange[] ScanBlockRanges(int count)
        {
            // These are the boundaries in the original body. Consumers run before edits mutate range markup.
            var result = new BlockRange[count];
            var ranges = new HashSet<(string Kind, string Id)>();
            var fieldDepth = 0;
            var deletionRanges = 0;
            var permissions = 0;
            for (var index = 0; index < count; index++)
            {
                var inRange = fieldDepth != 0 || ranges.Count != 0;
                var uncertainDisplay = fieldDepth != 0 || deletionRanges != 0;
                UpdateRanges(_blocks[index], ref fieldDepth, ref deletionRanges, ref permissions, ranges);
                var continuesRange = fieldDepth != 0 || ranges.Count != 0;
                result[index] = new(!inRange && !continuesRange, !uncertainDisplay && fieldDepth == 0 && deletionRanges == 0,
                    continuesRange, permissions != 0);
            }
            return result;
        }

        private static bool IsDeletionRange(string kind) =>
            kind is "moveFromRange" or "customXmlDelRange" or "customXmlMoveFromRange";

        private WordParagraphProjection ReadOnlyBlock(int index, XElement block, string? display)
        {
            var restriction = block.Name == W("tbl")
                ? WordProjectionRestriction.Table
                : block.Descendants().Any(node => node.Name.Namespace == _word &&
                    node.Name.LocalName is "ins" or "del" or "moveFrom" or "moveTo")
                    ? WordProjectionRestriction.UnsupportedRevisions
                    : WordProjectionRestriction.UnsupportedContent;
            // Unsupported content can retain its place in the outline.
            var style = "normal";
            if (!string.IsNullOrWhiteSpace(display) && block.Name == W("p") &&
                block.Element(W("pPr")) is { } properties && HasPlainParagraphProperties(block, properties))
            {
                var kind = ReadStyleKind(ParagraphStyleId(properties));
                if (kind is "heading1" or "heading2" or "heading3")
                    style = kind;
            }
            return new WordParagraphProjection(index, style, "left",
                [new WordRunProjection(display ?? (block.Name == W("tbl") ? "Table" : "Word content"))],
                ReadOnly: true, Restriction: restriction);
        }

        private string? ReadDisplayText(XElement block)
        {
            if (!_displayableDefaults || !StyleAllowsDisplay(_defaultCharacterStyleId, "character") ||
                block.Name != W("p") && block.Name != W("tbl") ||
                block.Name == W("tbl") && !PropertiesAllowDisplay(block, "tblPr", "tblStyle", _defaultTableStyleId, "table") ||
                block.Descendants().Any(IsDeletionRangeStart))
                return null;

            var text = new StringBuilder();
            var fields = new Stack<bool>();
            // An unsupported container may carry field markers that affect adjacent runs.
            var remainingFieldMarkers = block.Descendants(W("fldChar")).Count(marker =>
                !marker.Ancestors().Any(IsExcludedDisplayContent));
            if (!AppendDisplayBlock(block, text, fields, ref remainingFieldMarkers, showText: true) ||
                fields.Count != 0 || remainingFieldMarkers != 0)
                return null;
            var display = text.ToString();
            return block.Name != W("tbl") && string.IsNullOrWhiteSpace(display) &&
                !block.Elements(W("r")).Elements().Any(IsNoteReference) &&
                !display.Contains('\f') && !display.Contains('\v') ? null : display;
        }

        private bool IsDeletionRangeStart(XElement element) => element.Name.Namespace == _word &&
            element.Name.LocalName.EndsWith("Start", StringComparison.Ordinal) &&
            IsDeletionRange(element.Name.LocalName[..^5]) &&
            !element.Ancestors().Any(IsExcludedDisplayContent);

        private bool IsExcludedDisplayContent(XElement element) => element.Name.Namespace == _word &&
            (element.Name.LocalName is "del" or "moveFrom" or "drawing" or "pict" or "object" or "txbxContent" or "sdtPr" ||
             element.Name == W("tr") && element.Element(W("trPr"))?.Element(W("del")) is not null ||
             element.Name == W("tc") && element.Element(W("tcPr"))?.Element(W("cellDel")) is not null);

        private bool AppendDisplayBlock(XElement block, StringBuilder text, Stack<bool> fields,
            ref int remainingFieldMarkers, bool showText, int depth = 1)
        {
            if (block.Name == W("p"))
                return AppendDisplayParagraph(block, text, fields, ref remainingFieldMarkers,
                    showText && ParagraphAllowsDisplay(block));

            if (depth > 32)
                return false;

            showText &= PropertiesAllowDisplay(block, "tblPr", "tblStyle", _defaultTableStyleId, "table");
            var firstRow = true;
            foreach (var row in block.Elements(W("tr")).Where(row => !IsExcludedDisplayContent(row)))
            {
                if (showText && !firstRow)
                    text.Append('\n');
                firstRow = false;
                var firstCell = true;
                foreach (var cell in row.Elements(W("tc")).Where(cell => !IsExcludedDisplayContent(cell)))
                {
                    if (showText && !firstCell)
                        text.Append('\t');
                    firstCell = false;
                    var firstBlock = true;
                    foreach (var child in TableCellBlocks(cell))
                    {
                        if (showText && !firstBlock)
                            text.Append('\n');
                        firstBlock = false;
                        if (!AppendDisplayBlock(child, text, fields, ref remainingFieldMarkers, showText, depth + 1))
                            return false;
                    }
                }
            }
            return true;
        }

        private bool AppendDisplayParagraph(XElement paragraph, StringBuilder text, Stack<bool> fields,
            ref int remainingFieldMarkers, bool showText)
        {
            foreach (var run in DisplayRuns(paragraph))
            {
                var showRun = showText && PropertiesAllowDisplay(run, "rPr", "rStyle", null, "character",
                    allowImplicitCharacterBase: true);
                foreach (var element in run.Elements())
                {
                    if (element.Name == W("fldChar"))
                    {
                        remainingFieldMarkers--;
                        if (!UpdateDisplayField(element, fields))
                            return false;
                    }
                    else if (showRun && !fields.Contains(false))
                    {
                        if (element.Name == W("t") && element.Nodes().All(node => node is XText))
                            text.Append(element.Value);
                        else if (element.Name == W("tab") || element.Name == W("ptab"))
                            text.Append('\t');
                        else if (element.Name == W("br") || element.Name == W("cr"))
                            text.Append('\n');
                    }
                }
            }
            return true;
        }

        private IEnumerable<XElement> DisplayRuns(XElement container)
        {
            // Only descend into inline containers that belong to the paragraph's text.
            foreach (var child in container.Elements())
            {
                if (child.Name.Namespace != _word)
                    continue;
                if (child.Name == W("r"))
                    yield return child;
                else if (child.Name.LocalName is "hyperlink" or "ins" or "moveTo" or "smartTag" or "customXml" or "fldSimple")
                {
                    foreach (var run in DisplayRuns(child))
                        yield return run;
                }
                else if (child.Name == W("sdt") && child.Element(W("sdtContent")) is { } content)
                {
                    foreach (var run in DisplayRuns(content))
                        yield return run;
                }
            }
        }

        private bool UpdateDisplayField(XElement marker, Stack<bool> fields)
        {
            switch ((string?)marker.Attribute(W("fldCharType")))
            {
                case "begin" when fields.Count < _limits.MaxXmlDepth:
                    fields.Push(false);
                    return true;
                case "separate" when fields.TryPeek(out var inResult) && !inResult:
                    fields.Pop();
                    fields.Push(true);
                    return true;
                case "end":
                    return fields.TryPop(out _);
                default:
                    return false;
            }
        }

        private bool ParagraphAllowsDisplay(XElement paragraph) =>
            PropertiesAllowDisplay(paragraph, "pPr", "pStyle", _defaultStyleId, "paragraph");

        private bool PropertiesAllowDisplay(XElement element, string propertiesName, string styleName,
            string? defaultStyleId, string styleType, bool allowImplicitCharacterBase = false)
        {
            var properties = element.Element(W(propertiesName));
            if (properties is null)
                return StyleAllowsDisplay(defaultStyleId, styleType);
            if (element.Elements(W(propertiesName)).Skip(1).Any() || HasHiddenFormatting(properties) ||
                properties.Elements(W(styleName)).Skip(1).Any())
                return false;
            var style = properties.Element(W(styleName));
            return style is null ? StyleAllowsDisplay(defaultStyleId, styleType)
                : AttributeValue(style) is { Length: > 0 } id && StyleAllowsDisplay(id, styleType, allowImplicitCharacterBase);
        }

        private bool HasHiddenFormatting(XElement? properties) => properties?.Descendants().Any(element =>
            element.Name == MarkupCompatibility + "AlternateContent" ||
            element.Name.Namespace == _word && element.Name.LocalName is "vanish" or "webHidden" or "specVanish" &&
            !IsOff(AttributeValue(element))) == true;

        private bool StyleAllowsDisplay(string? id, string type, bool allowImplicitCharacterBase = false)
        {
            if (id is null)
                return true;
            var key = (id, type, allowImplicitCharacterBase);
            if (_displayableStyles.TryGetValue(key, out var displayable))
                return displayable;

            var current = id;
            for (var depth = 0; ; depth++)
            {
                if (depth == 32 || !_stylesById.TryGetValue(current, out var style) ||
                    (string?)style.Attribute(W("type")) != type || _stylesWithHiddenFormatting.Contains(current) ||
                    style.Elements(W("basedOn")).Skip(1).Any())
                    return _displayableStyles[key] = false;
                var parent = style.Element(W("basedOn"));
                if (parent is null)
                    break;
                if (AttributeValue(parent) is not { Length: > 0 } parentId)
                    return _displayableStyles[key] = false;
                // Some producers omit this built-in base when it would contribute no formatting.
                if (allowImplicitCharacterBase && type == "character" && parentId == "DefaultParagraphFont" &&
                    !_stylesById.ContainsKey(parentId) && IsSimpleValue(parent) && _displayableDefaults &&
                    StyleAllowsDisplay(_defaultCharacterStyleId, "character"))
                    break;
                current = parentId;
            }
            return _displayableStyles[key] = true;
        }

        private void UpdateRanges(XElement block, ref int fieldDepth, ref int deletionRanges, ref int permissions,
            HashSet<(string Kind, string Id)> ranges)
        {
            // Fields and annotation ranges can start in one body block and end in another.
            foreach (var node in block.DescendantsAndSelf())
            {
                if (node.Name.Namespace != _word)
                    continue;
                if (node.Name == W("fldChar"))
                {
                    switch ((string?)node.Attribute(W("fldCharType")))
                    {
                        case "begin": fieldDepth++; break;
                        case "end" when fieldDepth > 0: fieldDepth--; break;
                    }
                }

                var name = node.Name.LocalName;
                var starts = name.EndsWith("Start", StringComparison.Ordinal);
                if (!starts && !name.EndsWith("End", StringComparison.Ordinal))
                    continue;
                if ((string?)node.Attribute(W("id")) is not { } id)
                    continue;
                var kind = starts ? name[..^5] : name[..^3];
                if (kind != "perm" && !RangeStarts.Contains(kind))
                    continue;
                var changed = starts ? ranges.Add((kind, id)) : ranges.Remove((kind, id));
                if (changed)
                {
                    var delta = starts ? 1 : -1;
                    if (kind == "perm")
                        permissions += delta;
                    else if (IsDeletionRange(kind))
                        deletionRanges += delta;
                }
            }
        }

        private WordParagraphProjection? ReadParagraph(int index, XElement block, bool allowNoteReferences = false,
            bool excludeNoteReferenceRuns = false)
        {
            var properties = block.Element(W("pPr"));
            if (!HasPlainParagraphProperties(block, properties))
                return null;

            var hasNumbering = properties?.Element(W("numPr")) is not null;
            var list = hasNumbering ? ReadList(properties!) : null;
            if (list is null && (hasNumbering ? !IsNumberingDisabled(properties) : HasInheritedNumbering(properties)))
                return null;

            var id = ParagraphStyleId(properties);
            var align = ReadAlignment(properties, id);
            var bookmark = !_locked && !_trackChanges && block.Element(W("bookmarkStart")) is not null &&
                (uint)index < (uint)_blocks.Length && _blocks[index] == block && IsReferenceParagraph(index, block, out var children)
                ? ReadFullParagraphBookmark(children) : null;
            if (align is null || !TryReadParagraphMarkers(block, allowExternalHyperlinks: true, bookmark))
                return null;

            var runs = new List<WordRunProjection>();
            foreach (var element in ParagraphInlineElements(block).Where(child => child.Name == W("r")))
            {
                if (excludeNoteReferenceRuns && StandaloneNoteMarker(element) is not null)
                    continue;
                if (ReadRun(element, runs.Count, allowNoteReferences) is not { } run)
                    return null;
                if (element.Parent is { } parent && parent != block)
                    run = run with { Link = ReadExternalHyperlink(parent) };
                runs.Add(run);
                if (runs.Count > MaxRuns)
                    throw new InvalidDataException("The document exceeds the browser's formatting limit.");
            }
            var spacing = ReadLineSpacing(properties);
            var (settings, settingLocks) = ReadParagraphSettings(properties);
            return new WordParagraphProjection(index, ReadStyleKind(id), align, runs.ToArray(), _locked, list,
                LineSpacing: spacing.Multiple, LineRule: spacing.Rule, LineTwips: spacing.Twips,
                Settings: settings, SettingLocks: settingLocks);
        }

        private bool HasPlainParagraphProperties(XElement block, XElement? properties) =>
            _displayableDefaults && StyleAllowsDisplay(_defaultCharacterStyleId, "character") &&
            ParagraphAllowsDisplay(block) && !HasOtherNodes(block) &&
            properties?.Elements().Any(property => property.Name.Namespace != _word ||
                !ParagraphProperties.Contains(property.Name.LocalName)) != true &&
            properties?.Elements().GroupBy(property => property.Name).Any(group => group.Count() > 1) != true &&
            properties?.Descendants().Any(node => node.Name == MarkupCompatibility + "AlternateContent" ||
                node.Name.Namespace == _word && node.Name.LocalName is "rPrChange" or "ins" or "del" or "moveFrom" or "moveTo") != true &&
            IsSimpleValue(properties?.Element(W("pStyle"))) && IsSimpleValue(properties?.Element(W("jc")));

        private WordRunProjection? ReadRun(XElement element, int index, bool allowNoteReferences = false)
        {
            if (HasOtherNodes(element) || element.Elements(W("rPr")).Skip(1).Any() ||
                element.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                    (attribute.Name.Namespace != _word || attribute.Name.LocalName is not ("rsidR" or "rsidRPr"))))
                return null;
            var properties = element.Element(W("rPr"));
            if (!PropertiesAllowDisplay(element, "rPr", "rStyle", null, "character",
                allowImplicitCharacterBase: allowNoteReferences) ||
                properties is not null && (HasOtherNodes(properties) || properties.HasAttributes ||
                properties.Elements().GroupBy(property => property.Name).Any(group => group.Count() > 1) ||
                properties.Elements().Any(property => !IsSupportedRunProperty(property))))
                return null;

            var text = new StringBuilder();
            foreach (var child in element.Elements())
            {
                if (child == properties)
                    continue;
                if (IsRenderedPageBreak(child) || allowNoteReferences && IsNoteReference(child) && IsPlainNoteReference(child, out _))
                    continue;
                if (child.Name == W("t") && child.Nodes().All(node => node is XText) &&
                    child.Attributes().All(attribute => attribute.Name == XNamespace.Xml + "space"))
                    text.Append(child.Value);
                else if (child.Name == W("tab") && !child.HasAttributes && !child.Nodes().Any())
                    text.Append('\t');
                else if ((child.Name == W("cr") || child.Name == W("br")) && !child.Nodes().Any() &&
                    child.Attributes().All(attribute => child.Name == W("br") &&
                        (attribute.Name == W("type") && attribute.Value == "textWrapping" ||
                         attribute.Name == W("clear") && attribute.Value == "none")))
                    text.Append('\n');
                else
                    return null;
            }
            var underline = AttributeValue(properties?.Element(W("u")));
            var verticalAlign = AttributeValue(properties?.Element(W("vertAlign")));
            return new WordRunProjection(NormalizeLineBreaks(text.ToString()), RunToggle("b"), RunToggle("i"),
                underline is not null and not "none", RunToggle("strike") || RunToggle("dstrike"),
                ReadFont(properties), ReadSize(properties), ReadColor(properties), index, ReadHighlight(properties),
                VerticalAlign: verticalAlign == "baseline" ? null : verticalAlign);

            bool RunToggle(string name) => properties?.Element(W(name)) is { } property && IsOn(AttributeValue(property));
        }

        private bool IsSimpleValue(XElement? element) => element is null || !element.Nodes().Any() &&
            element.Attribute(W("val")) is not null && element.Attributes().All(attribute => attribute.Name == W("val"));

        private static bool HasOtherNodes(XElement element) => element.Nodes().Any(node =>
            node is not XElement && (node is not XText text || !string.IsNullOrWhiteSpace(text.Value)));

        private void IndexStyles()
        {
            foreach (var style in _styles!.Root!.Elements(W("style")))
            {
                if ((string?)style.Attribute(W("styleId")) is not { Length: > 0 } id || !_stylesById.TryAdd(id, style))
                    throw new InvalidDataException();
                if (HasHiddenFormatting(style))
                    _stylesWithHiddenFormatting.Add(id);
                var type = (string?)style.Attribute(W("type"));
                if ((string?)style.Attribute(W("default")) is not ("1" or "true" or "on"))
                    continue;
                switch (type)
                {
                    case "paragraph": _defaultStyleId = id; break;
                    case "character": _defaultCharacterStyleId = id; break;
                    case "table": _defaultTableStyleId = id; break;
                }
            }
            foreach (var id in _stylesById.Keys)
                if (StyleKind(id) is { } kind && StyleAllowsDisplay(id, "paragraph"))
                    _idsByStyle.TryAdd(kind, id);
        }

        private string? StyleKind(string id) => _stylesById.TryGetValue(id, out var style)
            ? (string?)style.Attribute(W("type")) == "paragraph"
                ? KnownStyle(id) ?? KnownStyle(AttributeValue(style.Element(W("name"))))
                : null
            : KnownStyle(id);

        private sealed record StyleInheritance(XElement[] Styles, string Kind, XElement? Alignment, bool? HasNumbering,
            bool Truncated);

        private StyleInheritance? ReadStyleInheritance(string? id)
        {
            if (id is null)
                return null;
            if (_styleInheritance.TryGetValue(id, out var cached))
                return cached;
            var style = _stylesById.GetValueOrDefault(id);
            if (style is null)
                return null;

            var styles = new List<XElement>();
            string? kind = null;
            XElement? alignment = null;
            bool? hasNumbering = null;
            string? current = id;
            while (style is not null && styles.Count < 32)
            {
                styles.Add(style);
                kind ??= StyleKind(current!);
                var properties = style.Element(W("pPr"));
                alignment ??= properties?.Element(W("jc"));
                if (hasNumbering is null && properties?.Element(W("numPr")) is not null)
                    hasNumbering = !IsNumberingDisabled(properties);

                current = AttributeValue(style.Element(W("basedOn")));
                style = current is null ? null : _stylesById.GetValueOrDefault(current);
            }
            if (styles.Count < 32)
                kind ??= KnownStyle(current);
            return _styleInheritance[id] = new(styles.ToArray(), kind ?? "normal", alignment, hasNumbering, style is not null);
        }

        private string ReadStyleKind(string? id) => ReadStyleInheritance(id)?.Kind ?? KnownStyle(id) ?? "normal";

        private string? ParagraphStyleId(XElement? properties) => AttributeValue(properties?.Element(W("pStyle"))) ?? _defaultStyleId;

        private string DefaultStyleKind => ReadStyleKind(_defaultStyleId);

        private string? ReadAlignment(XElement? properties, string? id)
        {
            if (properties?.Element(W("jc")) is { } direct)
                return ProjectionAlignment(AttributeValue(direct));
            var inheritance = ReadStyleInheritance(id);
            if (inheritance?.Alignment is { } inherited)
                return ProjectionAlignment(AttributeValue(inherited));
            if (inheritance?.Truncated == true)
                return null;
            var defaults = _styles?.Root?.Element(W("docDefaults"))?.Element(W("pPrDefault"))?.Element(W("pPr"));
            return defaults?.Element(W("jc")) is { } alignment ? ProjectionAlignment(AttributeValue(alignment)) : "left";
        }

        internal MemoryStream Apply(WordParagraphProjection[] paragraphs, Action<ParagraphReuse>? captureReuse = null)
        {
            if (_locked)
                throw new InvalidDataException("Open this protected or signed document in Word to edit it.");
            if (_trackChanges)
                throw new InvalidDataException("Use suggestions when Word Track Changes is on.");
            var restrictedGaps = new bool[_blocks.Length + 1];
            var original = Project(restrictedGaps);
            var noteRuns = ValidateEdits(paragraphs, original, restrictedGaps);
            var reusable = captureReuse is not null && paragraphs.Length == original.Length &&
                _zip.PartLength(_documentPath) <= MaxReusableParagraphXmlBytes &&
                paragraphs.Select((paragraph, index) => paragraph.Source == index).All(matches => matches)
                ? new (XElement Block, WordParagraphProjection Projection)?[original.Length] : null;
            var references = ReadEditableReferences(original);
            var retained = paragraphs.Select(paragraph => paragraph.Source).OfType<int>().ToHashSet();
            if (references.Bookmarks.Keys.Any(source => !retained.Contains(source)))
                throw new InvalidDataException("Keep bookmarked paragraphs in the document. You can clear or replace their text.");
            var headingEdits = new Dictionary<string, (string Before, string After)>(StringComparer.Ordinal);
            var splitProperties = paragraphs.Where(p => p.SplitFrom.HasValue).Select(p => p.SplitFrom!.Value)
                .Distinct().ToDictionary(source => source, source => _blocks[source].Element(W("pPr")) is { } properties
                    ? new XElement(properties) : null);
            var changed = false;
            var next = _body.Elements().FirstOrDefault();
            foreach (var paragraph in paragraphs)
            {
                var before = paragraph.Source is int index ? original[index] : null;
                var element = paragraph.Source is int source ? _blocks[source] : new XElement(W("p"));
                if (paragraph.SplitFrom is int splitFrom)
                {
                    if (splitProperties[splitFrom] is { } properties)
                        element.Add(new XElement(properties));
                    before = original[splitFrom] with { Runs = [], NoteAnchors = null };
                }
                if (before?.ReadOnly == true)
                {
                    changed |= RemoveUntil(ref next, element);
                }
                else
                {
                    var bookmark = paragraph.Source is int existing ? references.Bookmarks.GetValueOrDefault(existing) : null;
                    if (EditParagraph(element, paragraph, before, bookmark, noteRuns))
                        changed = true;
                    else if (reusable is not null && before is { Source: int sameSource, NoteAnchors: null } &&
                        element.Elements().All(child => child.Name == W("pPr") || child.Name == W("r")))
                        reusable[sameSource] = (element, before);
                    if (bookmark is not null && before is not null)
                    {
                        var oldText = string.Concat(before.Runs.Select(run => run.Text)).Trim();
                        var newText = NormalizeLineBreaks(string.Concat(paragraph.Runs.Select(run => run.Text))).Trim();
                        if (oldText != newText)
                            headingEdits.Add(bookmark.Name, (oldText, newText));
                    }
                    if (element != next)
                    {
                        if (element.Parent is not null)
                            element.Remove();
                        if (next is null)
                            _body.Add(element);
                        else
                            next.AddBeforeSelf(element);
                        changed = true;
                        continue;
                    }
                }
                next = element.ElementsAfterSelf().FirstOrDefault();
            }
            changed |= RemoveUntil(ref next, _section);
            if (headingEdits.Count > 0)
                changed |= RefreshContentsLabels(references, headingEdits);
            if (changed)
                SaveNumbering();
            var package = changed ? SaveDocumentForEditor() : _zip.UnchangedForEditor();
            if (reusable is not null && headingEdits.Count == 0 && _listEdits.Count == 0 &&
                (!changed || _changes.Count == 1) && reusable.Any(item => item.HasValue))
                captureReuse!(new ParagraphReuse(_documentPath, reusable));
            return package;
        }

        private static bool RemoveUntil(ref XElement? next, XElement? boundary)
        {
            var changed = next != boundary;
            while (next != boundary)
            {
                var removed = next!;
                next = removed.ElementsAfterSelf().FirstOrDefault();
                removed.Remove();
            }
            return changed;
        }

        private Dictionary<(string Kind, int Id), XElement>? ValidateEdits(WordParagraphProjection[] paragraphs,
            WordParagraphProjection[] original, bool[] restrictedGaps)
        {
            if (paragraphs is null || paragraphs.Length > MaxParagraphs)
                throw new InvalidDataException("The edit exceeds the browser's paragraph limit.");

            var regions = new int[original.Length];
            var regionCount = 0;
            for (var index = 0; index < original.Length; index++)
            {
                regions[index] = regionCount;
                if (original[index].ReadOnly)
                    regionCount++;
            }

            var region = 0;
            var canInsert = true;
            var used = new HashSet<int>();
            var remainingRuns = MaxRuns;
            var remainingText = MaxText;
            foreach (var paragraph in paragraphs)
            {
                if (paragraph?.Runs is null || !IsStyle(paragraph.Style) || paragraph.List is not (null or "bullet" or "ordered") ||
                    paragraph.Align is not ("left" or "center" or "right" or "justify"))
                    throw new InvalidDataException("Choose a supported paragraph style and alignment.");
                ValidateLineSpacing(paragraph);
                if (paragraph.Settings is { } settings && (settings.BeforeTwips is < 0 || settings.AfterTwips is < 0))
                    throw new InvalidDataException("Paragraph spacing before and after must be zero or more.");
                foreach (var run in paragraph.Runs)
                {
                    if (run?.Text is null)
                        throw new InvalidDataException("Each formatted run must contain text.");
                    ValidateRunFormatting(run);
                    CountRun(run, ref remainingRuns, ref remainingText);
                    try
                    {
                        XmlConvert.VerifyXmlChars(run.Text);
                    }
                    catch (XmlException)
                    {
                        throw new InvalidDataException("Remove unsupported control characters from the edited text.");
                    }
                }

                if (paragraph.Source is not int source)
                {
                    if (paragraph.ReadOnly || !canInsert || paragraph.Runs.Any(run => run.SourceRun is not null))
                        throw new InvalidDataException("Insert new paragraphs outside read-only Word content.");
                    if (paragraph.SplitFrom is int splitFrom && ((uint)splitFrom >= (uint)original.Length ||
                        original[splitFrom].ReadOnly || regions[splitFrom] != region))
                        throw new InvalidDataException("Split an editable paragraph in its original section.");
                    continue;
                }
                if ((uint)source >= (uint)original.Length || !used.Add(source) || regions[source] != region ||
                    paragraph.SplitFrom is not null)
                    throw new InvalidDataException("Keep original paragraphs in their sections and use each source once.");

                var before = original[source];
                if (paragraph.Runs.Any(run => run.SourceRun is int index && (uint)index >= (uint)before.Runs.Length))
                    throw new InvalidDataException("Keep the original run indices within their source paragraph.");
                if (before.ReadOnly != paragraph.ReadOnly || before.ReadOnly &&
                    (before.Style != paragraph.Style || before.Align != paragraph.Align || before.List != paragraph.List ||
                     (paragraph.LineSpacing ?? before.LineSpacing) != before.LineSpacing ||
                     (paragraph.LineRule ?? before.LineRule) != before.LineRule ||
                     (paragraph.LineTwips ?? before.LineTwips) != before.LineTwips ||
                     (paragraph.Settings ?? before.Settings) != before.Settings ||
                     before.Runs.Length != paragraph.Runs.Length ||
                     !paragraph.Runs.Select((run, index) => run with { Highlight = run.Highlight ?? before.Runs[index].Highlight })
                         .SequenceEqual(before.Runs)))
                    throw new InvalidDataException("Keep read-only Word content unchanged.");
                if (before.ReadOnly)
                {
                    region++;
                    canInsert = !restrictedGaps[source + 1];
                }
            }
            if (region != regionCount)
                throw new InvalidDataException("Keep all read-only Word content in its original order.");
            return _noteReferenceCount != 0 || paragraphs.Any(p => p.NoteAnchors is { Length: > 0 })
                ? ValidateNoteAnchors(paragraphs, original, regions) : null;
        }

        private bool EditParagraph(XElement element, WordParagraphProjection paragraph, WordParagraphProjection? before,
            BookmarkRange? bookmark, Dictionary<(string Kind, int Id), XElement>? noteRuns)
        {
            var changed = false;
            var properties = element.Element(W("pPr"));
            if (paragraph.Style != (before?.Style ?? DefaultStyleKind))
            {
                properties ??= AddParagraphProperties(element);
                properties.Element(W("pStyle"))?.Remove();
                if (ReadOutlineLevel(properties) is not null)
                    properties.Element(W("outlineLvl"))?.Remove();
                if (paragraph.Style != DefaultStyleKind || _defaultStyleId is null && _idsByStyle.ContainsKey("normal"))
                    properties.AddFirst(ValueElement("pStyle", EnsureStyle(paragraph.Style)));
                changed = true;
            }

            var styleId = ParagraphStyleId(properties);
            if (paragraph.Align != (changed || before is null ? ReadAlignment(properties, styleId) : before.Align))
            {
                properties ??= AddParagraphProperties(element);
                GetOrAddLayoutProperty(properties, "jc").ReplaceWith(ValueElement("jc", NativeAlignment(paragraph.Align)));
                changed = true;
            }

            if (paragraph.List != before?.List ||
                paragraph.List is null && (before is null || paragraph.Style != before.Style) && HasInheritedNumbering(properties))
            {
                WriteList(element, paragraph.List);
                changed = true;
            }

            properties = element.Element(W("pPr"));
            if (paragraph.Settings is { } settings)
                changed |= EditParagraphSettings(element, properties, settings);
            properties = element.Element(W("pPr"));

            if (paragraph.LineRule == "inherit")
            {
                if (before?.SettingLocks.HasFlag(WordParagraphSettingLocks.Line) == true)
                    throw new InvalidDataException("Keep the imported line spacing unchanged.");
                changed |= ClearLineSpacing(properties);
            }
            else if (paragraph.LineRule is { } rule && paragraph.LineTwips is int twips &&
                (rule != before?.LineRule || twips != before?.LineTwips))
            {
                if (before?.SettingLocks.HasFlag(WordParagraphSettingLocks.Line) == true)
                    throw new InvalidDataException("Keep the imported line spacing unchanged.");
                WriteLineSpacing(properties ?? AddParagraphProperties(element), twips, rule);
                changed = true;
            }
            else if (paragraph.LineSpacing is double multiple)
            {
                var line = (int)ToLineSpacingUnits(multiple);
                if (line / LineSpacingUnitsPerLine != before?.LineSpacing)
                {
                    if (before?.SettingLocks.HasFlag(WordParagraphSettingLocks.Line) == true)
                        throw new InvalidDataException("Keep the imported line spacing unchanged.");
                    WriteLineSpacing(properties ?? AddParagraphProperties(element), line, "auto");
                    changed = true;
                }
            }

            var afterRuns = paragraph.Runs.Select(run => run with
            {
                Text = NormalizeLineBreaks(run.Text),
                Color = run.Color?.ToLowerInvariant(),
                Highlight = run.Highlight ?? (run.SourceRun is int source ? before?.Runs[source].Highlight : null)
            }).Where(run => run.Text.Length != 0).ToArray();
            if (bookmark is not null && before?.Runs is { Length: > 0 } originalRuns &&
                originalRuns.All(run => run.Text.Length == 0))
            {
                var template = originalRuns[0];
                for (var index = 0; index < afterRuns.Length; index++)
                {
                    var run = afterRuns[index];
                    if (run.SourceRun is null)
                        afterRuns[index] = run == new WordRunProjection(run.Text) ? template with { Text = run.Text }
                            : run with { SourceRun = template.SourceRun };
                }
            }
            var beforeRuns = before?.Runs ?? [];
            return (before?.NoteAnchors is not null || paragraph.NoteAnchors is { Length: > 0 }
                ? EditRunsWithNoteAnchors(element, beforeRuns, afterRuns, before?.NoteAnchors, paragraph.NoteAnchors, noteRuns!)
                : EditRuns(element, beforeRuns, afterRuns, bookmark)) || changed;
        }

        private static IEnumerable<WordRunProjection> MergeRuns(WordRunProjection[] runs, bool ignoreSource)
        {
            WordRunProjection? format = null;
            var text = new StringBuilder();
            foreach (var run in runs)
            {
                if (run.Text.Length == 0)
                    continue;
                var next = run with { Text = "", SourceRun = ignoreSource ? null : run.SourceRun };
                if (format is not null && format != next)
                {
                    yield return format with { Text = text.ToString() };
                    text.Clear();
                }
                format = next;
                text.Append(run.Text);
            }
            if (format is not null)
                yield return format with { Text = text.ToString() };
        }

        private XElement AddParagraphProperties(XElement element)
        {
            var properties = new XElement(W("pPr"));
            element.AddFirst(properties);
            return properties;
        }

        private IEnumerable<XElement> TextElements(string text)
        {
            var start = 0;
            for (var i = 0; i < text.Length; i++)
            {
                if (text[i] is not ('\n' or '\t'))
                    continue;
                if (i > start)
                    yield return TextElement(text[start..i]);
                yield return new XElement(W(text[i] == '\n' ? "br" : "tab"));
                start = i + 1;
            }
            if (start < text.Length)
                yield return TextElement(text[start..]);
        }

        private XElement TextElement(string text) => new(W("t"), new XAttribute(XNamespace.Xml + "space", "preserve"), text);

        private XElement ValueElement(string element, string value) => new(W(element), new XAttribute(W("val"), value));

        private string NativeAlignment(string align) => align switch
        {
            "justify" => "both",
            "left" when _word.NamespaceName == Strict => "start",
            "right" when _word.NamespaceName == Strict => "end",
            _ => align
        };

        private string EnsureStyle(string kind)
        {
            if (_idsByStyle.TryGetValue(kind, out var existing))
                return existing;

            var preferredId = BuiltInStyleId(kind);
            var id = preferredId;
            for (var suffix = 1; _stylesById.ContainsKey(id); suffix++)
                id = "CellBridge" + preferredId + suffix.ToString(CultureInfo.InvariantCulture);

            var normal = kind == "normal" ? null :
                DefaultStyleKind == "normal" && _defaultStyleId is { } defaultId ? defaultId : EnsureStyle("normal");
            AddBuiltInStyle(kind, CreateBuiltInStyle(kind, id, normal, kind == "normal" && _defaultStyleId is null));
            return id;
        }

        private XElement CreateBuiltInStyle(string kind, string id, string? normal, bool isDefault = false)
        {
            var name = kind switch
            {
                "normal" => "Normal",
                "quote" => "Quote",
                _ => "heading " + kind[^1]
            };
            var style = new XElement(W("style"), new XAttribute(W("type"), "paragraph"), new XAttribute(W("styleId"), id),
                ValueElement("name", name));
            if (isDefault)
                style.SetAttributeValue(W("default"), "1");
            if (normal is not null)
            {
                style.Add(ValueElement("basedOn", normal), ValueElement("next", normal), new XElement(W("qFormat")));
                if (kind == "quote")
                {
                    style.Add(new XElement(W("pPr"), new XElement(W("ind"),
                            new XAttribute(W(_word.NamespaceName == Strict ? "start" : "left"), "360"),
                            new XAttribute(W(_word.NamespaceName == Strict ? "end" : "right"), "360"))),
                        new XElement(W("rPr"), new XElement(W("i"))));
                }
                else
                {
                    var level = kind[^1] - '1';
                    style.Add(new XElement(W("pPr"), new XElement(W("keepNext")), new XElement(W("keepLines")),
                            new XElement(W("spacing"), new XAttribute(W("before"), "240"), new XAttribute(W("after"), "80")),
                            ValueElement("outlineLvl", level.ToString(CultureInfo.InvariantCulture))),
                        new XElement(W("rPr"), new XElement(W("b")), ValueElement("sz", level switch
                        {
                            0 => "36",
                            1 => "30",
                            _ => "26"
                        })));
                }
            }
            return style;
        }

        private void AddBuiltInStyle(string kind, XElement style)
        {
            var id = style.Attribute(W("styleId"))!.Value;
            if (_styles is null)
                CreateStylesPart();
            _styles!.Root!.Add(style);
            _stylesById.Add(id, style);
            if ((string?)style.Attribute(W("default")) == "1")
                _defaultStyleId = id;
            _styleInheritance.Clear();
            _idsByStyle.Add(kind, id);
            _changes[_stylesPath!] = _styles;
        }

        private void CreateStylesPart()
        {
            var slash = _documentPath.LastIndexOf('/');
            var directory = _documentPath[..(slash + 1)];
            var relationshipsPath = MainRelationshipsPath;
            var relationships = MainRelationships;
            var partNames = _types.Root!.Elements(ContentTypes + "Override").Select(type => (string?)type.Attribute("PartName"))
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            var target = "styles.xml";
            for (var suffix = 1; _zip.Contains(directory + target) || partNames.Contains("/" + directory + target); suffix++)
                target = "styles" + suffix.ToString(CultureInfo.InvariantCulture) + ".xml";
            _stylesPath = directory + target;

            var ids = relationships.Root!.Elements(Relationships + "Relationship").Select(item => (string?)item.Attribute("Id"))
                .ToHashSet(StringComparer.Ordinal);
            var relationshipId = "rIdBrowserStyles";
            for (var suffix = 1; ids.Contains(relationshipId); suffix++)
                relationshipId = "rIdBrowserStyles" + suffix.ToString(CultureInfo.InvariantCulture);
            var type = _word.NamespaceName == Strict ? "http://purl.oclc.org/ooxml/officeDocument/relationships/styles"
                : "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
            relationships.Root.Add(new XElement(Relationships + "Relationship", new XAttribute("Id", relationshipId),
                new XAttribute("Type", type), new XAttribute("Target", target)));
            _types.Root.Add(new XElement(ContentTypes + "Override", new XAttribute("PartName", "/" + _stylesPath),
                new XAttribute("ContentType", StylesContentType)));
            _changes[relationshipsPath] = relationships;
            _changes[ContentTypesPath] = _types;
            _styles = new XDocument(new XElement(W("styles"), new XAttribute(XNamespace.Xmlns + "w", _word.NamespaceName)));
        }
    }
}
