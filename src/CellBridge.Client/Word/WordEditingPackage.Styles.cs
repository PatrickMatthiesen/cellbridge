using System.Globalization;
using System.Text.Json.Serialization;
using System.Xml;
using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal sealed record WordStyleLayout(string Id, string Name, string? Align, WordParagraphLayout? Paragraph,
    bool CanApply, bool Editable, bool CanEditOutlineLevel = false);

[JsonNumberHandling(JsonNumberHandling.Strict)]
[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
internal sealed record WordStyleEdit([property: JsonRequired] string Kind, [property: JsonRequired] string Id,
    [property: JsonNumberHandling(JsonNumberHandling.Strict)] int[]? Sources = null, WordStylePropertiesEdit? Properties = null);

[JsonNumberHandling(JsonNumberHandling.Strict)]
[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
internal sealed record WordStylePropertiesEdit(string? Font = null, double? Size = null, bool? Bold = null, bool? Italic = null,
    string? Color = null, string? Align = null, int? BeforeTwips = null, int? AfterTwips = null, double? LineSpacing = null,
    string? LineRule = null, int? LineTwips = null, bool? KeepNext = null, bool? KeepLines = null, bool? PageBreakBefore = null,
    string? Fill = null, WordStyleBorderEdit? LeftBorder = null, WordStyleBorderEdit? BottomBorder = null, int? OutlineLevel = null);

[JsonNumberHandling(JsonNumberHandling.Strict)]
[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
internal sealed record WordStyleBorderEdit([property: JsonRequired] double Width, string? Color = null, int? Space = null);

internal static partial class WordEditingPackage
{
    private const int MaxStyleSpacingTwips = 31_680;
    private const int MaxParagraphStyles = 1_024;
    // MS-OI29500, §17.7.4.17. Word's open limit covers every style type.
    private const int MaxWordStyles = 4_079;
    private static readonly string[] BuiltInStyleKinds = ["normal", "heading1", "heading2", "heading3", "quote"];

    private static string BuiltInStyleId(string kind) => kind switch
    {
        "normal" => "Normal",
        "quote" => "Quote",
        _ => "Heading" + kind[^1]
    };

    internal static MemoryStream EditStyle(Stream input, WordStyleEdit edit) =>
        WithProjectionDocument(input, document => document.EditStyle(edit),
            edit?.Kind == "applyStyle" ? LayoutMode.Paragraph : LayoutMode.None);

    private static bool IsEditableStyleId(string? id) =>
        id is { Length: > 0 and <= 255 } && !string.IsNullOrWhiteSpace(id) && IsXmlText(id) &&
        !id.Any(char.IsControl) && id is not ("NoList" or "DefaultParagraphFont" or "TableNormal");

    private static bool IsStyleRgb(string? color) => color is { Length: 7 } && color[0] == '#' && IsRgb(color.AsSpan(1));

    private static void ValidateStyleProperties(WordStylePropertiesEdit edit)
    {
        if (edit == new WordStylePropertiesEdit() ||
            edit.Font is { } font && (!IsFontName(font) || !IsXmlText(font) || font.Any(char.IsControl)) ||
            edit.Size is double size && !IsFontSize(size) ||
            edit.Color is { } color && !IsStyleRgb(color) ||
            edit.Fill is { } fill && fill != "none" && !IsStyleRgb(fill) ||
            edit.Align is not (null or "left" or "center" or "right" or "justify") ||
            edit.OutlineLevel is < 0 or > 9 ||
            edit.BeforeTwips is < 0 or > MaxStyleSpacingTwips || edit.AfterTwips is < 0 or > MaxStyleSpacingTwips)
            throw new InvalidDataException("Choose supported paragraph style properties.");

        var validLine = edit.LineRule switch
        {
            null => edit.LineTwips is null && (edit.LineSpacing is not double multiple ||
                ToLineSpacingUnits(multiple) is >= 1 and <= MaxStyleSpacingTwips),
            "exact" or "atLeast" => edit.LineSpacing is null && edit.LineTwips is > 0 and <= MaxStyleSpacingTwips,
            "inherit" => edit.LineSpacing is null && edit.LineTwips is null,
            _ => false
        };
        if (!validLine)
            throw new InvalidDataException("Choose a supported line spacing for the paragraph style.");
        ValidateBorder(edit.LeftBorder);
        ValidateBorder(edit.BottomBorder);

        static void ValidateBorder(WordStyleBorderEdit? border)
        {
            if (border is null or { Width: 0, Color: null, Space: null })
                return;
            if (!(border.Width is >= 0.25 and <= 12) || !IsStyleRgb(border.Color) || border.Space is < 0 or > 31)
                throw new InvalidDataException("Choose a border width from 0.25 to 12 points, an RGB color and up to 31 points of spacing.");
        }
    }

    private sealed partial class Document
    {
        private readonly bool _hasStylesWithEffects;
        private bool? _hasApplicableStyle;
        private bool? _useBasicStyles;
        private static readonly string[] ParagraphBorderOrder = ["top", "left", "bottom", "right", "between", "bar"];

        private IEnumerable<KeyValuePair<string, XElement>> ParagraphStyles() =>
            _stylesById.Where(pair => (string?)pair.Value.Attribute(W("type")) == "paragraph")
                .Take(MaxParagraphStyles);

        private WordStyleLayout[] ReadStyles() =>
            ParagraphStyles().OrderBy(pair =>
            {
                var kind = StyleIdentities(pair.Key, pair.Value).FirstOrDefault();
                return kind is null ? BuiltInStyleKinds.Length : Array.IndexOf(BuiltInStyleKinds, kind);
            }).Select(pair =>
            {
                var (id, style) = pair;
                var name = AttributeValue(style.Element(W("name")));
                var reference = StyleReference(id);
                var editable = CanEditStyleDefinition(id);
                return new WordStyleLayout(id, string.IsNullOrWhiteSpace(name) ? id : name, ReadAlignment(null, id),
                    ReadParagraphLayout(new XElement(W("p"), reference)),
                    editable && !HasInheritedNumbering(reference), editable, editable && CanEditStyleOutlineLevel(id, style));
            }).ToArray();

        private IEnumerable<string> StyleIdentities(string id, XElement style)
        {
            if (KnownStyle(id.Trim()) is { } idKind)
                yield return idKind;
            foreach (var name in style.Descendants(W("name")))
                if (KnownStyle(AttributeValue(name)?.Trim()) is { } nameKind)
                    yield return nameKind;
            foreach (var aliases in style.Descendants(W("aliases")))
                foreach (var alias in AttributeValue(aliases)?.Split(',', StringSplitOptions.TrimEntries) ?? [])
                    if (KnownStyle(alias) is { } aliasKind)
                        yield return aliasKind;
        }

        // Index previews for this view without adding them to styles.xml. The same
        // style reader resolves inheritance and eligibility for saved styles and previews.
        private bool EnsureStylePreviews() => _useBasicStyles ??= IndexStylePreviews();

        private bool IndexStylePreviews()
        {
            if (!CanChangeStyleDefinitions) return false;
            var paragraphStyleCount = ParagraphStyles().Count();
            var remaining = MaxParagraphStyles - paragraphStyleCount;
            // Do not turn an entirely protected or invalid style catalog into an
            // editable one by introducing a new base.
            if (remaining == 0 || paragraphStyleCount > 0 && !HasApplicableStyle) return false;

            // Only direct styles can be edited. Reserve IDs and names from
            // compatibility choices and fallbacks too, whichever branch Word selects.
            var occupied = new HashSet<string>(StringComparer.Ordinal);
            var count = 0;
            foreach (var style in _styles?.Root?.Descendants(W("style")) ?? [])
            {
                if (++count >= MaxWordStyles) return false;
                foreach (var kind in StyleIdentities((string?)style.Attribute(W("styleId")) ?? "", style))
                    if (occupied.Add(kind) && occupied.Count == BuiltInStyleKinds.Length) return false;
            }
            if (!ReserveReferencedBuiltIns(occupied) || occupied.Count == BuiltInStyleKinds.Length) return false;

            var normal = DefaultStyleKind == "normal" && _defaultStyleId is not null ? _defaultStyleId :
                _idsByStyle.GetValueOrDefault("normal") ?? ParagraphStyles().FirstOrDefault(pair =>
                    StyleIdentities(pair.Key, pair.Value).Contains("normal")).Key;
            foreach (var kind in BuiltInStyleKinds)
            {
                if (occupied.Contains(kind) || !LatentStyleAllowsCreation(kind)) continue;
                var parent = kind == "normal" ? null : normal;
                if (kind != "normal" && (parent is null ||
                    count == MaxWordStyles - 1 && _stylesById[parent].Parent is null)) continue;
                var id = BuiltInStyleId(kind);
                // Never set the default on a prospective style. That would change
                // paragraphs outside the selection when a new style is first used.
                _stylesById.Add(id, CreateBuiltInStyle(kind, id, parent));
                if (!CanEditStyleDefinition(id) || HasInheritedNumbering(StyleReference(id)))
                {
                    _stylesById.Remove(id);
                    continue;
                }
                if (kind == "normal") normal ??= id;
                if (--remaining == 0) break;
            }

            return paragraphStyleCount == 0 && remaining == MaxParagraphStyles - BuiltInStyleKinds.Length &&
                count + BuiltInStyleKinds.Length <= MaxWordStyles;
        }

        private void IncludeStyleDefinition(XElement style)
        {
            // These are the only unparented entries in the index. Write just the
            // selected style and, if required, its newly generated Normal base.
            if (AttributeValue(style.Element(W("basedOn"))) is { } id && _stylesById[id].Parent is null)
                Include(_stylesById[id]);
            Include(style);

            void Include(XElement definition)
            {
                AppendStyleDefinition(definition);
                var styleId = definition.Attribute(W("styleId"))!.Value;
                _idsByStyle.TryAdd(KnownStyle(styleId)!, styleId);
            }
        }

        private void AppendStyleDefinition(XElement style)
        {
            if (_styles is null) CreateStylesPart();
            var id = (string)style.Attribute(W("styleId"))!;
            var count = 0;
            foreach (var existing in _styles!.Root!.Descendants(W("style")))
            {
                if (++count >= MaxWordStyles)
                    throw new InvalidDataException("This document has reached Word's style limit.");
                if ((string?)existing.Attribute(W("styleId")) == id)
                    throw new InvalidDataException("This style is already defined in the document.");
            }
            _styles.Root.Add(style);
            _changes[_stylesPath!] = _styles;
        }

        private bool LatentStyleAllowsCreation(string kind)
        {
            foreach (var latent in _styles?.Root?.Descendants(W("latentStyles")) ?? [])
            {
                var exceptions = latent.Descendants(W("lsdException"))
                    .Where(style => KnownStyle(((string?)style.Attribute(W("name")))?.Trim()) == kind).Take(2).ToArray();
                if (exceptions.Length > 1 || IsSet("locked", "defLockedState") || IsSet("semiHidden", "defSemiHidden"))
                    return false;

                bool IsSet(string setting, string defaultSetting) =>
                    ((string?)exceptions.FirstOrDefault()?.Attribute(W(setting)) ??
                        (string?)latent.Attribute(W(defaultSetting))) is { } value && !IsOff(value);
            }
            return true;
        }

        private bool ReserveReferencedBuiltIns(HashSet<string> occupied)
        {
            // Defining a previously missing ID could activate formatting elsewhere in the package.
            // Reserve the kind as well: Word can regenerate an ID from its built-in name when saving.
            if (ReserveFromXml(_styles) || ReserveFromXml(_numbering) || ReserveFromXml(_comments?.Xml) ||
                ReserveFromXml(_document)) return true;

            try
            {
                foreach (var path in OtherStyleStoryPaths().Distinct(StringComparer.OrdinalIgnoreCase))
                {
                    if (IsPartPath(path, _documentPath) || IsPartPath(path, _stylesPath) ||
                        IsPartPath(path, _numberingPath) || IsPartPath(path, _comments?.Path)) continue;

                    var xml = IsPartPath(path, _footnotes.Path) ? _footnotes.Xml :
                        IsPartPath(path, _endnotes.Path) ? _endnotes.Xml : null;
                    if (xml is not null)
                    {
                        if (ReserveFromXml(xml)) return true;
                        continue;
                    }

                    // Page stories use the tree budget when read in layout order.
                    using var stream = _zip.OpenPart(path);
                    using var reader = XmlReader.Create(stream, new XmlReaderSettings
                    {
                        DtdProcessing = DtdProcessing.Prohibit,
                        MaxCharactersInDocument = _zip.PartLength(path)
                    });
                    while (reader.Read())
                    {
                        if (reader.Depth > _limits.MaxXmlDepth)
                            return false;
                        if (reader.NodeType == XmlNodeType.Element && IsStyleReference(reader.LocalName, reader.NamespaceURI))
                        {
                            Reserve(reader.GetAttribute("val", reader.NamespaceURI));
                            Reserve(reader.GetAttribute("val", ""));
                            if (occupied.Count == BuiltInStyleKinds.Length) return true;
                        }
                    }
                }
                return true;
            }
            catch (Exception error) when (error is InvalidDataException or IOException or XmlException)
            {
                return false;
            }

            bool ReserveFromXml(XDocument? xml)
            {
                if (xml is null) return false;
                foreach (var element in xml.Descendants())
                {
                    if (!IsStyleReference(element.Name.LocalName, element.Name.NamespaceName)) continue;
                    Reserve((string?)element.Attribute(element.Name.Namespace + "val"));
                    Reserve((string?)element.Attribute("val"));
                    if (occupied.Count == BuiltInStyleKinds.Length) return true;
                }
                return false;
            }

            void Reserve(string? value)
            {
                if (KnownStyle(value?.Trim()) is { } kind)
                    occupied.Add(kind);
            }

            static bool IsPartPath(string path, string? other) => string.Equals(path, other, StringComparison.OrdinalIgnoreCase);
        }

        private IEnumerable<string> OtherStyleStoryPaths()
        {
            var types = _types.Root!;
            var defaults = types.Elements(ContentTypes + "Default").Where(IsStoryType)
                .Select(type => (string?)type.Attribute("Extension")).ToHashSet(StringComparer.OrdinalIgnoreCase);
            return types.Elements(ContentTypes + "Override").Where(IsStoryType)
                .Select(type => ((string?)type.Attribute("PartName"))?.TrimStart('/') ?? "")
                .Concat(_zip.PartPaths.Where(path => defaults.Contains(Path.GetExtension(path).TrimStart('.'))));

            static bool IsStoryType(XElement type) => (string?)type.Attribute("ContentType") is
                "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml" or
                "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml" or
                "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml" or
                "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml" or
                "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml" or
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml";
        }

        private static bool IsStyleReference(string name, string namespaceUri) =>
            namespaceUri is Transitional or Strict &&
            name is "pStyle" or "rStyle" or "tblStyle" or "basedOn" or "next" or "link" or "styleLink" or "numStyleLink" or "style";

        private bool CanChangeStyleDefinitions => !_locked && !_trackChanges && !_hasStylesWithEffects && _displayableDefaults;

        private bool CanEditStyleDefinition(string id) =>
            CanChangeStyleDefinitions && IsEditableStyleId(id) &&
            StyleAllowsDisplay(id, "paragraph") && ReadAlignment(null, id) is not null &&
            ReadStyleInheritance(id) is { } chain && chain.Styles.All(IsSafeStyleDefinition);

        private bool CanEditStyleOutlineLevel(string id, XElement style)
        {
            var name = AttributeValue(style.Element(W("name")));
            return (style.Attribute(W("default")) is not { } marker || IsOff(marker.Value)) &&
                !id.Equals("Normal", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(name, "Normal", StringComparison.OrdinalIgnoreCase) &&
                NativeHeadingLevel(id) is null && NativeHeadingLevel(name) is null &&
                (style.Element(W("pPr"))?.Element(W("outlineLvl")) is not { } outline || ReadNativeOutlineLevel(outline) is not null);
        }

        private bool IsSafeStyleDefinition(XElement style) =>
            !HasOtherNodes(style) && HasUniqueStyleChildren(style) &&
            IsSimpleValue(style.Element(W("basedOn"))) &&
            IsInactiveStyleFlag(style.Element(W("locked"))) && IsInactiveStyleFlag(style.Element(W("autoRedefine"))) &&
            style.Element(W("tblPr")) is null && style.Element(W("tblStylePr")) is null &&
            style.Element(W("trPr")) is null && style.Element(W("tcPr")) is null &&
            IsSafeProperties(style.Element(W("pPr")), name => name is not ("pStyle" or "rPr") && ParagraphProperties.Contains(name)) &&
            IsSafeProperties(style.Element(W("rPr")), name => name is not ("rStyle" or "oMath") && Array.IndexOf(RunPropertyOrder, name) >= 0);

        private bool IsSafeProperties(XElement? properties, Func<string, bool> isSupported) =>
            properties is null || !HasOtherNodes(properties) && HasUniqueStyleChildren(properties) &&
            properties.Attributes().All(attribute => attribute.IsNamespaceDeclaration) &&
            properties.Elements().All(property => property.Name.Namespace == _word && isSupported(property.Name.LocalName));

        private bool IsInactiveStyleFlag(XElement? element) =>
            element is null || !element.Nodes().Any() && IsToggleProperty(element) && IsOff(AttributeValue(element));

        private static bool HasUniqueStyleChildren(XElement element) =>
            element.Elements().GroupBy(child => child.Name).All(group => group.Count() == 1);

        private bool HasApplicableStyle => (_hasApplicableStyle ??= ParagraphStyles().Any(pair =>
            CanEditStyleDefinition(pair.Key) && !HasInheritedNumbering(StyleReference(pair.Key)))) == true;

        private bool CanApplyStyleTo(WordParagraphProjection paragraph) =>
            !paragraph.ReadOnly && paragraph.List is null && !_trackChanges;

        private XElement StyleReference(string id) => new(W("pPr"), ValueElement("pStyle", id));

        internal MemoryStream EditStyle(WordStyleEdit edit)
        {
            if (edit is null || !IsEditableStyleId(edit.Id))
                throw new InvalidDataException("Choose an editable paragraph style in this document.");
            if (!_stylesById.ContainsKey(edit.Id) && KnownStyle(edit.Id) is { } kind && edit.Id == BuiltInStyleId(kind))
                EnsureStylePreviews();
            if (!_stylesById.TryGetValue(edit.Id, out var style) || !CanEditStyleDefinition(edit.Id))
                throw new InvalidDataException("Choose an editable paragraph style in this document.");
            if (style.Parent is null) IncludeStyleDefinition(style);
            return edit.Kind switch
            {
                "applyStyle" when edit.Properties is null && edit.Sources is { Length: > 0 and <= MaxParagraphs } sources =>
                    ApplyParagraphStyle(edit.Id, sources),
                "updateStyle" when edit.Sources is null && edit.Properties is { } properties =>
                    UpdateParagraphStyle(edit.Id, properties),
                _ => throw new InvalidDataException("Choose a supported Word style operation.")
            };
        }

        private MemoryStream ApplyParagraphStyle(string id, int[] sources)
        {
            if (HasInheritedNumbering(StyleReference(id)))
                throw new InvalidDataException("Choose a paragraph style without inherited numbering.");

            var original = Project();
            if (sources.Distinct().Count() != sources.Length ||
                sources.Any(source => (uint)source >= (uint)original.Length || !CanApplyStyleTo(original[source])))
                throw new InvalidDataException("Apply the style to editable body paragraphs outside lists and fields.");

            var changed = false;
            foreach (var source in sources)
            {
                var paragraph = _blocks[source];
                var properties = paragraph.Element(W("pPr"));
                if (ParagraphStyleId(properties) == id)
                    continue;
                properties ??= AddParagraphProperties(paragraph);
                var style = ValueElement("pStyle", id);
                if (properties.Element(W("pStyle")) is { } previous)
                    previous.ReplaceWith(style);
                else
                    properties.AddFirst(style);
                changed = true;
            }
            return changed ? SaveDocumentForEditor() : _zip.UnchangedForEditor();
        }

        private MemoryStream UpdateParagraphStyle(string id, WordStylePropertiesEdit edit)
        {
            ValidateStyleProperties(edit);
            var original = _stylesById[id];
            if (edit.OutlineLevel is not null && !CanEditStyleOutlineLevel(id, original))
                throw new InvalidDataException("Choose a paragraph style with an editable outline level.");
            var updated = new XElement(original);
            WriteStyleParagraphProperties(updated, edit);
            WriteStyleRunProperties(updated, edit);
            if (XNode.DeepEquals(original, updated))
                return _zip.UnchangedForEditor();
            original.ReplaceWith(updated);
            _changes[_stylesPath!] = _styles!;
            return SavePartsForEditor();
        }

        private void WriteStyleParagraphProperties(XElement style, WordStylePropertiesEdit edit)
        {
            if (edit is { Align: null, BeforeTwips: null, AfterTwips: null, LineSpacing: null, LineRule: null,
                KeepNext: null, KeepLines: null, PageBreakBefore: null, Fill: null, LeftBorder: null, BottomBorder: null,
                OutlineLevel: null })
                return;
            var properties = style.Element(W("pPr"));
            if (properties is null)
            {
                properties = new XElement(W("pPr"));
                if (style.Element(W("rPr")) is { } runs)
                    runs.AddBeforeSelf(properties);
                else
                    style.Add(properties);
            }

            if (edit.Align is { } align)
                SetStyleParagraphValue(properties, "jc", NativeAlignment(align));
            if (edit.KeepNext is bool keepNext)
                SetStyleParagraphValue(properties, "keepNext", keepNext ? null : "0");
            if (edit.KeepLines is bool keepLines)
                SetStyleParagraphValue(properties, "keepLines", keepLines ? null : "0");
            if (edit.PageBreakBefore is bool pageBreak)
                SetStyleParagraphValue(properties, "pageBreakBefore", pageBreak ? null : "0");
            if (edit.OutlineLevel is int level)
            {
                var nativeLevel = level == 0 ? NativeBodyOutlineLevel : level - 1;
                SetStyleParagraphValue(properties, "outlineLvl", nativeLevel.ToString(CultureInfo.InvariantCulture));
            }
            if (edit.Fill is { } fill)
            {
                var shading = GetOrAddLayoutProperty(properties, "shd");
                VerifyStyleLeaf(shading, "val", "color", "fill", "themeColor", "themeTint", "themeShade",
                    "themeFill", "themeFillTint", "themeFillShade");
                shading.ReplaceWith(fill == "none" ? ValueElement("shd", "nil") :
                    new XElement(W("shd"), new XAttribute(W("val"), "clear"), new XAttribute(W("fill"), StyleRgb(fill))));
            }
            if (edit.LeftBorder is not null || edit.BottomBorder is not null)
            {
                var borders = GetOrAddLayoutProperty(properties, "pBdr");
                if (!IsSafeProperties(borders, name => Array.IndexOf(ParagraphBorderOrder, name) >= 0))
                    throw new InvalidDataException("Keep unsupported paragraph style borders unchanged.");
                if (edit.LeftBorder is { } left)
                    SetStyleBorder(borders, "left", left);
                if (edit.BottomBorder is { } bottom)
                    SetStyleBorder(borders, "bottom", bottom);
            }

            WriteStyleSpacing(style, properties, edit);
            RemoveEmptyLayoutProperty(properties);
        }

        private void WriteStyleSpacing(XElement style, XElement properties, WordStylePropertiesEdit edit)
        {
            if (edit is { BeforeTwips: null, AfterTwips: null, LineSpacing: null, LineRule: null })
                return;
            var spacing = GetOrAddLayoutProperty(properties, "spacing");
            VerifyStyleLeaf(spacing, "before", "after", "line", "lineRule", "beforeLines", "afterLines",
                "beforeAutospacing", "afterAutospacing");
            var chain = ParagraphPropertyChain(StyleReference(style.Attribute(W("styleId"))!.Value));
            SetSide("before", edit.BeforeTwips);
            SetSide("after", edit.AfterTwips);
            if (edit.LineRule == "inherit")
                ClearLineSpacing(properties);
            else if (edit.LineSpacing is double multiple)
                WriteLineSpacing(properties, (int)ToLineSpacingUnits(multiple), "auto");
            else if (edit.LineTwips is int twips)
                WriteLineSpacing(properties, twips, edit.LineRule!);

            void SetSide(string side, int? twips)
            {
                if (twips is not int value)
                    return;
                var (auto, lines) = SpacingAlternatives(side);
                var automatic = FindParagraphAttribute(chain, "spacing", auto);
                var lineUnits = FindParagraphAttribute(chain, "spacing", lines);
                if (automatic is not null && !IsOff(automatic.Value) ||
                    lineUnits is not null && ReadNumber(lineUnits.Value) != 0)
                    throw new InvalidDataException("Keep automatic and line-based style spacing unchanged.");
                spacing.SetAttributeValue(W(side), value);
            }
        }

        private void SetStyleParagraphValue(XElement properties, string name, string? value)
        {
            var property = GetOrAddLayoutProperty(properties, name);
            VerifyStyleLeaf(property, "val");
            property.SetAttributeValue(W("val"), value);
        }

        private void SetStyleBorder(XElement borders, string name, WordStyleBorderEdit border)
        {
            var replacement = ValueElement(name, border.Width == 0 ? "nil" : "single");
            var existing = borders.Element(W(name));
            if (existing is not null)
                VerifyStyleLeaf(existing, "val", "sz", "space", "color", "themeColor", "themeTint", "themeShade", "shadow", "frame");
            if (border.Width != 0)
            {
                replacement.SetAttributeValue(W("sz"), Math.Round(border.Width * 8, MidpointRounding.AwayFromZero));
                replacement.SetAttributeValue(W("color"), StyleRgb(border.Color!));
                replacement.SetAttributeValue(W("space"), border.Space?.ToString(CultureInfo.InvariantCulture) ??
                    (string?)existing?.Attribute(W("space")));
                replacement.SetAttributeValue(W("shadow"), (string?)existing?.Attribute(W("shadow")));
                replacement.SetAttributeValue(W("frame"), (string?)existing?.Attribute(W("frame")));
            }
            if (existing is not null)
                existing.ReplaceWith(replacement);
            else if (borders.Elements().FirstOrDefault(element => Array.IndexOf(ParagraphBorderOrder, element.Name.LocalName) >
                Array.IndexOf(ParagraphBorderOrder, name)) is { } later)
                later.AddBeforeSelf(replacement);
            else
                borders.Add(replacement);
        }

        private void WriteStyleRunProperties(XElement style, WordStylePropertiesEdit edit)
        {
            if (edit is { Font: null, Size: null, Bold: null, Italic: null, Color: null })
                return;
            var properties = style.Element(W("rPr")) ?? new XElement(W("rPr"));
            if (edit.Font is { } font)
            {
                if (properties.Element(W("rFonts")) is { } fonts)
                    VerifyStyleLeaf(fonts, "ascii", "hAnsi", "eastAsia", "cs", "asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme", "hint");
                WriteFont(properties, font);
            }
            if (edit.Size is double size)
                SetValue("sz", ValueElement("sz", Math.Round(size * 2, MidpointRounding.AwayFromZero)
                    .ToString(CultureInfo.InvariantCulture)));
            if (edit.Bold is bool bold)
                SetValue("b", Toggle("b", bold, hasSource: true)!);
            if (edit.Italic is bool italic)
                SetValue("i", Toggle("i", italic, hasSource: true)!);
            if (edit.Color is { } color)
                SetValue("color", ValueElement("color", StyleRgb(color)), "themeColor", "themeTint", "themeShade");
            if (properties.Parent is null)
                style.Add(properties);

            void SetValue(string name, XElement value, params string[] otherAttributes)
            {
                if (properties.Element(W(name)) is { } existing)
                    VerifyStyleLeaf(existing, ["val", .. otherAttributes]);
                SetRunProperty(properties, name, value);
            }
        }

        private void VerifyStyleLeaf(XElement element, params string[] attributes)
        {
            if (element.Nodes().Any() || element.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                (attribute.Name.Namespace != _word || !attributes.Contains(attribute.Name.LocalName, StringComparer.Ordinal))))
                throw new InvalidDataException("Keep unsupported paragraph style properties unchanged.");
        }

        private static string StyleRgb(string color) => color[1..].ToUpperInvariant();
    }
}
