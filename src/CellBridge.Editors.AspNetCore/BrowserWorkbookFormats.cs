using System.Globalization;
using System.Text.Json.Serialization;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserCellFormat(
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] bool? Bold = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] bool? Italic = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Color = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Fill = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? NumberFormat = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] uint? NumberFormatId = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] uint? FillId = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? FillFingerprint = null)
{
    internal bool IsEmpty => Bold is null && Italic is null && Color is null && Fill is null && NumberFormat is null &&
        NumberFormatId is null && FillId is null && FillFingerprint is null;
}

internal sealed record BrowserCellAppearance(
    string? FontName = null, double? FontSize = null, bool Underline = false, bool Strike = false,
    string? Horizontal = null, string? Vertical = null, bool Wrap = false, int Indent = 0,
    string? Top = null, string? Right = null, string? Bottom = null, string? Left = null, string? NumberCode = null);

internal sealed class BrowserWorkbookFormats(ExcelPackage workbook)
{
    private const string CurrencyCode = """[$$-409]#,##0.00""";
    private const string DateCode = "yyyy-mm-dd";
    private static readonly XNamespace Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly string[] ThemeNames =
        ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
    private static readonly string[] IndexedPalette =
    [
        "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
        "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
        "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
        "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
        "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
        "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
        "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
        "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333"
    ];
    private static readonly string[] CollectionOrder =
        ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst"];
    private static readonly string[] FontPropertyOrder =
        ["b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign", "sz", "color", "name", "family", "charset", "scheme"];

    private readonly ExcelPackage _workbook = workbook;
    private readonly Dictionary<uint, BrowserCellFormat?> _read = [];
    private readonly Dictionary<uint, BrowserCellAppearance?> _appearance = [];
    private readonly Dictionary<uint, string> _fillFingerprints = [];
    private readonly Dictionary<(uint Style, BrowserCellFormat Format), uint> _patches = [];
    private readonly Dictionary<string, uint> _outputNumberFormatIds = new(StringComparer.Ordinal);
    private XElement? _root;
    private XElement Root => _root ??= _workbook.StylesRoot ?? new XElement(S + "styleSheet");
    private ExcelStyles Existing => _workbook.Styles;
    private WorkbookColor[]? _indexedColors;
    private WorkbookColor[]? _themeColors;
    private StyleRecords? _fonts;
    private StyleRecords? _fills;
    private StyleRecords? _cellFormats;
    private Dictionary<uint, string>? _numberFormats;
    private bool _initialized;
    private bool _changed;

    internal BrowserCellFormat? Validate(BrowserCellFormat? format)
    {
        if (format is null || format.IsEmpty)
            return null;
        if (format.NumberFormat is not (null or "general" or "number" or "percent" or "currency" or "date"))
            throw new InvalidDataException("Choose General, Number, Percent, Currency, or Date.");
        if (format.NumberFormatId is { } numberId &&
            (format.NumberFormat is null or "general" || format.NumberFormat != ReadNumberFormat(numberId)))
            throw new InvalidDataException("Choose a workbook number format ID that matches the number format.");
        if (format.Fill == "unsupported")
        {
            if (format.FillId is not { } fillId || format.FillFingerprint is not { } fingerprint ||
                Existing.FillRecord(fillId) is not { } fill || ReadFill(fill) != "unsupported" ||
                fingerprint != ReadFillFingerprint(fillId, fill))
                throw new InvalidDataException("Choose an unsupported fill that matches the current workbook definition.");
        }
        else if (format.FillId is not null || format.FillFingerprint is not null)
        {
            throw new InvalidDataException("Send a fill ID and fingerprint only when restoring an unsupported workbook fill.");
        }
        return format with
        {
            Color = ValidateColor(format.Color),
            Fill = format.Fill is "none" or "unsupported" ? format.Fill : ValidateColor(format.Fill)
        };
    }

    private static string? ValidateColor(string? color)
    {
        if (color is null)
            return null;
        if (color.Length != 7 || color[0] != '#' || !IsHex(color[1..]))
            throw new InvalidDataException("Use a color in #RRGGBB format.");
        return color.ToUpperInvariant();
    }

    internal BrowserCellFormat? Read(uint style)
    {
        if (_read.TryGetValue(style, out var cached))
            return cached;
        var font = Existing.Font(style);
        var fillId = Existing.FillId(style);
        var fillRecord = Existing.FillRecord(fillId);
        var fill = ReadFill(fillRecord);
        var numberId = Existing.NumberFormatId(style);
        var numberFormat = ReadNumberFormat(numberId);
        var format = new BrowserCellFormat(
            FontFlag(font, "b") ? true : null,
            FontFlag(font, "i") ? true : null,
            ReadColor(font?.Element(S + "color")),
            fill,
            numberFormat,
            numberFormat is null or "custom" ? null : numberId,
            fill == "unsupported" ? fillId : null,
            fill == "unsupported" ? ReadFillFingerprint(fillId, fillRecord!) : null);
        _workbook.Charge(160);
        var result = format.IsEmpty ? null : format;
        _read.Add(style, result);
        return result;
    }

    internal BrowserCellAppearance? ReadAppearance(uint style)
    {
        if (_appearance.TryGetValue(style, out var cached))
            return cached;

        var font = Existing.Font(style);
        var name = (string?)font?.Element(S + "name")?.Attribute("val");
        var points = (double?)font?.Element(S + "sz")?.Attribute("val");
        var underline = font?.Element(S + "u") is { } line && (string?)line.Attribute("val") != "none";
        var alignment = Existing.Alignment(style);
        var horizontal = (string?)alignment?.Attribute("horizontal");
        var vertical = (string?)alignment?.Attribute("vertical");
        var border = Existing.Border(style);
        var numberId = Existing.NumberFormatId(style);
        var numberCode = Existing.NumberFormatCode(numberId) ?? (numberId switch
        {
            1 => "0",
            3 => "#,##0",
            9 => "0%",
            _ => null
        });
        var result = new BrowserCellAppearance(
            name is { Length: > 0 and <= 128 } ? name : null,
            points is >= 1 and <= 409 ? points : null,
            underline, FontFlag(font, "strike"),
            horizontal switch { "left" or "right" or "center" or "justify" => horizontal, "centerContinuous" => "center", _ => null },
            vertical is "top" or "center" or "bottom" ? vertical : null,
            IsTrue(alignment?.Attribute("wrapText")),
            Math.Clamp((int?)alignment?.Attribute("indent") ?? 0, 0, 250),
            ReadBorder(border, "top"), ReadBorder(border, "right"), ReadBorder(border, "bottom"), ReadBorder(border, "left"),
            ReadNumberFormat(numberId) == "custom" && numberCode is { Length: <= 64 } ? numberCode : null);
        _workbook.Charge(256 + ((result.FontName?.Length ?? 0) + (result.NumberCode?.Length ?? 0)) * 2L);
        if (result == new BrowserCellAppearance())
            result = null;
        _appearance.Add(style, result);
        return result;
    }

    private string? ReadBorder(XElement? borders, string name)
    {
        var border = borders?.Element(S + name);
        var stroke = (string?)border?.Attribute("style") switch
        {
            "hair" or "thin" => "1px solid",
            "medium" => "2px solid",
            "thick" => "3px solid",
            "double" => "3px double",
            "dotted" => "1px dotted",
            "dashed" or "dashDot" or "dashDotDot" => "1px dashed",
            "mediumDashed" or "mediumDashDot" or "mediumDashDotDot" or "slantDashDot" => "2px dashed",
            _ => null
        };
        return stroke is null ? null : stroke + " " + (ReadColor(border?.Element(S + "color")) ?? "#000000");
    }

    private string ReadFillFingerprint(uint id, XElement fill)
    {
        if (!_fillFingerprints.TryGetValue(id, out var fingerprint))
        {
            _workbook.Charge(192);
            Span<bool> themeReferences = stackalloc bool[ThemeNames.Length];
            Span<bool> indexedReferences = stackalloc bool[IndexedPalette.Length];
            themeReferences.Clear();
            indexedReferences.Clear();
            foreach (var color in fill.Descendants())
                if (color.Name.Namespace == S && color.Name.LocalName is "fgColor" or "bgColor" or "color")
                    ResolveColor(color, themeReferences, indexedReferences);

            var fillSignature = ExcelStyles.Signature(fill);
            var definition = new XElement("fill", new XAttribute("signature", fillSignature));
            AddColorDependencies(definition, "theme", themeReferences, _themeColors);
            AddColorDependencies(definition, "indexed", indexedReferences, _indexedColors);
            fingerprint = (definition.HasElements ? ExcelStyles.Signature(definition) : fillSignature).ToLowerInvariant();
            _fillFingerprints.Add(id, fingerprint);
        }
        return fingerprint;
    }

    private static void AddColorDependencies(XElement fill, XName name, ReadOnlySpan<bool> references, WorkbookColor[]? colors)
    {
        if (colors is null)
            return;
        for (var index = 0; index < references.Length; index++)
            if (references[index])
                fill.Add(new XElement(name, new XAttribute("index", index),
                    new XAttribute("definition", colors[index].Signature), new XAttribute("rgb", colors[index].Rgb ?? "")));
    }

    private string? ReadFill(XElement? fill)
    {
        if (fill?.Name != S + "fill" || !fill.HasElements)
            return null;
        if (fill.Elements().FirstOrDefault() is not { } pattern || pattern.Name != S + "patternFill" ||
            pattern.ElementsAfterSelf().Any())
            return "unsupported";
        return (string?)pattern.Attribute("patternType") switch
        {
            null or "none" => null,
            "solid" => ReadColor(pattern.Element(S + "fgColor")) ?? "unsupported",
            _ => "unsupported"
        };
    }

    private string? ReadNumberFormat(uint id)
    {
        if (Existing.NumberFormatCode(id) is { } code)
        {
            if (string.Equals(code, "General", StringComparison.OrdinalIgnoreCase))
                return null;
            if (string.Equals(code, DateCode, StringComparison.OrdinalIgnoreCase))
                return "date";
            return code switch
            {
                "0.00" or "#,##0.00" => "number",
                "0.00%" => "percent",
                CurrencyCode or "\"$\"#,##0.00" or "$#,##0.00" => "currency",
                _ => "custom"
            };
        }

        return id switch
        {
            0 => null,
            2 or 4 => "number",
            7 or 8 => "currency",
            10 => "percent",
            14 or 15 or 16 or 17 => "date",
            _ => "custom"
        };
    }

    internal uint Patch(uint style, BrowserCellFormat format)
    {
        if (_patches.TryGetValue((style, format), out var cached))
            return cached;

        var font = Existing.Font(style);
        var bold = format.Bold is { } b && b != FontFlag(font, "b");
        var italic = format.Italic is { } i && i != FontFlag(font, "i");
        var color = format.Color is { } c && !SameRgb(font?.Element(S + "color"), c);
        var originalFillId = Existing.FillId(style);
        var sourceFill = Existing.FillRecord(originalFillId);
        var pattern = sourceFill?.Element(S + "patternFill");
        var patternType = (string?)pattern?.Attribute("patternType");
        var fill = format.Fill switch
        {
            null => false,
            "none" => ReadFill(sourceFill) is not null,
            "unsupported" => originalFillId != format.FillId,
            _ => patternType != "solid" || ReadFill(sourceFill) == "unsupported" ||
                !SameRgb(pattern?.Element(S + "fgColor"), format.Fill)
        };
        var originalNumberId = Existing.NumberFormatId(style);
        var number = format.NumberFormatId is { } wantedNumberId ? originalNumberId != wantedNumberId : format.NumberFormat switch
        {
            "general" => originalNumberId != 0,
            "number" => originalNumberId != 2,
            "percent" => originalNumberId != 10,
            "currency" => Existing.NumberFormatCode(originalNumberId) != CurrencyCode,
            "date" => !string.Equals(Existing.NumberFormatCode(originalNumberId), DateCode, StringComparison.OrdinalIgnoreCase),
            _ => false
        };
        if (!bold && !italic && !color && !fill && !number)
        {
            _patches.Add((style, format), style);
            return style;
        }

        EnsureDefaults();
        var xf = Clone(Existing.CellFormat(style) ?? _cellFormats!.First);
        if (bold || italic || color)
        {
            var updated = Clone(font ?? _fonts!.First);
            if (bold)
                SetFontFlag(updated, "b", format.Bold!.Value);
            if (italic)
                SetFontFlag(updated, "i", format.Italic!.Value);
            if (color)
            {
                var rgb = RgbElement("color", format.Color!);
                if (updated.Element(S + "color") is { } existing)
                    existing.ReplaceWith(rgb);
                else
                    InsertInOrder(updated, rgb, FontPropertyOrder);
            }
            SetComponent(xf, "fontId", "applyFont", _fonts!.AddOrReuse(updated));
        }
        if (fill)
        {
            var id = format.FillId ?? _fills!.AddOrReuse(format.Fill == "none" ? Pattern("none") :
                Pattern("solid", RgbElement("fgColor", format.Fill!)));
            SetComponent(xf, "fillId", "applyFill", id);
        }
        if (number)
        {
            var id = format.NumberFormatId ?? (format.NumberFormat switch
            {
                "number" => 2u,
                "percent" => 10u,
                "currency" => AddOrReuseNumberFormat(CurrencyCode),
                "date" => AddOrReuseNumberFormat(DateCode),
                _ => 0u
            });
            SetComponent(xf, "numFmtId", "applyNumberFormat", id);
        }

        var index = _cellFormats!.AddOrReuse(xf);
        _patches.Add((style, format), index);
        return index;
    }

    internal void Save()
    {
        if (_changed)
            _workbook.SaveStyles(Root);
    }

    private static bool FontFlag(XElement? font, string name) =>
        font?.Element(S + name) is { } flag && (string?)flag.Attribute("val") is not ("0" or "false");

    private static void SetFontFlag(XElement font, string name, bool enabled)
    {
        var flag = font.Element(S + name);
        if (!enabled)
            flag?.Remove();
        else if (flag is not null)
            flag.SetAttributeValue("val", null);
        else
            InsertInOrder(font, new XElement(S + name), FontPropertyOrder);
    }

    private static void SetComponent(XElement xf, string id, string apply, uint value)
    {
        xf.SetAttributeValue(id, value);
        xf.SetAttributeValue(apply, "1");
    }

    private XElement Clone(XElement element)
    {
        _workbook.Charge(element.DescendantsAndSelf().Sum(node => 128L + node.Attributes().Count() * 96L +
            node.Nodes().Count() * 48L + node.Attributes().Sum(attribute => 2L * attribute.Value.Length) +
            node.Nodes().OfType<XText>().Sum(text => 2L * text.Value.Length)));
        return new XElement(element);
    }

    private static XElement RgbElement(string name, string color) =>
        new(S + name, new XAttribute("rgb", "FF" + color[1..]));

    private static XElement Pattern(string type, XElement? foreground = null) =>
        new(S + "fill", new XElement(S + "patternFill", new XAttribute("patternType", type), foreground));

    private void EnsureDefaults()
    {
        if (_initialized)
            return;
        var fonts = Ensure("fonts", new XElement(S + "font", new XElement(S + "sz", new XAttribute("val", 11)),
            new XElement(S + "name", new XAttribute("val", "Calibri"))));
        var fills = Ensure("fills", Pattern("none"), Pattern("gray125"));
        Ensure("borders", new XElement(S + "border"));
        Ensure("cellStyleXfs", DefaultXf());
        var cells = Ensure("cellXfs", DefaultXf(new XAttribute("xfId", 0)));
        if (_workbook.StylesRoot is null)
            Ensure("cellStyles", new XElement(S + "cellStyle", new XAttribute("name", "Normal"),
                new XAttribute("xfId", 0), new XAttribute("builtinId", 0)));
        _fonts = new StyleRecords(this, fonts, S + "font", 512);
        _fills = new StyleRecords(this, fills, S + "fill", 256);
        _cellFormats = new StyleRecords(this, cells, S + "xf", 65_490);
        _initialized = true;
    }

    private static XElement DefaultXf(XAttribute? baseStyle = null) => new(S + "xf",
        new XAttribute("numFmtId", 0), new XAttribute("fontId", 0), new XAttribute("fillId", 0),
        new XAttribute("borderId", 0), baseStyle);

    private XElement Ensure(string name, params XElement[] defaults)
    {
        var collection = Root.Elements(S + name).SingleOrDefault();
        if (collection is null)
        {
            collection = new XElement(S + name);
            InsertInOrder(Root, collection, CollectionOrder);
            _changed = true;
        }
        if (!collection.HasElements && defaults.Length > 0)
        {
            collection.Add(defaults);
            collection.SetAttributeValue("count", defaults.Length);
            _changed = true;
        }
        return collection;
    }

    private static void InsertInOrder(XElement parent, XElement child, string[] order)
    {
        var position = Array.IndexOf(order, child.Name.LocalName);
        var following = parent.Elements().FirstOrDefault(element =>
            element.Name.Namespace == S && Array.IndexOf(order, element.Name.LocalName) > position);
        if (following is null)
            parent.Add(child);
        else
            following.AddBeforeSelf(child);
    }

    private uint AddOrReuseNumberFormat(string code)
    {
        if (!_outputNumberFormatIds.TryGetValue(code, out var id))
            _outputNumberFormatIds.Add(code, id = FindOrAddNumberFormat(code));
        return id;
    }

    private uint FindOrAddNumberFormat(string code)
    {
        var collection = Ensure("numFmts");
        _numberFormats ??= collection.Elements(S + "numFmt").ToDictionary(
            format => (uint)format.Attribute("numFmtId")!, format => Required(format, "formatCode"));
        foreach (var (existingId, existingCode) in _numberFormats)
            if (existingId >= 164 && string.Equals(existingCode, code, StringComparison.OrdinalIgnoreCase))
                return existingId;
        if (collection.Elements().Any(element => element.Name != S + "numFmt"))
            throw new InvalidDataException("Open this stylesheet in Excel to edit its number formats.");
        var id = 164u;
        while (_numberFormats.ContainsKey(id))
            id++;
        collection.Add(new XElement(S + "numFmt", new XAttribute("numFmtId", id), new XAttribute("formatCode", code)));
        _numberFormats.Add(id, code);
        collection.SetAttributeValue("count", _numberFormats.Count);
        _changed = true;
        return id;
    }

    private sealed class StyleRecords(BrowserWorkbookFormats owner, XElement collection, XName name, int maximum)
    {
        private Dictionary<XNode, uint>? _indices;
        private uint _count;
        internal XElement First => collection.Element(name) ??
            throw new InvalidDataException("The workbook is missing its default style record.");

        internal uint AddOrReuse(XElement record)
        {
            if (_indices is null)
            {
                var indices = new Dictionary<XNode, uint>(XNode.EqualityComparer);
                foreach (var element in collection.Elements())
                {
                    if (element.Name != name)
                        throw new InvalidDataException("Open this stylesheet in Excel to edit its style records.");
                    indices.TryAdd(element, _count++);
                    owner._workbook.Charge(64);
                }
                _indices = indices;
            }
            if (_indices.TryGetValue(record, out var existing))
                return existing;
            if (_count >= maximum)
                throw new InvalidDataException("This workbook has reached the browser's style record limit.");

            var index = _count++;
            collection.Add(record);
            collection.SetAttributeValue("count", _count);
            _indices.Add(record, index);
            owner._changed = true;
            return index;
        }
    }

    internal string? ReadColor(XElement? color)
    {
        if (color is null || ResolveColor(color) is not { } rgb)
            return null;
        return "#" + Tint(rgb, (string?)color.Attribute("tint"));
    }

    internal BrowserTableThemeColors? ReadTableThemeColors(string? style)
    {
        var (accent, defaultRgb) = style switch
        {
            "TableStyleMedium2" or "TableStyleMedium9" => (4, "156082"),
            "TableStyleMedium4" => (6, "196B24"),
            _ => (-1, ""),
        };
        if (accent < 0)
            return null;

        _themeColors ??= ReadThemeColors();
        if (_themeColors[accent].Rgb is not { } rgb || rgb == defaultRgb)
            return null;

        var light = "#" + Tint(rgb, "0.8");
        return style == "TableStyleMedium9"
            ? new("#" + rgb, "#" + Tint(rgb, "0.6"), light)
            : new("#" + rgb, light);
    }

    private string? ResolveColor(XElement color, Span<bool> themeReferences = default, Span<bool> indexedReferences = default)
    {
        if (IsTrue(color.Attribute("auto")))
            return null;
        if (Rgb((string?)color.Attribute("rgb")) is { } rgb)
            return rgb;
        if (uint.TryParse((string?)color.Attribute("theme"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var themeIndex) &&
            themeIndex < ThemeNames.Length)
        {
            _themeColors ??= ReadThemeColors();
            // Excel can use the theme slot even when the browser cannot render it.
            if (!themeReferences.IsEmpty)
                themeReferences[(int)themeIndex] = true;
            if (_themeColors[themeIndex].Rgb is { } themeRgb)
                return themeRgb;
        }
        if (!uint.TryParse((string?)color.Attribute("indexed"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var index))
            return null;
        if (index >= IndexedPalette.Length)
            return index switch { 64 => "000000", 65 => "FFFFFF", _ => null };

        _indexedColors ??= ReadIndexedColors();
        if (!indexedReferences.IsEmpty)
            indexedReferences[(int)index] = true;
        return _indexedColors[index].Rgb;
    }

    private WorkbookColor[] ReadIndexedColors()
    {
        var definitions = Root.Element(S + "colors")?.Element(S + "indexedColors")?.Elements(S + "rgbColor")
            .Take(IndexedPalette.Length).ToArray() ?? [];
        return IndexedPalette.Select((fallback, index) =>
        {
            var definition = index < definitions.Length ? definitions[index] : null;
            return new WorkbookColor(Rgb((string?)definition?.Attribute("rgb")) ?? fallback, definition);
        }).ToArray();
    }

    private WorkbookColor[] ReadThemeColors()
    {
        var scheme = _workbook.ThemeRoot?.Element(Drawing + "themeElements")?.Element(Drawing + "clrScheme");
        return ThemeNames.Select(name =>
        {
            var definition = scheme?.Element(Drawing + name);
            var color = definition?.Elements().FirstOrDefault();
            var rgb = color?.Name.LocalName switch
            {
                "srgbClr" => Rgb((string?)color.Attribute("val")),
                "sysClr" => Rgb((string?)color.Attribute("lastClr")),
                _ => name switch { "lt1" => "FFFFFF", "dk1" => "000000", _ => null }
            };
            return new WorkbookColor(rgb, definition);
        }).ToArray();
    }

    private struct WorkbookColor(string? rgb, XElement? definition)
    {
        private string? _signature;

        internal string? Rgb => rgb;
        internal string Signature => _signature ??= definition is null ? "" : ExcelStyles.Signature(definition);
    }

    private static bool SameRgb(XElement? element, string color) =>
        Rgb((string?)element?.Attribute("rgb")) is { } rgb && color.AsSpan(1).SequenceEqual(rgb) &&
        ((string?)element!.Attribute("tint") is null ||
         (double.TryParse((string?)element.Attribute("tint"), CultureInfo.InvariantCulture, out var tint) && tint == 0));

    private static bool IsHex(string value) => value.All(char.IsAsciiHexDigit);

    private static string? Rgb(string? value) =>
        value is { Length: 6 or 8 } && IsHex(value) ? value[^6..].ToUpperInvariant() : null;

    private static string Tint(string rgb, string? text)
    {
        if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var tint) ||
            !double.IsFinite(tint) || tint is < -1 or > 1 || tint == 0)
            return rgb;

        var packed = int.Parse(rgb, NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        var red = (packed >> 16) / 255d;
        var green = ((packed >> 8) & 255) / 255d;
        var blue = (packed & 255) / 255d;
        var light = (Math.Max(red, Math.Max(green, blue)) + Math.Min(red, Math.Min(green, blue))) / 2;
        var target = tint < 0 ? light * (1 + tint) : light + (1 - light) * tint;

        // Change HSL lightness while keeping hue and saturation.
        var range = Math.Min(light, 1 - light);
        var scale = range == 0 ? 0 : Math.Min(target, 1 - target) / range;
        int Channel(double channel) => (int)Math.Round((target + (channel - light) * scale) * 255,
            MidpointRounding.AwayFromZero);
        return $"{Channel(red):X2}{Channel(green):X2}{Channel(blue):X2}";
    }
}
