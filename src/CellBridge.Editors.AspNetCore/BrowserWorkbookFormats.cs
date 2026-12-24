using System.Globalization;
using System.Text;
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
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? FillFingerprint = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] bool? Underline = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] bool? Strike = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] bool? Wrap = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Horizontal = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Vertical = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? FontName = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull), JsonNumberHandling(JsonNumberHandling.Strict)] double? FontSize = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull), JsonNumberHandling(JsonNumberHandling.Strict)] int? Decimals = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Currency = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] bool? Grouped = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? NumberCode = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull), JsonNumberHandling(JsonNumberHandling.Strict)] int? Indent = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserBorderSide? BorderTop = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserBorderSide? BorderRight = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserBorderSide? BorderBottom = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserBorderSide? BorderLeft = null)
{
    internal bool IsEmpty => Bold is null && Italic is null && Color is null && Fill is null && NumberFormat is null &&
        NumberFormatId is null && FillId is null && FillFingerprint is null &&
        Underline is null && Strike is null && Wrap is null && Horizontal is null && Vertical is null &&
        FontName is null && FontSize is null && Decimals is null && Currency is null && Grouped is null &&
        NumberCode is null && Indent is null && BorderTop is null && BorderRight is null &&
        BorderBottom is null && BorderLeft is null;
}

internal sealed record BrowserCellAppearance(
    string? FontName = null, double? FontSize = null, bool Underline = false, bool Strike = false,
    string? Horizontal = null, string? Vertical = null, bool Wrap = false, int Indent = 0,
    string? Top = null, string? Right = null, string? Bottom = null, string? Left = null, string? NumberCode = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool NumberCodeEditable = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] uint? NumberFormatId = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserBorderSide? BorderTop = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserBorderSide? BorderRight = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserBorderSide? BorderBottom = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserBorderSide? BorderLeft = null);

internal sealed partial class BrowserWorkbookFormats(ExcelPackage workbook)
{
    private const int DefaultDecimals = 2;
    private const int MaxDecimals = 15;
    private const int MaxIndent = 250;
    private const string DateCode = "yyyy-mm-dd";
    private static readonly Dictionary<string, string> CurrencyPrefixes = new(StringComparer.Ordinal)
    {
        ["USD"] = "[$$-409]", ["EUR"] = "\"€\"", ["GBP"] = "\"£\"", ["DKK"] = "\"DKK \"",
        ["SEK"] = "\"SEK \"", ["NOK"] = "\"NOK \"", ["JPY"] = "\"JPY \"", ["CAD"] = "\"CAD \"",
        ["AUD"] = "\"AUD \"", ["CHF"] = "\"CHF \"", ["INR"] = "\"₹\"", ["CNY"] = "\"CNY \""
    };
    private static readonly Dictionary<string, string> CurrencyByPrefix = GetCurrencyByPrefix();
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
    private static readonly string[] CellFormatPropertyOrder = ["alignment", "protection", "extLst"];
    internal static readonly BrowserCellAppearance EmptyAppearance = new();

    private readonly ExcelPackage _workbook = workbook;
    private readonly Dictionary<uint, BrowserCellFormat?> _read = [];
    private readonly Dictionary<uint, BrowserCellAppearance?> _appearance = [];
    private readonly Dictionary<uint, string> _fillFingerprints = [];
    private readonly Dictionary<(uint Style, BrowserCellFormat Format), uint> _patches = [];
    private readonly Dictionary<(string Code, bool Exact), uint> _outputNumberFormatIds = [];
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
        if (format.Horizontal is not (null or "general" or "left" or "center" or "right" or "justify"))
            throw new InvalidDataException("Choose General, Left, Center, Right, or Justify for horizontal alignment.");
        if (format.Vertical is not (null or "top" or "center" or "bottom"))
            throw new InvalidDataException("Choose Top, Center, or Bottom for vertical alignment.");
        if (format.Indent is < 0 or > MaxIndent)
            throw new InvalidDataException("Use an indentation level from 0 to 250.");
        if (format.FontName is { Length: > 0 } fontName && !IsPlainFontName(fontName))
            throw new InvalidDataException("Use a plain font name of 1 to 128 characters.");
        if (format.FontSize is { } size && size != 0 && !IsFontSize(size))
            throw new InvalidDataException("Use a font size from 1 to 409 points, or 0 to reset it.");
        if (format.NumberFormat is not (null or "general" or "number" or "percent" or "currency" or "date" or "custom"))
            throw new InvalidDataException("Choose General, Number, Percent, Currency, Date, or Custom.");
        if (format.NumberFormat == "custom")
        {
            if (!IsEditableNumberCode(format.NumberCode))
                throw new InvalidDataException("Use a supported custom number format code of up to 64 characters.");
            if (format.NumberFormatId is { } customId && Existing.NumberFormatCode(customId) != format.NumberCode)
                throw new InvalidDataException("Choose a workbook number format ID that matches the custom code.");
        }
        else if (format.NumberCode is not null)
            throw new InvalidDataException("Send a format code only with Custom.");
        if (format.Decimals is { } decimals && (decimals is < 0 or > MaxDecimals ||
            format.NumberFormat is not ("number" or "percent" or "currency")))
            throw new InvalidDataException("Use 0 to 15 decimal places with Number, Percent, or Currency.");
        if (format.Currency is { } currency && (format.NumberFormat != "currency" || !CurrencyPrefixes.ContainsKey(currency)))
            throw new InvalidDataException("Choose a supported currency code with Currency.");
        if (format.Grouped is not null && format.NumberFormat is not ("number" or "percent"))
            throw new InvalidDataException("Use a thousands separator with Number or Percent.");
        if (format.NumberFormat != "custom" && format.NumberFormatId is { } numberId)
        {
            var existing = ReadNumberStyle(numberId);
            if (format.NumberFormat is null or "general" || format.NumberFormat != existing.Kind ||
                format.Decimals is not null && format.Decimals != existing.Decimals ||
                format.Grouped is not null && format.Grouped != existing.Grouped ||
                format.Currency is not null && format.Currency != existing.Currency)
                throw new InvalidDataException("Choose a workbook number format ID that matches the number format.");
        }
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
            Fill = format.Fill is "none" or "unsupported" ? format.Fill : ValidateColor(format.Fill),
            BorderTop = ValidateBorderSide("top", format.BorderTop),
            BorderRight = ValidateBorderSide("right", format.BorderRight),
            BorderBottom = ValidateBorderSide("bottom", format.BorderBottom),
            BorderLeft = ValidateBorderSide("left", format.BorderLeft)
        };
    }

    private static bool IsPlainFontName(string name)
    {
        if (name.Length > 128 || char.IsWhiteSpace(name[0]) || char.IsWhiteSpace(name[^1]))
            return false;
        var hasLetterOrDigit = false;
        foreach (var rune in name.EnumerateRunes())
        {
            if (Rune.IsLetterOrDigit(rune))
                hasLetterOrDigit = true;
            else if (Rune.GetUnicodeCategory(rune) is UnicodeCategory.NonSpacingMark or
                UnicodeCategory.SpacingCombiningMark or UnicodeCategory.EnclosingMark ||
                rune.IsAscii && " ._-'&+@()".Contains((char)rune.Value))
                continue;
            else
                return false;
        }
        return hasLetterOrDigit;
    }

    private static bool IsFontSize(double size) => size is >= 1 and <= 409;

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
        var number = ReadNumberStyle(numberId);
        var format = new BrowserCellFormat(
            FontFlag(font, "b") ? true : null,
            FontFlag(font, "i") ? true : null,
            ReadColor(font?.Element(S + "color")),
            fill,
            number.Kind,
            number.Kind is null or "custom" ? null : numberId,
            fill == "unsupported" ? fillId : null,
            fill == "unsupported" ? ReadFillFingerprint(fillId, fillRecord!) : null,
            Decimals: number.Decimals == DefaultDecimals ? null : number.Decimals,
            Currency: number.Currency);
        _workbook.Charge(176);
        var result = format.IsEmpty ? null : format;
        _read.Add(style, result);
        return result;
    }

    internal BrowserCellAppearance? ReadAppearance(uint style)
    {
        if (_appearance.TryGetValue(style, out var cached))
            return cached;

        var font = Existing.Font(style);
        var name = FontName(font);
        var points = FontSize(font);
        var alignment = Existing.Alignment(style);
        var horizontal = (string?)alignment?.Attribute("horizontal");
        var vertical = (string?)alignment?.Attribute("vertical");
        var border = Existing.Border(style);
        var numberId = Existing.NumberFormatId(style);
        var number = ReadNumberStyle(numberId);
        var numberCode = number.Kind == "custom"
            ? Existing.NumberFormatCode(numberId)
            : number.Grouped && number.Kind is ("number" or "percent") ? NumberCode(number) : null;
        var editableNumberCode = number.Kind == "custom" && IsEditableNumberCode(numberCode);
        var result = new BrowserCellAppearance(
            name is { Length: > 0 and <= 128 } ? name : null,
            points is { } size && IsFontSize(size) ? size : null,
            IsUnderlined(font), FontFlag(font, "strike"),
            horizontal switch { "left" or "right" or "center" or "justify" => horizontal, "centerContinuous" => "center", _ => null },
            vertical is "top" or "center" or "bottom" ? vertical : null,
            IsTrue(alignment?.Attribute("wrapText")),
            (int)Math.Min(ReadIndent(alignment), MaxIndent),
            ReadBorder(border, "top"), ReadBorder(border, "right"), ReadBorder(border, "bottom"), ReadBorder(border, "left"),
            numberCode is { Length: <= MaxNumberCodeLength } ? numberCode : null,
            editableNumberCode, editableNumberCode ? numberId : null,
            ReadBorderSide(border, "top"), ReadBorderSide(border, "right"),
            ReadBorderSide(border, "bottom"), ReadBorderSide(border, "left"));
        _workbook.Charge(256 + ((result.FontName?.Length ?? 0) + (result.NumberCode?.Length ?? 0)) * 2L);
        if (result == EmptyAppearance)
            result = null;
        _appearance.Add(style, result);
        return result;
    }

    private string? ReadBorder(XElement? borders, string name)
    {
        var border = borders?.Element(S + name);
        var stroke = BorderStroke((string?)border?.Attribute("style"));
        return stroke is null ? null : stroke + " " + (ReadColor(border?.Element(S + "color")) ?? "#000000");
    }

    private string ReadFillFingerprint(uint id, XElement fill)
    {
        if (!_fillFingerprints.TryGetValue(id, out var fingerprint))
        {
            _workbook.Charge(192);
            fingerprint = ColorDependentFingerprint(fill);
            _fillFingerprints.Add(id, fingerprint);
        }
        return fingerprint;
    }

    private string ColorDependentFingerprint(XElement component)
    {
        Span<bool> themeReferences = stackalloc bool[ThemeNames.Length];
        Span<bool> indexedReferences = stackalloc bool[IndexedPalette.Length];
        themeReferences.Clear();
        indexedReferences.Clear();
        foreach (var color in component.Descendants())
            if (color.Name.Namespace == S && color.Name.LocalName is "fgColor" or "bgColor" or "color")
                ResolveColor(color, themeReferences, indexedReferences);

        var signature = ExcelStyles.Signature(component);
        var definition = new XElement(component.Name.LocalName, new XAttribute("signature", signature));
        AddColorDependencies(definition, "theme", themeReferences, _themeColors);
        AddColorDependencies(definition, "indexed", indexedReferences, _indexedColors);
        return (definition.HasElements ? ExcelStyles.Signature(definition) : signature).ToLowerInvariant();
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

    private readonly record struct NumberStyle(string? Kind, int? Decimals = null, string? Currency = null, bool Grouped = false);

    private static Dictionary<string, string> GetCurrencyByPrefix()
    {
        var currencies = CurrencyPrefixes.ToDictionary(entry => entry.Value, entry => entry.Key, StringComparer.Ordinal);
        currencies.Add("$", "USD");
        currencies.Add("\"$\"", "USD");
        return currencies;
    }

    private NumberStyle ReadNumberStyle(uint id)
    {
        if (Existing.NumberFormatCode(id) is { } code)
            return ParseNumberStyle(code);

        return id switch
        {
            0 => default,
            1 => new("number", 0),
            2 => new("number", DefaultDecimals),
            3 => new("number", 0, Grouped: true),
            4 => new("number", DefaultDecimals, Grouped: true),
            7 or 8 => new("currency", DefaultDecimals, "USD", Grouped: true),
            9 => new("percent", 0),
            10 => new("percent", DefaultDecimals),
            14 or 15 or 16 or 17 => new("date"),
            _ => new("custom")
        };
    }

    private static NumberStyle ParseNumberStyle(string code)
    {
        if (string.Equals(code, "General", StringComparison.OrdinalIgnoreCase))
            return default;
        if (string.Equals(code, DateCode, StringComparison.OrdinalIgnoreCase))
            return new("date");
        if (code.Length > 32)
            return new("custom");

        string? currency = null;
        ReadOnlySpan<char> pattern = code;
        var groupIndex = code.IndexOf("#,##0", StringComparison.Ordinal);
        if (groupIndex > 0)
        {
            if (!CurrencyByPrefix.TryGetValue(code[..groupIndex], out currency))
                return new("custom");
            pattern = pattern[groupIndex..];
        }

        var grouped = groupIndex >= 0;
        if (!grouped && !pattern.StartsWith("0", StringComparison.Ordinal))
            return new("custom");
        var fraction = pattern[(grouped ? 5 : 1)..];
        var percent = !fraction.IsEmpty && fraction[^1] == '%';
        if (percent)
        {
            if (currency is not null)
                return new("custom");
            fraction = fraction[..^1];
        }
        if (!fraction.IsEmpty &&
            (fraction.Length < 2 || fraction.Length > MaxDecimals + 1 || fraction[0] != '.' || fraction[1..].ContainsAnyExcept('0')))
            return new("custom");

        return new(currency is not null ? "currency" : percent ? "percent" : "number",
            fraction.IsEmpty ? 0 : fraction.Length - 1, currency, grouped);
    }

    private static string NumberCode(NumberStyle style) =>
        (style.Currency is { } currency ? CurrencyPrefixes[currency] : "") +
        (style.Grouped ? "#,##0" : "0") +
        (style.Decimals is int decimals && decimals > 0 ? "." + new string('0', decimals) : "") +
        (style.Kind == "percent" ? "%" : "");

    private uint? PatchNumberFormat(uint originalId, BrowserCellFormat format)
    {
        if (format.NumberFormat is null)
            return null;
        var id = format.NumberFormatId ?? (format.Decimals is not null || format.Currency is not null || format.Grouped is not null
            ? ResolveNumberOptions(originalId, format)
            : format.NumberFormat switch
            {
                "number" => 2u,
                "percent" => 10u,
                "currency" => ResolveCustomPreset(originalId, NumberCode(new("currency", DefaultDecimals, "USD", Grouped: true))),
                "date" => ResolveCustomPreset(originalId, DateCode),
                "custom" => ResolveExactNumberCode(originalId, format.NumberCode!),
                _ => 0u
            });
        return id != originalId ? id : null;
    }

    private uint ResolveCustomPreset(uint originalId, string code) =>
        Existing.NumberFormatCode(originalId) is { } original && ParseNumberStyle(original) == ParseNumberStyle(code)
            ? originalId : AddOrReuseNumberFormat(code);

    private uint ResolveNumberOptions(uint originalId, BrowserCellFormat format)
    {
        var original = ReadNumberStyle(originalId);
        var sameKind = original.Kind == format.NumberFormat;
        var currency = format.NumberFormat == "currency" ? format.Currency ?? original.Currency ?? "USD" : null;
        var wanted = new NumberStyle(format.NumberFormat,
            format.Decimals ?? (sameKind ? original.Decimals : null) ?? DefaultDecimals,
            currency, format.Grouped ?? (currency is not null || sameKind && original.Grouped));
        if (wanted == original)
            return originalId;

        var builtin = (wanted.Kind, wanted.Decimals, wanted.Grouped) switch
        {
            ("number", 0, false) => 1u,
            ("number", DefaultDecimals, false) => 2u,
            ("number", 0, true) => 3u,
            ("number", DefaultDecimals, true) => 4u,
            ("percent", 0, false) => 9u,
            ("percent", DefaultDecimals, false) => 10u,
            _ => 0u
        };
        return builtin != 0 && ReadNumberStyle(builtin) == wanted ? builtin : AddOrReuseNumberFormat(NumberCode(wanted));
    }

    internal uint Patch(uint style, BrowserCellFormat format)
    {
        if (_patches.TryGetValue((style, format), out var cached))
            return cached;

        var font = PatchFont(style, format);
        var alignment = PatchAlignment(style, format);
        var border = PatchBorder(style, format);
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
        var numberId = PatchNumberFormat(Existing.NumberFormatId(style), format);
        if (font is null && alignment is null && border is null && !fill && numberId is null)
        {
            _patches.Add((style, format), style);
            return style;
        }

        EnsureDefaults();
        var xf = Clone(Existing.CellFormat(style) ?? _cellFormats!.First);
        if (font is not null)
            SetComponent(xf, "fontId", "applyFont", _fonts!.AddOrReuse(font));
        if (alignment is not null)
        {
            ReplaceProperty(xf, "alignment", alignment, CellFormatPropertyOrder);
            xf.SetAttributeValue("applyAlignment", "1");
        }
        if (border is not null)
            SetComponent(xf, "borderId", "applyBorder", _borders!.AddOrReuse(border));
        if (fill)
        {
            var id = format.FillId ?? _fills!.AddOrReuse(format.Fill == "none" ? Pattern("none") :
                Pattern("solid", RgbElement("fgColor", format.Fill!)));
            SetComponent(xf, "fillId", "applyFill", id);
        }
        if (numberId is { } idForNumber)
            SetComponent(xf, "numFmtId", "applyNumberFormat", idForNumber);

        var index = _cellFormats!.AddOrReuse(xf);
        _patches.Add((style, format), index);
        return index;
    }

    private XElement? PatchFont(uint style, BrowserCellFormat format)
    {
        var font = Existing.Font(style);
        var bold = format.Bold is { } b && b != FontFlag(font, "b");
        var italic = format.Italic is { } i && i != FontFlag(font, "i");
        var color = format.Color is { } c && !SameRgb(font?.Element(S + "color"), c);
        var underline = format.Underline is { } u && u != IsUnderlined(font);
        var strike = format.Strike is { } s && s != FontFlag(font, "strike");

        var inherited = format.FontName == "" || format.FontSize == 0 ? InheritedFont(style) : null;
        var name = format.FontName switch
        {
            null => false,
            "" => !SameProperty(font, inherited, "name") || !SameProperty(font, inherited, "scheme"),
            _ => format.FontName != FontName(font)
        };
        var size = format.FontSize switch
        {
            null => false,
            0 => !SameProperty(font, inherited, "sz"),
            _ => format.FontSize != FontSize(font)
        };
        if (!bold && !italic && !color && !underline && !strike && !name && !size)
            return null;

        var source = font ?? Root.Element(S + "fonts")?.Element(S + "font");
        var updated = source is null ? DefaultFont() : Clone(source);
        if (bold)
            SetFontFlag(updated, "b", format.Bold!.Value);
        if (italic)
            SetFontFlag(updated, "i", format.Italic!.Value);
        if (color)
            ReplaceProperty(updated, "color", RgbElement("color", format.Color!), FontPropertyOrder);
        if (underline)
            ReplaceProperty(updated, "u", format.Underline!.Value ? new XElement(S + "u") : null, FontPropertyOrder);
        if (strike)
            SetFontFlag(updated, "strike", format.Strike!.Value);
        if (name && format.FontName == "")
        {
            RestoreFontProperty(updated, inherited, "name");
            RestoreFontProperty(updated, inherited, "scheme");
        }
        else if (name)
        {
            SetFontValue(updated, "name", EncodeString(format.FontName!));
            // A theme font would otherwise still take precedence over the requested name.
            if (updated.Element(S + "scheme") is { } scheme && (string?)scheme.Attribute("val") is "major" or "minor")
                scheme.Remove();
        }
        if (size && format.FontSize == 0)
            RestoreFontProperty(updated, inherited, "sz");
        else if (size)
            SetFontValue(updated, "sz", format.FontSize!.Value);
        return updated;
    }

    private XElement? PatchAlignment(uint style, BrowserCellFormat format)
    {
        if (format.Horizontal is null && format.Vertical is null && format.Wrap is null && format.Indent is null)
            return null;
        var alignment = Existing.Alignment(style);
        var horizontal = (string?)alignment?.Attribute("horizontal");
        var vertical = (string?)alignment?.Attribute("vertical");
        var requestedHorizontal = format.Horizontal;
        var changeIndent = format.Indent is { } indent && (uint)indent != ReadIndent(alignment);
        if (format.Indent > 0 && (changeIndent || requestedHorizontal is not null))
        {
            switch (requestedHorizontal ?? horizontal)
            {
                case null or "general":
                    requestedHorizontal = "left";
                    break;
                case "left" or "right" or "distributed":
                    break;
                default:
                    throw new InvalidDataException("Use Left or Right horizontal alignment when setting indentation.");
            }
        }
        var changeHorizontal = requestedHorizontal is not null && requestedHorizontal != (horizontal ?? "general");
        var changeVertical = format.Vertical is { } v && v != (vertical ?? "bottom");
        var changeWrap = format.Wrap is { } w && w != IsTrue(alignment?.Attribute("wrapText"));
        if (!changeHorizontal && !changeVertical && !changeWrap && !changeIndent)
            return null;

        var updated = alignment is null ? new XElement(S + "alignment") : Clone(alignment);
        if (changeHorizontal)
            updated.SetAttributeValue("horizontal", requestedHorizontal == "general" ? null : requestedHorizontal);
        if (changeVertical)
            updated.SetAttributeValue("vertical", format.Vertical == "bottom" ? null : format.Vertical);
        if (changeWrap)
            updated.SetAttributeValue("wrapText", format.Wrap == true ? "1" : null);
        if (changeIndent)
            updated.SetAttributeValue("indent", format.Indent == 0 ? null : format.Indent);
        return updated;
    }

    private static uint ReadIndent(XElement? alignment) =>
        uint.TryParse((string?)alignment?.Attribute("indent"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var indent)
            ? indent : 0;

    private XElement? InheritedFont(uint style)
    {
        if (_workbook.StylesRoot is not { } styles)
            return null;
        var baseId = (uint?)Existing.CellFormat(style)?.Attribute("xfId") ?? 0;
        var baseFormat = RecordAt("cellStyleXfs", baseId);
        return baseFormat is null ? Existing.Font(0) : RecordAt("fonts", (uint?)baseFormat.Attribute("fontId") ?? 0);

        XElement? RecordAt(string collection, uint index) => index <= int.MaxValue
            ? styles.Element(S + collection)?.Elements().ElementAtOrDefault((int)index)
            : null;
    }

    private static bool IsUnderlined(XElement? font) =>
        font?.Element(S + "u") is { } line && (string?)line.Attribute("val") != "none";

    private static string? FontName(XElement? font) =>
        (string?)font?.Element(S + "name")?.Attribute("val") is { } name ? DecodeString(name) : null;

    private static double? FontSize(XElement? font) =>
        double.TryParse((string?)font?.Element(S + "sz")?.Attribute("val"), NumberStyles.Float,
            CultureInfo.InvariantCulture, out var size) ? size : null;

    private static bool SameProperty(XElement? left, XElement? right, string name) =>
        XNode.DeepEquals(left?.Element(S + name), right?.Element(S + name));

    private void RestoreFontProperty(XElement font, XElement? inherited, string name) =>
        ReplaceProperty(font, name, inherited?.Element(S + name) is { } property ? Clone(property) : null, FontPropertyOrder);

    private static void SetFontValue(XElement font, string name, object value)
    {
        if (font.Element(S + name) is { } property)
            property.SetAttributeValue("val", value);
        else
            InsertInOrder(font, new XElement(S + name, new XAttribute("val", value)), FontPropertyOrder);
    }

    private static void ReplaceProperty(XElement parent, string name, XElement? value, string[] order)
    {
        if (parent.Element(S + name) is { } property)
        {
            if (value is null)
                property.Remove();
            else
                property.ReplaceWith(value);
        }
        else if (value is not null)
            InsertInOrder(parent, value, order);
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
        var fonts = Ensure("fonts", DefaultFont());
        var fills = Ensure("fills", Pattern("none"), Pattern("gray125"));
        var borders = Ensure("borders", new XElement(S + "border"));
        Ensure("cellStyleXfs", DefaultXf());
        var cells = Ensure("cellXfs", DefaultXf(new XAttribute("xfId", 0)));
        if (_workbook.StylesRoot is null)
            Ensure("cellStyles", new XElement(S + "cellStyle", new XAttribute("name", "Normal"),
                new XAttribute("xfId", 0), new XAttribute("builtinId", 0)));
        _fonts = new StyleRecords(this, fonts, S + "font", 512);
        _fills = new StyleRecords(this, fills, S + "fill", 256);
        _borders = new StyleRecords(this, borders, S + "border", 65_490);
        _cellFormats = new StyleRecords(this, cells, S + "xf", 65_490);
        _initialized = true;
    }

    private static XElement DefaultFont() => new(S + "font",
        new XElement(S + "sz", new XAttribute("val", 11)), new XElement(S + "name", new XAttribute("val", "Calibri")));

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

    private uint AddOrReuseNumberFormat(string code, bool exact = false)
    {
        var key = (code, exact);
        if (!_outputNumberFormatIds.TryGetValue(key, out var id))
            _outputNumberFormatIds.Add(key, id = FindOrAddNumberFormat(code, exact));
        return id;
    }

    private uint FindOrAddNumberFormat(string code, bool exact)
    {
        var collection = Ensure("numFmts");
        _numberFormats ??= collection.Elements(S + "numFmt").ToDictionary(
            format => (uint)format.Attribute("numFmtId")!, format => Required(format, "formatCode"));
        var wanted = ParseNumberStyle(code);
        foreach (var (existingId, existingCode) in _numberFormats)
            if (existingId >= 164 && (existingCode == code ||
                !exact && (wanted.Decimals is not null || wanted.Kind == "date") && ParseNumberStyle(existingCode) == wanted))
                return existingId;
        if (collection.Elements().Any(element => element.Name != S + "numFmt"))
            throw new InvalidDataException("Open this stylesheet in Excel to edit its number formats.");
        if (_numberFormats.Count >= 250)
            throw new InvalidDataException("This workbook has reached the browser's custom number format limit.");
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
