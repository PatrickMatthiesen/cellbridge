using System.Text.Json.Serialization;
using System.Xml.Linq;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserBorderSide(
    string Style,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Color = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull), JsonNumberHandling(JsonNumberHandling.Strict)] uint? SourceId = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? SourceFingerprint = null);

internal sealed partial class BrowserWorkbookFormats
{
    private static readonly string[] BorderSideOrder =
        ["start", "end", "left", "right", "top", "bottom", "diagonal", "vertical", "horizontal"];
    private static readonly BrowserBorderSide UnsupportedBorderSide = new("unsupported");

    private readonly Dictionary<XElement, BrowserBorderSide> _nativeBorderSides = [];
    private XElement[]? _sourceBorders;
    private Dictionary<XElement, uint>? _sourceBorderIds;
    private StyleRecords? _borders;

    private XElement[] SourceBorders
    {
        get
        {
            if (_sourceBorders is null)
            {
                _sourceBorders = Root.Element(S + "borders")?.Elements().ToArray() ?? [];
                _workbook.Charge(32L + _sourceBorders.Length * 8L);
            }
            return _sourceBorders;
        }
    }

    private BrowserBorderSide? ValidateBorderSide(string name, BrowserBorderSide? patch)
    {
        if (patch is null)
            return null;
        if (patch.Style == "none")
        {
            if (patch.Color is not null || patch.SourceId is not null || patch.SourceFingerprint is not null)
                throw new InvalidDataException("Clear a border side using only the None style.");
            return patch;
        }
        if (BorderStroke(patch.Style) is null)
            throw new InvalidDataException("Choose a supported border style.");

        var normalized = patch with { Color = ValidateColor(patch.Color) };
        if (normalized.SourceId is null && normalized.SourceFingerprint is null)
            return normalized;
        if (normalized.SourceId is not { } id || normalized.SourceFingerprint is not { Length: 64 } ||
            id >= SourceBorders.Length || ReadBorderSide(SourceBorders[id], name) != normalized)
            throw new InvalidDataException("Choose a border side that matches the current workbook definition.");
        return normalized;
    }

    private BrowserBorderSide? ReadBorderSide(XElement? border, string name)
    {
        if (border is null)
            return null;
        if (IsUnsupportedBorderSide(border, name))
            return UnsupportedBorderSide;
        var side = border.Element(S + name);
        var style = (string?)side?.Attribute("style");
        if (style is null or "none")
            return null;

        var color = side!.Element(S + "color");
        var rgb = ReadColor(color);
        if (color is null || color.Attributes().Count() == 1 &&
            (string?)color.Attribute("rgb") is { Length: 8 } value &&
            value.StartsWith("FF", StringComparison.OrdinalIgnoreCase) && rgb is not null)
        {
            _workbook.Charge(96);
            return new BrowserBorderSide(style, rgb);
        }

        if (!_nativeBorderSides.TryGetValue(side, out var native))
        {
            if (_sourceBorderIds is null)
            {
                _sourceBorderIds = new Dictionary<XElement, uint>(SourceBorders.Length);
                for (var index = 0; index < SourceBorders.Length; index++)
                    _sourceBorderIds.Add(SourceBorders[index], (uint)index);
                _workbook.Charge(32L + SourceBorders.Length * 64L);
            }
            native = new BrowserBorderSide(style, rgb, _sourceBorderIds[border], ColorDependentFingerprint(side));
            _workbook.Charge(256);
            _nativeBorderSides.Add(side, native);
        }
        return native;
    }

    private static string? BorderStroke(string? style) => style switch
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

    private static bool IsUnsupportedBorderSide(XElement border, string name)
    {
        if (name is "left" or "right" &&
            (border.Elements(S + "start").Any(HasLogicalStroke) || border.Elements(S + "end").Any(HasLogicalStroke)))
            return true;
        if (border.Element(S + name) is not { } side)
            return false;
        var style = (string?)side.Attribute("style");
        var color = side.Element(S + "color");
        return side.ElementsAfterSelf(S + name).Any() ||
            style is not (null or "none") && BorderStroke(style) is null ||
            side.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && attribute.Name != "style") ||
            side.Elements().Any(child => child != color) || !string.IsNullOrWhiteSpace(side.Value) ||
            color?.HasElements == true ||
            color?.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                (attribute.Name.Namespace != XNamespace.None ||
                 attribute.Name.LocalName is not ("rgb" or "indexed" or "theme" or "auto" or "tint"))) == true;

        static bool HasLogicalStroke(XElement side) =>
            (string?)side.Attribute("style") is not (null or "none") || side.HasElements ||
            side.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && attribute.Name != "style");
    }

    private XElement? PatchBorder(uint style, BrowserCellFormat format)
    {
        if (format.BorderTop is null && format.BorderRight is null && format.BorderBottom is null && format.BorderLeft is null)
            return null;

        var source = Existing.Border(style);
        XElement? updated = null;
        Apply("top", format.BorderTop);
        Apply("right", format.BorderRight);
        Apply("bottom", format.BorderBottom);
        Apply("left", format.BorderLeft);
        return updated;

        void Apply(string name, BrowserBorderSide? patch)
        {
            if (patch is null)
                return;
            if (source is not null && IsUnsupportedBorderSide(source, name))
                throw new InvalidDataException("Open this workbook in Excel to edit its unsupported border side.");
            var before = source?.Element(S + name);
            if (patch.Style == "none" && (string?)before?.Attribute("style") is null or "none")
                return;

            var sideName = S + name;
            var after = patch.Style == "none" ? new XElement(sideName) :
                patch.SourceId is { } sourceId ? SourceBorders[sourceId].Element(sideName)! :
                new XElement(sideName, new XAttribute("style", patch.Style),
                    patch.Color is { } color ? RgbElement("color", color) : null);
            if (XNode.DeepEquals(before, after))
                return;

            updated ??= source is null ? new XElement(S + "border") : Clone(source);
            ReplaceProperty(updated, name, patch.SourceId is not null ? Clone(after) : after, BorderSideOrder);
        }
    }
}
