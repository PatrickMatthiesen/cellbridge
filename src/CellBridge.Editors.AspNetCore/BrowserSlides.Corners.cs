using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const string CornerAdjustmentName = "adj";
        private const int DefaultCornerAdjustment = 16_667;
        private const int MaxCornerAdjustment = 50_000;
        private const double CornerAdjustmentPerPercent = 1_000;
        private const double MaxCornerPercent = MaxCornerAdjustment / CornerAdjustmentPerPercent;

        private void EditCornerRadius(Slide slide, BrowserSlideEdit edit)
        {
            if (edit is not { Shape: > 0 and { } shapeId, CornerRadius: >= 0 and <= MaxCornerPercent and { } percent,
                    X: null, Y: null, Width: null, Height: null, Type: null, Text: null, Data: null, Color: null,
                    Row: 0, Column: 0, Rows: 1, Columns: 1, Target: null, ExtraProperties: null or { Count: 0 } })
                throw new InvalidDataException("Send a shape and a corner radius from 0 to 50 percent.");

            var shape = slide.Shapes.GetValueOrDefault((uint)shapeId);
            if (shape is null || EditableCornerRadiusPreset(slide, shape, out var current) is not { } preset)
                throw new InvalidDataException("Choose an editable top-level rounded rectangle.");

            var adjustment = (int)Math.Round(percent * CornerAdjustmentPerPercent, MidpointRounding.AwayFromZero);
            if (adjustment == current)
                return;

            var list = preset.Element(A + "avLst");
            if (list is null)
            {
                list = new XElement(A + "avLst");
                preset.Add(list);
            }
            var formula = FormattableString.Invariant($"val {adjustment}");
            if (list.Element(A + "gd") is { } guide)
                guide.SetAttributeValue("fmla", formula);
            else
                list.Add(new XElement(A + "gd", new XAttribute("name", CornerAdjustmentName),
                    new XAttribute("fmla", formula)));
            MarkChanged(slide.Path);
        }

        private XElement? EditableCornerRadiusPreset(Slide slide, XElement shape, out int adjustment)
        {
            adjustment = DefaultCornerAdjustment;
            if (_locked || shape.Parent != slide.Tree || shape.Name != P + "sp" ||
                !TryReadObjectLocks(shape, out var locks) ||
                locks is not null && (locks.HasElements || locks.Attributes().Any(attribute =>
                    !attribute.IsNamespaceDeclaration && attribute.Value is not ("0" or "false" or "off"))) ||
                OnlyElement(shape, P + "spPr") is not { } properties || properties.Element(A + "custGeom") is not null ||
                OnlyElement(properties, A + "prstGeom") is not { } preset || (string?)preset.Attribute("prst") != "roundRect")
                return null;

            var transform = OnlyElement(properties, A + "xfrm");
            if (!HasValidOrientation(transform) || ReadBounds(transform) is null)
                return null;

            Span<int?> adjustments = stackalloc int?[1];
            if (!TryReadPresetAdjustments(preset, [CornerAdjustmentName], adjustments))
                return null;
            adjustment = adjustments[0] ?? DefaultCornerAdjustment;
            return preset;
        }
    }
}
