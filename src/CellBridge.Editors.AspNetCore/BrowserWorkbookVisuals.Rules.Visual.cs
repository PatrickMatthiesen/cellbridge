using S = DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookVisuals
{
    private static void EditDataBar(S.DataBar bar, BrowserConditionalDataBar current, BrowserConditionalDataBar updated)
    {
        if (updated.MinLength < 0 || updated.MaxLength > 100 || updated.MinLength > updated.MaxLength)
            throw BrowserWorkbook.InputError("Enter data bar lengths between 0 and 100 in ascending order.");
        var rgb = RuleRgb(updated.Color);
        if (!string.Equals(updated.Color, current.Color, StringComparison.OrdinalIgnoreCase))
            bar.ReplaceChild(new S.Color { Rgb = rgb }, bar.GetFirstChild<S.Color>()!);
        if (updated.MinLength != current.MinLength)
            bar.MinLength = (uint)updated.MinLength;
        if (updated.MaxLength != current.MaxLength)
            bar.MaxLength = (uint)updated.MaxLength;
    }

    private static void EditColorScale(S.ColorScale scale, BrowserConditionalColorScale current,
        BrowserConditionalColorScale updated)
    {
        if (updated == current)
            return;
        BrowserConditionalColorStop[] stops = updated.Midpoint is { } midpoint
            ? [updated.Minimum, midpoint, updated.Maximum] : [updated.Minimum, updated.Maximum];
        var oldThresholds = scale.Elements<S.ConditionalFormatValueObject>().ToArray();
        var oldColors = scale.Elements<S.Color>().ToArray();
        var thresholds = new S.ConditionalFormatValueObject[stops.Length];
        var colors = new S.Color[stops.Length];
        for (var index = 0; index < stops.Length; index++)
        {
            var last = index == stops.Length - 1;
            if (stops[index] is not { } stop ||
                !BrowserConditionalFormatting.ValidColorStop(stop.Kind, stop.Value, index, stops.Length) ||
                stop.Kind is ("min" or "max") && stop.Value is not null)
                throw BrowserWorkbook.InputError("Choose valid minimum, midpoint and maximum settings for the color scale.");
            var rgb = RuleRgb(stop.Color);
            var previous = index == 0 ? current.Minimum : last ? current.Maximum : current.Midpoint;
            var previousIndex = last ? oldThresholds.Length - 1 : index;
            thresholds[index] = previous is not null && previous.Kind == stop.Kind && previous.Value == stop.Value
                ? (S.ConditionalFormatValueObject)oldThresholds[previousIndex].CloneNode(true)
                : MakeColorScaleThreshold(stop);
            colors[index] = previous is not null && string.Equals(previous.Color, stop.Color, StringComparison.OrdinalIgnoreCase)
                ? (S.Color)oldColors[previousIndex].CloneNode(true)
                : new S.Color { Rgb = rgb };
        }

        scale.RemoveAllChildren();
        scale.Append(thresholds);
        scale.Append(colors);
    }

    private static S.ConditionalFormatValueObject MakeColorScaleThreshold(BrowserConditionalColorStop stop) => new()
    {
        Type = stop.Kind switch
        {
            "min" => S.ConditionalFormatValueObjectValues.Min,
            "max" => S.ConditionalFormatValueObjectValues.Max,
            "num" => S.ConditionalFormatValueObjectValues.Number,
            "percentile" => S.ConditionalFormatValueObjectValues.Percentile,
            _ => throw BrowserWorkbook.InputError("Choose a supported color scale stop.")
        },
        Val = stop.Value is { } value ? NumberText(value) : null
    };
}
