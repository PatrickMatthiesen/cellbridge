using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookVisuals
{
    private static void EditRuleStyle(WorkbookPart book, S.ConditionalFormattingRule rule,
        BrowserConditionalFormat current, BrowserConditionalEdit options)
    {
        var color = ChangedRuleColor(options.Color, current.Color);
        var fill = ChangedRuleColor(options.Fill, current.Fill);
        var bold = options.Bold == current.Bold ? null : options.Bold;
        var italic = options.Italic == current.Italic ? null : options.Italic;
        if (color is null && fill is null && bold is null && italic is null)
            return;

        // A differential style can be referenced by rules on several sheets and by table styles.
        var format = rule.FormatId?.Value is { } id
            ? (S.DifferentialFormat)book.WorkbookStylesPart!.Stylesheet!.DifferentialFormats!
                .Elements<S.DifferentialFormat>().ElementAt((int)id).CloneNode(true)
            : new S.DifferentialFormat();

        if (color is not null || bold is not null || italic is not null)
        {
            var font = format.GetFirstChild<S.Font>();
            if (font is null)
            {
                font = new S.Font();
                format.AddChild(font);
            }
            if (bold is { } isBold)
            {
                font.RemoveAllChildren<S.Bold>();
                font.AddChild(new S.Bold { Val = isBold ? null : new BooleanValue(false) });
            }
            if (italic is { } isItalic)
            {
                font.RemoveAllChildren<S.Italic>();
                font.AddChild(new S.Italic { Val = isItalic ? null : new BooleanValue(false) });
            }
            if (color is not null)
            {
                font.RemoveAllChildren<S.Color>();
                if (color.Length > 0)
                    font.AddChild(new S.Color { Rgb = color });
            }
            if (!font.HasChildren)
                font.Remove();
        }

        if (fill is not null)
        {
            if (fill.Length == 0)
                format.RemoveAllChildren<S.Fill>();
            else if (format.GetFirstChild<S.Fill>()?.GetFirstChild<S.PatternFill>() is { } pattern)
            {
                if (pattern.ForegroundColor is not null)
                    pattern.ForegroundColor = new S.ForegroundColor { Rgb = fill };
                if (pattern.BackgroundColor is not null)
                    pattern.BackgroundColor = new S.BackgroundColor { Rgb = fill };
            }
            else
                format.AddChild(DifferentialFill(fill));
        }

        rule.FormatId = format.HasChildren ? new UInt32Value(AddDifferentialFormat(book, format)) : null;
    }

    private static string? ChangedRuleColor(string? requested, string? current)
    {
        if (requested is null || string.Equals(requested, current ?? "", StringComparison.OrdinalIgnoreCase))
            return null;
        return requested.Length == 0 ? "" : RuleRgb(requested);
    }
}
