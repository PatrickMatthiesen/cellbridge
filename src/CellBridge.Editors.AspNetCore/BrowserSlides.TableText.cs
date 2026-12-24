using System.Text;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private static readonly ShapeFormatting TableTextShapeStyle = new(null, null, null, null, null, false, null);

        private readonly record struct TableRunTypography(double? FontSize, string? FontFamily, bool? Italic,
            bool? Underline, bool? Strike, double? CharacterSpacing);

        private readonly record struct TableRunStyle(TableRunTypography Typography, string? Color, bool? Bold)
        {
            public BrowserSlideFormat ToFormat(string? align = null) =>
                new(Bold, Typography.Italic, Typography.FontSize, Color, align, Typography.Underline,
                    Typography.FontFamily, Typography.Strike, CharacterSpacing: Typography.CharacterSpacing);
        }

        private sealed class TableTextProjection
        {
            public StringBuilder Text { get; } = new();
            public TableRunStyle? FirstRun { get; set; }
            public TableRunStyle? EmptyStyle { get; set; }
            public List<BrowserSlideTableTextRun>? Runs { get; set; }
            public List<BrowserSlideTableParagraph>? Paragraphs { get; set; }
            public string? FirstAlignment { get; set; }
            public bool MixedAlignment { get; set; }

            public BrowserSlideFormat? Format =>
                (FirstRun ?? EmptyStyle) is { } style && (style != default || FirstAlignment is not null)
                    ? style.ToFormat(FirstAlignment) : null;
        }

        private int ReadTableParagraph(Slide slide, XElement body, XElement paragraph, TableTextProjection cell,
            bool heading, string? textColor, ref bool incomplete, ref double fontSize)
        {
            var offset = cell.Text.Length;
            var paragraphProperties = paragraph.Element(A + "pPr");
            var level = Math.Clamp(Number(paragraphProperties, "lvl") ?? 0, 0, 8);
            var list = body.Element(A + "lstStyle");
            var levelProperties = list?.Element(A + $"lvl{level + 1}pPr");
            var listProperties = list?.Element(A + "defPPr");
            XElement?[] paragraphStyles = [paragraphProperties, levelProperties, listProperties];
            var alignmentAttribute = FirstAttribute(paragraphStyles, "algn");
            var alignment = alignmentAttribute switch
            {
                "l" => "left",
                "ctr" => "center",
                "r" => "right",
                "just" or "justLow" or "dist" or "thaiDist" => alignmentAttribute,
                _ => null
            };
            if (cell.Paragraphs is null)
                cell.FirstAlignment = alignment;

            var defaults = paragraphStyles.Select(style => style?.Element(A + "defRPr")).OfType<XElement>().ToArray();
            var inheritedBold = FirstAttribute(defaults, "b");
            var inheritedItalic = FirstAttribute(defaults, "i");
            var inheritedUnderline = FirstAttribute(defaults, "u");
            var inheritedStrike = FirstAttribute(defaults, "strike");
            var inheritedSpacing = ReadCharacterSpacing(FirstAttribute(defaults, "spc"));
            var inheritedSize = FontSize(defaults);
            var inheritedFont = defaults.Select(LatinTypeface).FirstOrDefault(font => font is not null);
            var inheritedFill = defaults.Select(FindFill).FirstOrDefault(fill => fill is not null);
            var unsupported = false;
            var smallestSize = fontSize;
            var length = ReadParagraphText(paragraph, cell.Text, (run, start, count) =>
            {
                var style = ReadStyle(run.Element(A + "rPr"));
                smallestSize = Math.Min(smallestSize, style.Typography.FontSize ?? double.NaN);
                var firstRun = cell.FirstRun ?? style;
                cell.FirstRun = firstRun;
                var typography = style.Typography == firstRun.Typography ? null :
                    new TableRunStyle(style.Typography, null, null).ToFormat();
                var bold = style.Bold.GetValueOrDefault() == heading ? null : style.Bold;
                var color = style.Color == textColor ? null : style.Color;
                if (bold is null && color is null && typography is null)
                    return;

                var runs = cell.Runs ??= [];
                var position = offset + start;
                if (runs.Count > 0 && runs[^1] is var previous && previous.Start + previous.Length == position &&
                    previous.Color == color && previous.Bold == bold && previous.Format == typography)
                    runs[^1] = previous with { Length = previous.Length + count };
                else
                {
                    _budget.Charge(typography is null ? 64 : 160);
                    runs.Add(new(position, count, color, bold, typography));
                }
            });
            if (cell.FirstRun is null && cell.EmptyStyle is null)
                cell.EmptyStyle = ReadStyle(paragraph.Element(A + "endParaRPr"));

            var align = alignment ?? "left";
            cell.MixedAlignment |= align != (cell.FirstAlignment ?? "left");
            (cell.Paragraphs ??= []).Add(new(offset, length, align));
            incomplete |= unsupported;
            fontSize = smallestSize;
            return length;

            TableRunStyle ReadStyle(XElement? properties)
            {
                var font = LatinTypeface(properties) ?? inheritedFont;
                var typography = new TableRunTypography(FontSize(properties) ?? inheritedSize,
                    font is null ? null : ResolveTypeface(slide, font, reference: null),
                    ReadToggle("i", inheritedItalic), UnderlineValue((string?)properties?.Attribute("u") ?? inheritedUnderline),
                    StrikeValue((string?)properties?.Attribute("strike") ?? inheritedStrike),
                    ReadCharacterSpacing((string?)properties?.Attribute("spc")) ?? inheritedSpacing);
                var bold = ReadToggle("b", inheritedBold) ?? (heading ? true : (bool?)null);
                var color = TablePaint(slide, FindFill(properties) ?? inheritedFill, textColor, ref unsupported);
                return new(typography, color, bold);

                bool? ReadToggle(string name, string? inherited) =>
                    ((string?)properties?.Attribute(name) ?? inherited) is { } value ? IsOn(value) : null;
            }
        }

        private static void ValidateTableTextFormat(BrowserSlideEdit edit)
        {
            if (edit is not
                {
                    Shape: > 0, X: null, Y: null, Width: null, Height: null, Type: null, Text: null, Data: null,
                    Color: null, Target: null, Positions: null, ChartPoint: null, ChartLabel: null, SlideId: null,
                    CornerRadius: null, Rotation: null, LineStyle: null, ExtraProperties: null or { Count: 0 },
                    TableFormat: { List: null } format
                } || !HasTableRunFormat(format) && format.Align is null)
                throw new InvalidDataException("Send only a table cell or range and its text formatting.");

            ValidateFormat(format);
        }

        private static bool HasTableRunFormat(BrowserSlideFormat format) => format is not
            { Bold: null, Italic: null, FontSize: null, Color: null, Underline: null, FontFamily: null, Strike: null,
                CharacterSpacing: null };

        private bool CanFormatTableText(XElement? body) => body is null ||
            body.Elements().All(child => child.Name == A + "bodyPr" || child.Name == A + "lstStyle" || child.Name == A + "p") &&
            body.Elements(A + "p").All(paragraph => CanEditParagraph(paragraph, allowBreaks: true) &&
                paragraph.Elements(A + "endParaRPr").Take(2).Count() <= 1 &&
                paragraph.Element(A + "pPr")?.Elements(A + "defRPr").Take(2).Count() is not > 1 &&
                paragraph.Elements(A + "r").All(run => run.Elements(A + "rPr").Take(2).Count() <= 1));

        private bool FormatTableCells(TableGrid grid, BrowserSlideEdit edit)
        {
            if (edit.Rows < 1 || edit.Columns < 1 || edit.Rows > grid.Rows.Length - edit.Row ||
                edit.Columns > grid.Columns.Length - edit.Column)
                throw new InvalidDataException("Select a range within the table.");

            var cells = new List<XElement>(edit.Rows * edit.Columns);
            for (var row = edit.Row; row < edit.Row + edit.Rows; row++)
            {
                for (var column = edit.Column; column < edit.Column + edit.Columns; column++)
                {
                    if (grid.Merges[row, column] is { } merge && (merge.Row != row || merge.Column != column))
                        continue;
                    var cell = grid.Cells[row][column];
                    if (!CanFormatTableText(cell.Element(A + "txBody")))
                        throw new InvalidDataException("Open this table cell in PowerPoint to edit its formatted text.");
                    cells.Add(cell);
                }
            }

            var changed = false;
            foreach (var cell in cells)
                changed |= FormatTableText(cell, edit.TableFormat!);
            return changed;
        }

        private bool FormatTableText(XElement cell, BrowserSlideFormat format)
        {
            var clearTypefaceOnly = format == new BrowserSlideFormat(FontFamily: "");
            var body = cell.Element(A + "txBody");
            if (body is null)
            {
                if (clearTypefaceOnly)
                    return false;
                body = NewTableTextBody();
                cell.AddFirst(body);
            }
            if (body.Element(A + "p") is null && !clearTypefaceOnly)
                body.Add(new XElement(A + "p"));

            var changed = false;
            foreach (var paragraph in body.Elements(A + "p"))
                changed |= ApplyFormat(paragraph, format, body, TableTextShapeStyle);
            return changed;
        }
    }
}
