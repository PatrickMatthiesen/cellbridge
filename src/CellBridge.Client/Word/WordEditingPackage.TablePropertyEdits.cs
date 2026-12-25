using System.Text.Json.Serialization;
using System.Xml.Linq;

namespace CellBridge.Client.Word;

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
internal sealed record WordTableMarginsEdit(double? Top = null, double? Right = null, double? Bottom = null, double? Left = null);

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private const string TableMarginError = "Use Word table cell margins between 0 and 1584 points.";
        private static readonly string[] TableMarginOrder = ["top", "left", "start", "bottom", "right", "end"];

        private void SetTableRowFlag(TableEditGrid grid, WordTableLayout table, WordTableEdit edit)
        {
            CheckTableIndex(edit.Row, grid.Rows.Length);
            if (edit.Enabled is not bool enabled)
                throw new InvalidDataException("Choose whether to enable the Word row setting.");

            var header = edit.Kind == "rowHeader";
            if (header && enabled && table.Rows.Take(edit.Row).Any(row => !row.Header))
                throw new InvalidDataException("Repeat the earlier Word table rows as headers first.");

            // An explicit false also overrides an inherited cantSplit setting.
            SetTableLayoutValue(TableProperties(grid.Rows[edit.Row], "trPr"), header ? "tblHeader" : "cantSplit",
                enabled ? null : "off");
        }

        private void SetTableAlignment(XElement table, string? alignment)
        {
            if (alignment is not ("left" or "center" or "right"))
                throw new InvalidDataException("Choose left, center or right Word table alignment.");

            var value = alignment;
            if (_word.NamespaceName == Strict)
                value = alignment switch { "left" => "start", "right" => "end", _ => alignment };
            SetTableLayoutValue(TableProperties(table, "tblPr"), "jc", value, TablePropertyOrder);
        }

        private void SetTableCellLayout(TableEditGrid grid, TableEditCell anchor, WordTableEdit edit)
        {
            if (edit.Kind == "cellVerticalAlign")
            {
                var alignment = edit.Align switch
                {
                    "middle" => "center",
                    "top" or "bottom" => edit.Align,
                    _ => throw new InvalidDataException("Choose top, middle or bottom Word cell alignment.")
                };
                for (var row = anchor.Row; row < anchor.Row + anchor.Height; row++)
                    SetTableLayoutValue(TableProperties(grid.At(row, anchor.Column).Element, "tcPr"), "vAlign", alignment,
                        CellPropertyOrder);
            }
            else
            {
                if (edit.Margins is not { } margins || margins is { Top: null, Right: null, Bottom: null, Left: null })
                    throw new InvalidDataException("Choose at least one Word table cell margin.");
                var padding = new WordTablePadding(TableMarginTwips(margins.Top), TableMarginTwips(margins.Right),
                    TableMarginTwips(margins.Bottom), TableMarginTwips(margins.Left));
                for (var row = anchor.Row; row < anchor.Row + anchor.Height; row++)
                    SetTableMargins(TableProperties(grid.At(row, anchor.Column).Element, "tcPr"), "tcMar",
                        CellPropertyOrder, padding);
            }
        }

        private static int? TableMarginTwips(double? points) => points switch
        {
            null => null,
            >= 0 and <= MaxTableTwips / 20d => (int)Math.Round(points.Value * 20, MidpointRounding.AwayFromZero),
            _ => throw new InvalidDataException(TableMarginError)
        };

        private void SetTableMargins(XElement properties, string name, string[] order, WordTablePadding padding)
        {
            var margins = properties.Element(W(name));
            if (margins is null)
            {
                margins = new XElement(W(name));
                SetTableProperty(properties, margins, order);
            }
            if (!UniqueTableProperties(margins, TableMarginOrder))
                throw new InvalidDataException(TableTargetError);

            SetMargin("top", null, padding.Top);
            SetMargin("left", "start", padding.Left);
            SetMargin("bottom", null, padding.Bottom);
            SetMargin("right", "end", padding.Right);

            void SetMargin(string side, string? logical, int? twips)
            {
                if (twips is null)
                    return;
                var existing = TableSide(margins, side, logical);
                if (existing is null)
                {
                    var sideName = logical is not null && _word.NamespaceName == Strict ? logical : side;
                    SetTableProperty(margins, TableWidthElement(sideName, twips), TableMarginOrder);
                    return;
                }

                SetWidth(existing);
                if (existing.Name != W(side) && margins.Element(W(side)) is { } physical)
                    SetWidth(physical);

                void SetWidth(XElement margin)
                {
                    if (margin.Nodes().Any() || margin.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                        attribute.Name != W("w") && attribute.Name != W("type")))
                        throw new InvalidDataException(TableTargetError);
                    margin.SetAttributeValue(W("w"), twips);
                    margin.SetAttributeValue(W("type"), "dxa");
                }
            }
        }

        private void SetTableLayoutValue(XElement properties, string name, string? value, string[]? order = null)
        {
            if (properties.Element(W(name)) is { } existing)
            {
                if (existing.Nodes().Any() || existing.Attributes().Any(attribute =>
                    !attribute.IsNamespaceDeclaration && attribute.Name != W("val")))
                    throw new InvalidDataException(TableTargetError);
                existing.SetAttributeValue(W("val"), value);
                return;
            }

            var property = new XElement(W(name), value is null ? null : new XAttribute(W("val"), value));
            if (order is null)
                properties.Add(property);
            else
                SetTableProperty(properties, property, order);
        }
    }
}
