using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private static readonly string[] InsertedCellProperties =
            ["tcBorders", "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign"];

        private sealed record TableRowBands(int Start, int End, XElement First, XElement Second)
        {
            public XElement At(int index) => (index - Start) % 2 == 0 ? First : Second;
        }

        private XElement NewFormattedTableCell(TableEditCell template, int? width)
        {
            var source = template.Element;
            var paragraph = new XElement(W("p"));
            var cell = new XElement(W("tc"), paragraph);
            var cellProperties = source.Element(W("tcPr"));
            if (template.Span == 1 && cellProperties?.Element(W("tcW")) is { } preferredWidth &&
                ReadTableWidth(preferredWidth) is not null && !preferredWidth.Nodes().Any() &&
                preferredWidth.Attributes().All(attribute => attribute.Name == W("type") || attribute.Name == W("w")))
                TableProperties(cell, "tcPr").Add(new XElement(preferredWidth));
            else if (width is not null)
                TableProperties(cell, "tcPr").Add(TableWidthElement("tcW", width));
            foreach (var name in InsertedCellProperties)
                if (cellProperties?.Element(W(name)) is { } property)
                    TableProperties(cell, "tcPr").Add(new XElement(property));

            if (source.Element(W("p")) is { } sample)
            {
                var properties = sample.Element(W("pPr"));
                if (properties is not null && HasPlainParagraphProperties(sample, properties) &&
                    !HasInheritedNumbering(properties))
                {
                    var formatting = properties.Elements().Where(property =>
                        property.Name != W("numPr") && property.Name != W("outlineLvl"));
                    paragraph.Add(new XElement(W("pPr"), formatting.Select(property => new XElement(property))));
                }
                // Seed the empty run so typing in a dark header retains the source text color.
                if (sample.Element(W("r")) is { } run && run.Element(W("rPr")) is { HasElements: true } runProperties &&
                    ReadRun(run, 0) is not null)
                    paragraph.Add(new XElement(W("r"), new XElement(runProperties)));
            }
            return cell;
        }

        private TableRowBands? ReadTableRowBands(TableEditGrid grid, int start)
        {
            // Two different fills and a repeated first fill distinguish an explicit band from a header or total.
            if (grid.Rows.Length - start < 3)
                return null;
            var first = UniformTableRowShading(grid.Rows[start]);
            var second = UniformTableRowShading(grid.Rows[start + 1]);
            if (first is null || second is null || XNode.DeepEquals(first, second))
                return null;

            var bands = new TableRowBands(start, grid.Rows.Length, first, second);
            for (var index = start + 2; index < grid.Rows.Length; index++)
            {
                var shading = UniformTableRowShading(grid.Rows[index]);
                if (XNode.DeepEquals(shading, bands.At(index)))
                    continue;
                // A distinctly shaded final total belongs to the table but lies outside the bands.
                if (index == grid.Rows.Length - 1 && index - start >= 3 && shading is not null &&
                    !XNode.DeepEquals(shading, first) && !XNode.DeepEquals(shading, second))
                    return bands with { End = index };
                return null;
            }
            return bands;
        }

        private XElement? UniformTableRowShading(XElement row)
        {
            var cells = row.Elements(W("tc")).Select(cell => cell.Element(W("tcPr"))).ToArray();
            var shading = cells[0]?.Element(W("shd"));
            if (shading is null || shading.Nodes().Any() ||
                cells.Any(cell => cell?.Element(W("gridSpan")) is not null || cell?.Element(W("vMerge")) is not null ||
                    !XNode.DeepEquals(shading, cell?.Element(W("shd")))))
                return null;
            return shading;
        }

        private void SetTableRowShading(XElement row, XElement shading)
        {
            foreach (var cell in row.Elements(W("tc")))
                SetTableProperty(TableProperties(cell, "tcPr"), new XElement(shading), CellPropertyOrder);
        }
    }
}
