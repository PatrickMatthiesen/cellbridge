using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Word;

// Presentation data travels only on reads. Save compares the original source blocks and runs.
internal sealed record WordLayout(WordPageLayout? Page, WordBlockLayout[] Blocks);
internal sealed record WordBlockLayout(WordParagraphLayout? Paragraph = null, WordTableLayout? Table = null,
    WordPictureLayout? Picture = null, WordChartLayout? Chart = null, bool PageBreak = false,
    WordFootnoteLayout[]? Footnotes = null, int? Bookmark = null, int? BookmarkLink = null);
internal sealed record WordPageLayout(double Width, double Height, double Top, double Right, double Bottom, double Left,
    double HeaderDistance, double FooterDistance, WordPageLine[] Header, WordPageLine[] Footer);
internal sealed record WordPageLine(string Text, WordParagraphLayout? Paragraph, string Align);

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private string? _headerPath;
        private string? _footerPath;

        private WordBlockLayout ReadBlockLayout(XElement block, WordParagraphProjection projection, bool isolated,
            string? display, ref TableLayoutBudget tableBudget)
        {
            if (block.Name == W("tbl") && isolated && display is not null)
                return new(Table: ReadTableLayout(block, display, ref tableBudget));
            if (block.Name != W("p"))
                return new();
            var paragraph = ReadParagraphLayout(block);
            if (!isolated || projection.Restriction != WordProjectionRestriction.UnsupportedContent)
                return new(paragraph);
            var runs = block.Elements().Where(e => e.Name != W("pPr")).Take(2).ToArray();
            if (runs.Length == 1 && runs[0].Name == W("r") &&
                runs[0].Elements().Where(e => e.Name != W("rPr")).Take(2).ToArray() is [var br] &&
                br.Name == W("br") && (string?)br.Attribute(W("type")) == "page")
                return new(paragraph, PageBreak: true);

            if (block.Descendants(W("drawing")).Any())
                return new(paragraph, Picture: ReadPictureLayout(block), Chart: ReadChartLayout(block));
            if (display is not null && projection.Source is { } source)
                return ReadReferences(block, source, display, new(paragraph));
            return new(paragraph);
        }

        private void IndexPageParts(MainDocumentPart main)
        {
            if (_section is null || _body.Descendants(W("sectPr")).Skip(1).Any())
                return;
            var header = Reference("headerReference");
            var footer = Reference("footerReference");
            foreach (var part in main.Parts)
            {
                if (part.OpenXmlPart is HeaderPart && part.RelationshipId == header)
                    _headerPath = PartPath(part.OpenXmlPart);
                if (part.OpenXmlPart is FooterPart && part.RelationshipId == footer)
                    _footerPath = PartPath(part.OpenXmlPart);
            }

            string? Reference(string name) => _section.Elements(W(name))
                .FirstOrDefault(e => (string?)e.Attribute(W("type")) == "default")?.Attributes()
                .FirstOrDefault(a => a.Name.LocalName == "id")?.Value;
        }

        private WordPageLayout? ReadPageLayout()
        {
            if (_section is null) return null;
            var size = _section.Element(W("pgSz"));
            var margin = _section.Element(W("pgMar"));
            var width = Points(size, "w", 612, 144, 1584);
            var height = Points(size, "h", 792, 144, 1584);
            return new(width, height, Points(margin, "top", 72, 0, height * .4),
                Points(margin, "right", 72, 0, width * .4), Points(margin, "bottom", 72, 0, height * .4),
                Points(margin, "left", 72, 0, width * .4), Points(margin, "header", 36, 0, height * .4),
                Points(margin, "footer", 36, 0, height * .4), ReadLines(_headerPath, "hdr"), ReadLines(_footerPath, "ftr"));

            double Points(XElement? element, string name, double fallback, double min, double max) =>
                int.TryParse((string?)element?.Attribute(W(name)), NumberStyles.None, CultureInfo.InvariantCulture, out var value)
                    && value / 20d >= min && value / 20d <= max ? value / 20d : Math.Min(fallback, max);
        }

        private WordPageLine[] ReadLines(string? path, string root)
        {
            if (path is null) return [];
            try
            {
                var lines = new List<WordPageLine>();
                foreach (var p in ReadXml(path, W(root)).Root!.Elements(W("p")).Take(4))
                {
                    if (!ParagraphAllowsDisplay(p)) continue;
                    var props = p.Element(W("pPr"));
                    var align = ReadAlignment(props, AttributeValue(props?.Element(W("pStyle"))) ?? _defaultStyleId);
                    // These control characters cannot occur in XML source text.
                    foreach (var field in p.Elements(W("fldSimple")))
                    {
                        var token = ((string?)field.Attribute(W("instr")))?.Trim() switch
                        {
                            "PAGE" => "\f",
                            "NUMPAGES" => "\v",
                            _ => null
                        };
                        if (token is not null && !HasHiddenFormatting(field))
                            field.ReplaceNodes(new XElement(W("r"), new XElement(W("t"), token)));
                    }
                    var text = ReadDisplayText(p);
                    if (text is { Length: <= 512 })
                        lines.Add(new(text, ReadParagraphLayout(p), align ?? "left"));
                }
                return lines.ToArray();
            }
            catch (Exception error) when (error is InvalidDataException or IOException or XmlException)
            {
                // A missing or malformed optional story must not prevent body editing.
                return [];
            }
        }
    }
}
