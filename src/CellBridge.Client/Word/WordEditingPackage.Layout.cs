using System.Text;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Word;

// Presentation data travels only on reads. Save compares the original source blocks and runs.
internal sealed record WordLayout(WordPageLayout? Page, WordBlockLayout[] Blocks, WordStyleLayout[] Styles, bool UseBasicStyles);
internal sealed record WordBlockLayout(WordParagraphLayout? Paragraph = null, WordTableLayout? Table = null,
    WordPictureLayout? Picture = null, WordChartLayout? Chart = null, bool PageBreak = false,
    WordFootnoteLayout[]? Footnotes = null, int? Bookmark = null, int? BookmarkLink = null,
    WordReferenceLayout? Reference = null, bool CanInsertNote = false);
internal sealed record WordPageLayout(double Width, double Height, double Top, double Right, double Bottom, double Left,
    double HeaderDistance, double FooterDistance, WordPageLine[] Header, WordPageLine[] Footer,
    WordPageLine[] FirstHeader, WordPageLine[] FirstFooter, bool DifferentFirstPage,
    string? HeaderText = null, string? FooterText = null, string? FooterPageNumbering = null,
    string? FirstHeaderText = null, string? FirstFooterText = null, bool FirstHeaderShared = false, bool FirstFooterShared = false,
    int Columns = WordPageSetup.DefaultColumns, double ColumnGap = WordPageSetup.DefaultColumnGap);
internal sealed record WordPageLine(string Text, WordParagraphLayout? Paragraph, string Align);

internal static partial class WordEditingPackage
{
    internal static WordEditingView ReadView(byte[] bytes, long maxSessionBytes) =>
        WithDocument(bytes, ProjectionLimits with { MaxSessionBytes = maxSessionBytes }, MaxParagraphs, ProjectionPackageError,
            static document => document.ReadView(null, null), layout: LayoutMode.Display);

    private sealed partial class Document
    {
        private (string? Default, string? First) _headerPaths;
        private (string? Default, string? First) _footerPaths;

        private WordBlockLayout ReadBlockLayout(XElement block, WordParagraphProjection projection, bool isolated,
            string? display, ref TableLayoutBudget tableBudget)
        {
            if (block.Name == W("tbl") && isolated && display is not null)
                return new(Table: ReadTableLayout(block, display, ref tableBudget));
            if (block.Name != W("p"))
                return new();
            var paragraph = ReadParagraphLayout(block, projection.Settings,
                projectLineFallback: projection.LineSpacing is not null || projection.LineTwips is not null,
                canApplyStyle: CanApplyStyleTo(projection) && HasApplicableStyle);
            if (projection is { NoteAnchors: not null, Source: int noteSource })
                return new(paragraph, Footnotes: ReadNoteReferences(noteSource, block,
                    block.Elements().Where(child => child.Name != W("pPr")).ToArray(), projection.Runs.Sum(run => run.Text.Length)));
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
            if (_section is null || HasSectionBreaks())
                return;
            var header = Reference("headerReference", "default");
            var footer = Reference("footerReference", "default");
            var firstHeader = Reference("headerReference", "first");
            var firstFooter = Reference("footerReference", "first");
            foreach (var part in main.Parts)
            {
                if (part.OpenXmlPart is HeaderPart)
                {
                    if (part.RelationshipId == header)
                        _headerPaths.Default = PartPath(part.OpenXmlPart);
                    if (part.RelationshipId == firstHeader)
                        _headerPaths.First = PartPath(part.OpenXmlPart);
                }
                if (part.OpenXmlPart is FooterPart)
                {
                    if (part.RelationshipId == footer)
                        _footerPaths.Default = PartPath(part.OpenXmlPart);
                    if (part.RelationshipId == firstFooter)
                        _footerPaths.First = PartPath(part.OpenXmlPart);
                }
            }

            string? Reference(string name, string kind) => _section.Elements(W(name))
                .Where(e => (string?)e.Attribute(W("type")) == kind).Take(2).ToArray() is [var reference] ?
                (string?)reference.Attribute(DocumentRelationshipNamespace + "id") : null;
        }

        private WordPageLayout? ReadPageLayout()
        {
            if (_section is null && HasSectionBreaks()) return null;
            var size = _section?.Element(W("pgSz"));
            var margin = _section?.Element(W("pgMar"));
            var defaults = WordPageSetup.Default;
            var width = Points(size, "w", defaults.Width, WordPageSetup.MinSize, WordPageSetup.MaxSize);
            var height = Points(size, "h", defaults.Height, WordPageSetup.MinSize, WordPageSetup.MaxSize);
            var maxVerticalMargin = height * WordPageSetup.MaxMarginFraction;
            var maxHorizontalMargin = width * WordPageSetup.MaxMarginFraction;
            var right = Points(margin, "right", defaults.Right, 0, maxHorizontalMargin);
            var left = Points(margin, "left", defaults.Left, 0, maxHorizontalMargin);
            var canEditSetup = TryGetEditablePageSetup(out _);
            var columns = canEditSetup || !HasSectionBreaks() ? ReadPageColumns() : null;
            if (columns is { } layout && !WordPageSetup.HasUsableColumnWidths(width, left, right, layout.Count, layout.Gap))
                columns = null;
            var differentFirstPage = HasDifferentFirstPage;
            // Optional editing checks may scan every relationship part. Give
            // the two default stories first use of the remaining XML budget.
            var headerRoot = ReadStoryRoot(_headerPaths.Default, "header");
            var footerRoot = ReadStoryRoot(_footerPaths.Default, "footer");
            var header = ProjectStory(_headerPaths.Default, headerRoot, "header", "default");
            var footer = ProjectStory(_footerPaths.Default, footerRoot, "footer", "default");
            var headerShared = IsShared(_headerPaths);
            var footerShared = IsShared(_footerPaths);
            var firstHeader = headerShared ? header :
                ProjectStory(_headerPaths.First, ReadStoryRoot(_headerPaths.First, "header"), "header", "first");
            var firstFooter = footerShared ? footer :
                ProjectStory(_footerPaths.First, ReadStoryRoot(_footerPaths.First, "footer"), "footer", "first");
            return new(width, height, Points(margin, "top", defaults.Top, 0, maxVerticalMargin), right,
                Points(margin, "bottom", defaults.Bottom, 0, maxVerticalMargin), left,
                Points(margin, "header", WordPageSetup.DefaultStoryDistance, 0, maxVerticalMargin),
                Points(margin, "footer", WordPageSetup.DefaultStoryDistance, 0, maxVerticalMargin),
                header.Lines, footer.Lines, firstHeader.Lines, firstFooter.Lines,
                differentFirstPage, header.Text, footer.Text, UsesDefaultPageNumbers() ? footer.Numbering : null,
                differentFirstPage ? firstHeader.Text : null, differentFirstPage ? firstFooter.Text : null,
                differentFirstPage && headerShared, differentFirstPage && footerShared,
                Columns: columns?.Count ?? WordPageSetup.DefaultColumns, ColumnGap: columns?.Gap ?? WordPageSetup.DefaultColumnGap);

            XElement? ReadStoryRoot(string? path, string kind)
            {
                if (path is null) return null;
                try
                {
                    return _budget.ChargeOnSuccess(budget => ReadXml(path, PageStoryRootName(kind), budget).Root);
                }
                catch (Exception error) when (error is InvalidDataException or IOException or XmlException)
                {
                    return null;
                }
            }

            (WordPageLine[] Lines, string? Text, string? Numbering) ProjectStory(
                string? path, XElement? root, string kind, string referenceType)
            {
                var editable = canEditSetup && (referenceType == "default" || differentFirstPage) ?
                    ReadEditablePageStory(kind, referenceType, ReadRoot) : null;
                // Capture editor values before projecting fields into the display tree.
                var text = editable?.Text;
                var numbering = editable?.Numbering;
                return (ReadLines(root), text, numbering);

                XElement? ReadRoot(string resolvedPath) =>
                    string.Equals(path, resolvedPath, StringComparison.OrdinalIgnoreCase) ? root : null;
            }

            static bool IsShared((string? Default, string? First) paths) => paths.First is not null &&
                string.Equals(paths.First, paths.Default, StringComparison.OrdinalIgnoreCase);

            double Points(XElement? element, string name, double fallback, double min, double max)
            {
                var value = PagePoints(element, name, fallback);
                return value >= min && value <= max ? value : Math.Min(fallback, max);
            }
        }

        private WordPageLine[] ReadLines(XElement? story)
        {
            if (story is null) return [];
            try
            {
                var lines = new List<WordPageLine>();
                var paragraphs = story.Elements(W("p")).Take(4).ToArray();
                if (UsesDefaultPageNumbers())
                    ProjectComplexPageFields(story, paragraphs);
                foreach (var p in paragraphs)
                {
                    if (!ParagraphAllowsDisplay(p)) continue;
                    var props = p.Element(W("pPr"));
                    var align = ReadAlignment(props, AttributeValue(props?.Element(W("pStyle"))) ?? _defaultStyleId);
                    // These control characters cannot occur in XML source text.
                    foreach (var field in p.Elements(W("fldSimple")))
                    {
                        var token = PageFieldToken((string?)field.Attribute(W("instr")));
                        if (token is not null && !HasHiddenFormatting(field))
                            field.ReplaceNodes(new XElement(W("r"), new XElement(W("t"), token)));
                    }
                    var text = ReadDisplayText(p);
                    if (text is { } line && (line.Length <= WordPageSetup.MaxStoryTextLength ||
                        line.Length <= WordPageSetup.MaxStoryTextLength + PageNumberSuffixLength && line.Contains('\f')))
                        lines.Add(new(line, ReadParagraphLayout(p), align ?? "left"));
                }
                return lines.ToArray();
            }
            catch (Exception error) when (error is InvalidDataException or IOException or XmlException)
            {
                // A missing or malformed optional story must not prevent body editing.
                return [];
            }
        }

        private bool UsesDefaultPageNumbers() => (_section?.Elements(W("pgNumType")).Take(2).ToArray() ?? []) switch
        {
            [] => true,
            [var numbering] => !numbering.Nodes().Any() && numbering.Attributes().All(attribute =>
                attribute.IsNamespaceDeclaration || attribute.Name == W("fmt") && attribute.Value == "decimal" ||
                attribute.Name == W("start") && attribute.Value == "1"),
            _ => false
        };

        private static string? PageFieldToken(string? instruction) => instruction?.Trim() switch
        {
            "PAGE" => "\f",
            "NUMPAGES" => "\v",
            _ => null
        };

        private void ProjectComplexPageFields(XElement story, XElement[] paragraphs)
        {
            const int maxMarkers = 64;
            var markers = story.Descendants(W("fldChar")).Take(maxMarkers + 1).ToArray();
            if (markers.Length > maxMarkers)
                return;

            // Track enclosing fields across the story before changing any result text.
            var fields = new Stack<bool>();
            var replacements = new List<(XElement[] Result, string Token)>();
            for (var index = 0; index < markers.Length; index++)
            {
                var topLevel = fields.Count == 0;
                var marker = markers[index];
                if (!UpdateDisplayField(marker, fields))
                    return;
                if (topLevel && index + 2 < markers.Length &&
                    marker.Parent?.Parent is { } paragraph && paragraphs.Contains(paragraph) &&
                    ParagraphAllowsDisplay(paragraph) &&
                    ReadComplexPageField(marker, markers[index + 1], markers[index + 2]) is { } replacement)
                    replacements.Add(replacement);
            }
            if (fields.Count != 0)
                return;

            // Only the read projection uses these XML-invalid tokens. Save never uses this tree.
            foreach (var (result, token) in replacements)
            {
                result[0].Value = token;
                foreach (var text in result.Skip(1))
                    text.Value = "";
            }
        }

        private (XElement[] Result, string Token)? ReadComplexPageField(XElement begin, XElement separate, XElement end)
        {
            if (!IsPlainFieldMarker(begin, "begin") || !IsPlainFieldMarker(separate, "separate") ||
                !IsPlainFieldMarker(end, "end"))
                return null;

            var firstRun = begin.Parent!;
            var lastRun = end.Parent!;
            if (firstRun.Parent != separate.Parent!.Parent || firstRun.Parent != lastRun.Parent)
                return null;

            const int maxRuns = 16;
            var runs = firstRun.ElementsAfterSelf().TakeWhile(run => run != lastRun).Prepend(firstRun)
                .Take(maxRuns).Append(lastRun).ToArray();
            if (runs.Length > maxRuns)
                return null;

            var contents = new XElement[runs.Length];
            for (var index = 0; index < runs.Length; index++)
            {
                var run = runs[index];
                if (run.Name != W("r") || HasOtherNodes(run) ||
                    run.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                        (attribute.Name.Namespace != _word || attribute.Name.LocalName is not ("rsidR" or "rsidRPr"))) ||
                    !PropertiesAllowDisplay(run, "rPr", "rStyle", null, "character"))
                    return null;
                var children = run.Elements().Take(3).ToArray();
                if (children.Length is < 1 or > 2 || children[^1].Name == W("rPr") ||
                    children.Length == 2 && children[0].Name != W("rPr"))
                    return null;
                contents[index] = children[^1];
            }

            var separator = Array.IndexOf(contents, separate);
            if (contents[0] != begin || contents[^1] != end || separator < 2 || separator >= contents.Length - 2)
                return null;

            var instruction = ReadFieldText(contents[1..separator], W("instrText"), 64);
            var result = contents[(separator + 1)..^1];
            var cached = ReadFieldText(result, W("t"), 10);
            return PageFieldToken(instruction) is { } token && cached is { Length: > 0 } && cached[0] != '0' &&
                cached.All(char.IsAsciiDigit) ? (result, token) : null;
        }

        private bool IsPlainFieldMarker(XElement marker, string type) =>
            (string?)marker.Attribute(W("fldCharType")) == type && !marker.Nodes().Any() &&
            marker.Attributes().All(attribute => attribute.IsNamespaceDeclaration || attribute.Name == W("fldCharType") ||
                attribute.Name == W("fldLock") && IsOff(attribute.Value) ||
                attribute.Name == W("dirty") && (IsOn(attribute.Value) || IsOff(attribute.Value)));

        private static string? ReadFieldText(XElement[] elements, XName name, int maxLength)
        {
            var text = new StringBuilder(maxLength);
            foreach (var element in elements)
            {
                if (element.Name != name || element.FirstNode is not XText { NextNode: null } part ||
                    element.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && attribute.Name != XNamespace.Xml + "space") ||
                    part.Value.Length > maxLength - text.Length)
                    return null;
                text.Append(part.Value);
            }
            return text.ToString();
        }
    }
}
