using System.Text;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed record Bounds(double X, double Y, double Width, double Height);

    private sealed partial class Deck
    {
        private sealed record PlaceholderIndex(Dictionary<uint, XElement> ByIndex, Dictionary<string, XElement> ByType);
        private sealed record ShapeFormatting(Bounds? Bounds, XElement? Transform, XElement? Layout, XElement? Master,
            XElement? MasterStyle, bool IsTitle, XElement? FontReference);
        private readonly Dictionary<string, PlaceholderIndex> _placeholders = new(StringComparer.OrdinalIgnoreCase);

        private BrowserShape? ReadShape(Slide slide, XElement shape, ParagraphFingerprint? fingerprint, GroupFrame? parent,
            ref int remainingText, ref int remainingParagraphs,
            out bool incomplete)
        {
            incomplete = true;
            var id = Id(ShapeProperties(shape));
            if (id is 0 or > int.MaxValue || slide.AmbiguousIds.Contains(id) &&
                slide.TextOnlyTables.GetValueOrDefault(id) != shape)
                return null;
            if (shape.Name == P + "graphicFrame")
            {
                if (IsChartFrame(shape))
                    return ReadChartShape(slide, shape, (int)id, fingerprint is not null, out incomplete);
                return ReadTableShape(slide, shape, (int)id, fingerprint is not null, parent,
                    ref remainingText, ref remainingParagraphs, out incomplete);
            }
            if (shape.Name != P + "sp" && shape.Name != P + "pic" && shape.Name != P + "cxnSp")
                return null;
            var formatting = ShapeLayout(slide, shape, parent is not null);
            if (formatting.Bounds is not { } bounds)
                return null;
            var x = bounds.X;
            var y = bounds.Y;
            BrowserSlideMatrix? groupMatrix = null;
            if (parent is { } group)
            {
                if (ReadGroupedShapeTransform(formatting.Transform, bounds, group) is not { } world)
                    return null;
                (x, y) = (world.X, world.Y);
                groupMatrix = world.Matrix;
            }

            incomplete = false;
            var paragraphs = fingerprint is null ? null : new List<BrowserSlideParagraph>();
            BrowserSlideFormat? firstStyle = null;
            var body = shape.Name == P + "sp" ? shape.Element(P + "txBody") : null;
            var (canAddText, editableTextBox) = paragraphs is null ? default : ShapeTextEdits(shape, formatting, parent?.Locked == true);
            if (body is not null && !HasTextContent(shape, body))
                body = null;
            var editableBody = paragraphs is not null && body is not null && parent?.Locked != true && CanEditBody(shape, body);
            foreach (var paragraph in body?.Elements(A + "p") ?? [])
            {
                var text = paragraphs is null ? null : new StringBuilder();
                remainingText -= ReadParagraphText(paragraph, text);
                if (--remainingParagraphs < 0 || remainingText < 0)
                    throw new InvalidDataException("The presentation exceeds the browser's text limit.");
                var (format, digest, mixedProperties, typeface) = ReadParagraphFormat(slide, paragraph, body!, formatting, fingerprint);
                if (paragraphs is null)
                    continue;
                var editable = editableBody && CanEditParagraph(paragraph, allowBreaks: true);
                firstStyle ??= format;
                paragraphs.Add(new BrowserSlideParagraph(text!.ToString(), _locked || !editable, format,
                    mixedProperties is null ? null : true, digest, mixedProperties, typeface));
                incomplete |= !editable;
            }
            var drawing = ReadDrawing(slide, shape, formatting, fingerprint is not null, parent is not null,
                body is not null && paragraphs is not null, out var textInsets, ref incomplete);
            if (paragraphs is null)
                return null;
            if (firstStyle is null && drawing is null)
            {
                incomplete = true;
                return null;
            }

            var hyperlink = drawing?.CanRotate == true ? ReadObjectHyperlink(slide, shape) : null;
            if (hyperlink?.Target is { } target)
                _budget.Charge((long)target.Length * sizeof(char));

            return new BrowserShape((int)id, x, y, bounds.Width, bounds.Height, firstStyle?.FontSize ?? 24,
                firstStyle?.Bold ?? false, firstStyle?.Color, paragraphs.ToArray(),
                parent is null ? BrowserPlaceholderRole(shape) : null,
                drawing, body is null ? null : ReadTextBox(body, formatting, textInsets, editableTextBox is not null),
                groupMatrix, parent?.Path,
                GroupTransform: parent is null || (bounds.Width == 0 || bounds.Height == 0) && !IsSupportedStraightLine(shape) ||
                    !TryReadObjectLocks(shape, out var locks) ? null :
                    GroupObjectTransform(parent, locks, isTable: false),
                Placeholder: editableBody ? ReadSlideLayoutPlaceholder(slide.Tree, shape) : null,
                CanEditLink: hyperlink is not null, Link: hyperlink?.Target,
                CanAddText: canAddText, CanEditTextBox: editableTextBox is not null);
        }

        private ShapeFormatting? EditableShapeLayout(Slide slide, XElement shape)
        {
            if (IsHidden(shape) || !TryReadGroupParent(slide, shape, out var parent) || parent?.Locked == true)
                return null;

            var formatting = ShapeLayout(slide, shape, parent is not null);
            return formatting.Bounds is { } bounds &&
                (parent is null || ReadGroupedShapeTransform(formatting.Transform, bounds, parent) is not null)
                ? formatting : null;
        }

        private bool IsHidden(XElement shape) => IsOn((string?)ShapeProperties(shape)?.Attribute("hidden"));

        private XElement? Placeholder(XElement shape) =>
            shape.Element(P + "nvSpPr")?.Element(P + "nvPr")?.Element(P + "ph");

        private ShapeFormatting ShapeLayout(Slide slide, XElement shape, bool grouped)
        {
            var placeholder = Placeholder(shape);
            var type = (string?)placeholder?.Attribute("type") ?? "obj";
            XElement? layoutShape = null;
            XElement? masterShape = null;
            XElement? masterStyle = null;
            if (placeholder is not null && slide.Layout is { } layout)
            {
                var layoutIndex = Placeholders(layout.Path, P + "sldLayout");
                var index = (uint?)placeholder.Attribute("idx") ?? 0;
                layoutShape = layoutIndex.ByIndex.GetValueOrDefault(index);
                if (layoutShape is null && placeholder.Attribute("idx") is null)
                    layoutShape = layoutIndex.ByType.GetValueOrDefault(PlaceholderType(type));
                var layoutType = (string?)Placeholder(layoutShape ?? shape)?.Attribute("type") ?? type;
                type = placeholder.Attribute("type") is null ? layoutType : type;
                if (layout.MasterPath is { } master)
                    masterShape = Placeholders(master, P + "sldMaster").ByType.GetValueOrDefault(PlaceholderType(layoutType));
            }
            if (slide.Layout?.MasterPath is { } masterPath)
            {
                var styles = Root(masterPath, P + "sldMaster").Element(P + "txStyles");
                masterStyle = styles?.Element(P + (placeholder is null ? "otherStyle" : PlaceholderType(type) switch
                {
                    "title" => "titleStyle",
                    "body" => "bodyStyle",
                    _ => "otherStyle"
                }));
            }

            var directTransform = grouped ? OnlyElement(OnlyElement(shape, P + "spPr"), A + "xfrm") : Transform(shape);
            var layoutTransform = Transform(layoutShape);
            var masterTransform = Transform(masterShape);
            var title = PlaceholderType(type) == "title";
            var bounds = ReadBounds(directTransform, shape.Name == P + "cxnSp" ||
                shape.Name == P + "sp" && HasStraightLinePreset(shape));
            if (!grouped)
                bounds ??= ReadBounds(layoutTransform) ?? ReadBounds(masterTransform) ??
                    (placeholder is null ? null : PlaceholderBounds(title));
            var transform = grouped ? directTransform : directTransform ?? layoutTransform ?? masterTransform;
            return new ShapeFormatting(bounds, transform, layoutShape, masterShape,
                masterStyle, title, FontReference(shape) ?? FontReference(layoutShape) ?? FontReference(masterShape));
        }

        private PlaceholderIndex Placeholders(string path, XName root)
        {
            if (_placeholders.TryGetValue(path, out var index))
                return index;
            index = new PlaceholderIndex([], new Dictionary<string, XElement>(StringComparer.Ordinal));
            foreach (var shape in ShapeTree(Root(path, root)).Elements(P + "sp"))
            {
                if (Placeholder(shape) is not { } placeholder)
                    continue;
                index.ByIndex.TryAdd((uint?)placeholder.Attribute("idx") ?? 0, shape);
                index.ByType.TryAdd(PlaceholderType((string?)placeholder.Attribute("type") ?? "obj"), shape);
            }
            _placeholders.Add(path, index);
            return index;
        }

        private static string PlaceholderType(string type) => type switch
        {
            "title" or "ctrTitle" => "title",
            "body" or "obj" or "subTitle" or "chart" or "tbl" or "clipArt" or "dgm" or "media" or "pic" => "body",
            _ => type
        };

        private XElement? Transform(XElement? shape) => shape?.Element(P + "spPr")?.Element(A + "xfrm");

        private Bounds? ReadBounds(XElement? transform, bool allowFlatLine = false)
        {
            var offset = OnlyElement(transform, A + "off");
            var extent = OnlyElement(transform, A + "ext");
            return Number(offset, "x") is { } x && Number(offset, "y") is { } y &&
                Number(extent, "cx") is >= 0 and { } width && Number(extent, "cy") is >= 0 and { } height &&
                (allowFlatLine ? width > 0 || height > 0 : width > 0 && height > 0)
                ? new Bounds(x / EmuPerPoint, y / EmuPerPoint, width / EmuPerPoint, height / EmuPerPoint)
                : null;
        }

        private Bounds PlaceholderBounds(bool title) => title
            ? new Bounds(_width * 0.075, _height * 0.10, _width * 0.85, _height * 0.18)
            : new Bounds(_width * 0.075, _height * 0.31, _width * 0.85, _height * 0.55);

        private bool HasTextContent(XElement shape, XElement body) =>
            IsOn((string?)shape.Element(P + "nvSpPr")?.Element(P + "cNvSpPr")?.Attribute("txBox")) ||
            Placeholder(shape) is not null ||
            body.Elements(A + "p").Any(paragraph => paragraph.Elements().Any(element =>
                element.Name != A + "pPr" && element.Name != A + "endParaRPr"));

        private bool CanEditBody(XElement shape, XElement body)
        {
            var locks = shape.Element(P + "nvSpPr")?.Element(P + "cNvSpPr")?.Elements(A + "spLocks") ?? [];
            return HasTextContent(shape, body) && shape.Elements(P + "txBody").Count() == 1 &&
                !locks.Any(element => IsOn((string?)element.Attribute("noTextEdit")) || IsOn((string?)element.Attribute("noSelect"))) &&
                body.Elements().All(element => element.Name == A + "bodyPr" || element.Name == A + "lstStyle" || element.Name == A + "p");
        }

        private bool CanEditParagraph(XElement paragraph, bool allowBreaks = false) =>
            paragraph.Elements(A + "pPr").Take(2).Count() <= 1 &&
            paragraph.Elements().All(element => element.Name == A + "pPr" || element.Name == A + "endParaRPr" ||
                allowBreaks && element.Name == A + "br" && element.Elements().Take(2).Count() <= 1 &&
                element.Nodes().All(node => node is XElement child && child.Name == A + "rPr" ||
                    node is XText whitespace && string.IsNullOrWhiteSpace(whitespace.Value)) ||
                element.Name == A + "r" && element.Elements(A + "t").Count() == 1 &&
                element.Element(A + "t")!.Nodes().All(node => node is XText) &&
                element.Elements().All(child => child.Name == A + "rPr" || child.Name == A + "t")) &&
            (!allowBreaks || paragraph.Element(A + "endParaRPr")?.ElementsAfterSelf().Any() != true) &&
            !paragraph.Descendants().Any(element => element.Name == A + "hlinkClick" || element.Name == A + "hlinkMouseOver");

        private string ParagraphText(XElement paragraph)
        {
            var text = new StringBuilder();
            ReadParagraphText(paragraph, text);
            return text.ToString();
        }

        private int ReadParagraphText(XElement paragraph, StringBuilder? text,
            Action<XElement, int, int>? readRun = null)
        {
            var length = 0;
            foreach (var element in paragraph.Elements())
            {
                if (element.Name == A + "r" || element.Name == A + "fld")
                {
                    var value = element.Element(A + "t")?.Value;
                    if (value is { Length: > 0 })
                        readRun?.Invoke(element, length, value.Length);
                    length += value?.Length ?? 0;
                    text?.Append(value);
                }
                else if (element.Name == A + "br")
                {
                    length++;
                    text?.Append('\n');
                }
                if (length > MaxParagraphText)
                    throw new InvalidDataException("The presentation exceeds the browser's paragraph size limit.");
            }
            return length;
        }

        private bool ReplaceText(XElement paragraph, string text)
        {
            var before = ParagraphText(paragraph);
            if (before == text)
                return false;
            var runs = paragraph.Elements(A + "r").Select(run => run.Element(A + "t")!).ToArray();
            if (runs.Length == 0)
            {
                var end = paragraph.Element(A + "endParaRPr");
                var run = new XElement(A + "r", end is null ? null : new XElement(A + "rPr", end.Attributes(), end.Nodes()),
                    new XElement(A + "t", text));
                if (end is not null)
                    end.AddBeforeSelf(run);
                else
                    paragraph.Add(run);
                return true;
            }

            var (prefix, oldEnd, newEnd) = ChangedTextRange(before, text);
            int oldOffset = 0, newOffset = 0;
            for (var index = 0; index < runs.Length; index++)
            {
                var run = runs[index];
                var current = run.Value;
                oldOffset += current.Length;
                var boundary = ReplacementBoundary(text, prefix, oldEnd, newEnd, oldOffset, newOffset, index == runs.Length - 1);
                var replacement = text.AsSpan(newOffset, boundary - newOffset);
                if (!replacement.SequenceEqual(current))
                    run.Value = replacement.ToString();
                newOffset = boundary;
            }
            return true;
        }

        private bool ReplaceParagraphText(XElement paragraph, string text)
        {
            if (!text.Contains('\n') && paragraph.Element(A + "br") is null)
                return ReplaceText(paragraph, text);

            var before = ParagraphText(paragraph);
            if (before == text)
                return false;

            var source = paragraph.Nodes().ToArray();
            var result = new List<XNode>(source.Length);
            var end = paragraph.Element(A + "endParaRPr");
            XElement? previousBreak = null;
            int oldStart = 0, newStart = 0, startIndex = 0;
            foreach (var (index, oldBreak, newBreak) in MatchParagraphBreaks(source, before, text))
            {
                var element = (XElement)source[index];
                ReplaceParagraphSpan(source.AsSpan(startIndex, index - startIndex), before.AsSpan(oldStart, oldBreak - oldStart),
                    text.AsSpan(newStart, newBreak - newStart), element.Element(A + "rPr"), result);
                result.Add(element);
                previousBreak = element;
                oldStart = oldBreak + 1;
                newStart = newBreak + 1;
                startIndex = index + 1;
            }

            var endIndex = end is null ? source.Length : Array.IndexOf(source, end);
            ReplaceParagraphSpan(source.AsSpan(startIndex, endIndex - startIndex), before.AsSpan(oldStart),
                text.AsSpan(newStart), end ?? previousBreak?.Element(A + "rPr"), result);
            if (text.Length == 0 && !result.OfType<XElement>().Any(element => element.Name == A + "r"))
                result.Add(new XElement(A + "r", end is null ? null : new XElement(A + "rPr", end.Attributes(), end.Nodes()),
                    new XElement(A + "t", "")));
            result.AddRange(source.AsSpan(endIndex));
            paragraph.ReplaceNodes(result);
            return true;
        }

        private List<(int Index, int OldBreak, int NewBreak)> MatchParagraphBreaks(XNode[] source, string before, string text)
        {
            var (prefix, oldEnd, newEnd) = ChangedTextRange(before, text);
            var matches = new List<(int Index, int OldBreak, int NewBreak)>();
            var changedBreaks = new List<(int Index, int Offset)>();
            var oldOffset = 0;
            // Match breaks in the unchanged prefix and suffix by position, then carry forward the
            // breaks within the edited range in order. Prefer breaks next to unchanged text when
            // some breaks were added or removed.
            for (var index = 0; index < source.Length; index++)
            {
                if (source[index] is not XElement element)
                    continue;
                if (element.Name == A + "r")
                    oldOffset += element.Element(A + "t")!.Value.Length;
                if (element.Name != A + "br")
                    continue;

                if (oldOffset < prefix)
                    matches.Add((index, oldOffset, oldOffset));
                else if (oldOffset >= oldEnd)
                    matches.Add((index, oldOffset, newEnd + oldOffset - oldEnd));
                else
                    changedBreaks.Add((index, oldOffset));
                oldOffset++;
            }

            var newBreaks = new List<int>();
            for (var offset = prefix; offset < newEnd; offset++)
            {
                if (text[offset] == '\n')
                    newBreaks.Add(offset);
            }
            var matchCount = Math.Min(changedBreaks.Count, newBreaks.Count);
            int oldIndex = 0, newIndex = 0;
            for (var pair = 0; pair < matchCount; pair++)
            {
                var spareOld = changedBreaks.Count - oldIndex - (matchCount - pair);
                var spareNew = newBreaks.Count - newIndex - (matchCount - pair);
                // Large imported paragraphs use ordered pairs without searching every candidate.
                if (changedBreaks.Count <= MaxParagraphBreaks && spareOld + spareNew > 0)
                {
                    var bestScore = -1;
                    int bestOld = oldIndex, bestNew = newIndex;
                    for (var skip = 0; skip <= Math.Max(spareOld, spareNew); skip++)
                    {
                        var candidateOld = oldIndex + (spareOld == 0 ? 0 : skip);
                        var candidateNew = newIndex + (spareNew == 0 ? 0 : skip);
                        var score = BreakContext(before, changedBreaks[candidateOld].Offset, text, newBreaks[candidateNew]);
                        if (score > bestScore)
                        {
                            bestScore = score;
                            bestOld = candidateOld;
                            bestNew = candidateNew;
                        }
                    }
                    (oldIndex, newIndex) = (bestOld, bestNew);
                }
                var (index, oldBreak) = changedBreaks[oldIndex++];
                matches.Add((index, oldBreak, newBreaks[newIndex++]));
            }
            matches.Sort(static (left, right) => left.Index.CompareTo(right.Index));
            return matches;
        }

        private static int BreakContext(string before, int oldBreak, string text, int newBreak)
        {
            const int contextLength = 16;
            var left = 0;
            while (left < contextLength && oldBreak > left && newBreak > left &&
                before[oldBreak - left - 1] == text[newBreak - left - 1] && before[oldBreak - left - 1] != '\n')
                left++;
            var right = 0;
            while (right < contextLength && oldBreak + right + 1 < before.Length && newBreak + right + 1 < text.Length &&
                before[oldBreak + right + 1] == text[newBreak + right + 1] && before[oldBreak + right + 1] != '\n')
                right++;
            return left + right;
        }

        private void ReplaceParagraphSpan(ReadOnlySpan<XNode> source, ReadOnlySpan<char> before, ReadOnlySpan<char> text,
            XElement? insertionStyle, List<XNode> result)
        {
            var lastPart = source.Length - 1;
            while (lastPart >= 0 && !IsTextPart(source[lastPart]))
                lastPart--;
            if (lastPart < 0)
            {
                result.AddRange(source);
                AppendParagraphParts(result, null, insertionStyle, text);
                return;
            }

            var (prefix, oldEnd, newEnd) = ChangedTextRange(before, text);
            int oldOffset = 0, newOffset = 0;
            for (var index = 0; index < source.Length; index++)
            {
                var node = source[index];
                if (!IsTextPart(node))
                {
                    result.Add(node);
                    continue;
                }

                var part = (XElement)node;
                oldOffset += part.Name == A + "br" ? 1 : part.Element(A + "t")!.Value.Length;
                var boundary = ReplacementBoundary(text, prefix, oldEnd, newEnd, oldOffset, newOffset, index == lastPart);
                AppendParagraphParts(result, part, part.Element(A + "rPr"), text[newOffset..boundary]);
                newOffset = boundary;
            }

            bool IsTextPart(XNode node) => node is XElement part && (part.Name == A + "r" || part.Name == A + "br");
        }

        private void AppendParagraphParts(List<XNode> result, XElement? source, XElement? style, ReadOnlySpan<char> text)
        {
            var breaks = text.Count('\n');
            var originalText = source?.Element(A + "t");
            if (originalText is not null && breaks == 0)
            {
                if (!text.SequenceEqual(originalText.Value))
                    originalText.Value = text.ToString();
                result.Add(source!);
                return;
            }
            if (source is not null && originalText is null && text.SequenceEqual("\n"))
            {
                result.Add(source);
                return;
            }
            if (text.IsEmpty)
                return;

            // Account for copies of imported properties before expanding the textarea into XML nodes.
            long partCost = 384;
            foreach (var element in style?.DescendantsAndSelf() ?? [])
            {
                partCost += 256L + element.Name.LocalName.Length * 4L;
                foreach (var attribute in element.Attributes())
                    partCost += 128L + (attribute.Name.LocalName.Length + attribute.Value.Length) * 4L;
                foreach (var node in element.Nodes().OfType<XText>())
                    partCost += 96L + node.Value.Length * 4L;
            }
            _budget.Charge(partCost * (breaks * 2 + 1L) + text.Length * 4L);

            while (!text.IsEmpty)
            {
                var lineBreak = text.IndexOf('\n');
                var line = lineBreak < 0 ? text : text[..lineBreak];
                if (!line.IsEmpty)
                {
                    if (originalText is not null)
                    {
                        if (!line.SequenceEqual(originalText.Value))
                            originalText.Value = line.ToString();
                        result.Add(source!);
                        originalText = null;
                    }
                    else
                        result.Add(new XElement(A + "r", CopyStyle(), new XElement(A + "t", line.ToString())));
                }
                if (lineBreak < 0)
                    break;
                result.Add(new XElement(A + "br", CopyStyle()));
                text = text[(lineBreak + 1)..];
            }

            XElement? CopyStyle() => style is null ? null : new XElement(A + "rPr", style.Attributes(), style.Nodes());
        }

        private static (int Prefix, int OldEnd, int NewEnd) ChangedTextRange(ReadOnlySpan<char> before, ReadOnlySpan<char> text)
        {
            // Keep the boundaries of unchanged runs and avoid splitting UTF-16 surrogate pairs.
            int prefix = 0, suffix = 0;
            while (prefix < Math.Min(before.Length, text.Length) && before[prefix] == text[prefix])
                prefix++;
            if (prefix != 0 && char.IsHighSurrogate(before[prefix - 1]))
                prefix--;
            while (suffix < Math.Min(before.Length, text.Length) - prefix && before[^(suffix + 1)] == text[^(suffix + 1)])
                suffix++;
            if (suffix != 0 && char.IsLowSurrogate(before[^suffix]))
                suffix--;

            return (prefix, before.Length - suffix, text.Length - suffix);
        }

        private static int ReplacementBoundary(ReadOnlySpan<char> text, int prefix, int oldEnd, int newEnd,
            int oldOffset, int newOffset, bool lastPart)
        {
            var boundary = lastPart ? text.Length
                : oldOffset >= oldEnd ? newEnd + oldOffset - oldEnd
                : oldOffset <= prefix ? oldOffset
                : Math.Min(oldOffset, newEnd);
            if (boundary > newOffset && boundary < text.Length && char.IsHighSurrogate(text[boundary - 1]))
                boundary--;
            return boundary;
        }
    }
}
