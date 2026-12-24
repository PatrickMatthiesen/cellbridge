using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private sealed record CommentMarker(XElement Xml, int Source, int Order, int? Position, int ParagraphLength,
            bool SuppressedText);
        private sealed record CommentAnchor(int Source, int Start, int Length);
        private sealed record CommentSpan(XElement Xml, int Start, int Length);
        private sealed record CommentParagraph(XElement Xml, int Length, bool Hidden, List<CommentSpan> Spans,
            Dictionary<XElement, int> Positions);

        private Dictionary<int, List<CommentMarker>> IndexCommentMarkers() => IndexCommentMarkers(null, out _);

        private Dictionary<int, List<CommentMarker>> IndexCommentMarkers(int? requestedSource, out CommentParagraph? requestedParagraph)
        {
            requestedParagraph = null;
            var result = new Dictionary<int, List<CommentMarker>>();
            var ranges = BlockRanges;
            var markerCount = 0;
            for (var index = 0; index < _blocks.Length; index++)
            {
                var block = _blocks[index];
                var markers = block.Descendants().Where(IsCommentAnchorMarker).Take(MaxComments * 3 + 1).ToArray();
                if (markers.Length > MaxComments * 3 - markerCount)
                    throw new InvalidDataException("The document exceeds the browser's comment anchor limit.");
                var paragraph = (markers.Length > 0 || index == requestedSource) && ranges[index].CanDisplay
                    ? MapCommentParagraph(block) : null;
                var suppressed = paragraph is { Length: 0 } &&
                    (paragraph.Hidden || block.Descendants().Any(IsExcludedDisplayContent));
                if (index == requestedSource && !suppressed && !ranges[index].ContinuesPermission)
                    requestedParagraph = paragraph;
                foreach (var marker in markers)
                {
                    var order = markerCount++;
                    if (ParseCommentId(marker) is not { } id)
                        continue;
                    if (!result.TryGetValue(id, out var sameComment))
                        result[id] = sameComment = [];
                    sameComment.Add(new CommentMarker(marker, index, order,
                        paragraph is not null && paragraph.Positions.TryGetValue(marker, out var offset) ? offset : null,
                        paragraph?.Length ?? 0, suppressed));
                }
            }
            return result;
        }

        private bool IsCommentAnchorMarker(XElement node) => node.Name.Namespace == _word &&
            node.Name.LocalName is "commentRangeStart" or "commentRangeEnd" or "commentReference";

        private CommentAnchor? ReadCommentAnchor(List<CommentMarker> markers)
        {
            CommentMarker? start = null;
            CommentMarker? end = null;
            CommentMarker? reference = null;
            foreach (var marker in markers)
            {
                switch (marker.Xml.Name.LocalName)
                {
                    case "commentRangeStart" when start is null && end is null && reference is null:
                        start = marker;
                        break;
                    case "commentRangeEnd" when end is null && reference is null:
                        end = marker;
                        break;
                    case "commentReference" when reference is null:
                        reference = marker;
                        break;
                    default:
                        return null;
                }
            }
            if (reference?.Position is not int point)
                return null;
            if (start is null || end is null)
                return reference.SuppressedText ? null : new CommentAnchor(reference.Source, point, 0);
            if (start.Position is not int first || end.Position is not int last)
                return null;
            if (start.Source != end.Source)
                return new CommentAnchor(start.Source, first, start.ParagraphLength - first);
            // A nonempty XML range can cover only hidden text.
            if (first == last && (start.ParagraphLength > 0 || start.SuppressedText))
                return null;
            return new CommentAnchor(start.Source, first, last - first);
        }

        private CommentParagraph? MapCommentParagraph(XElement paragraph)
        {
            if (paragraph.Name != W("p") || !_displayableDefaults || !StyleAllowsDisplay(_defaultCharacterStyleId, "character") ||
                !ParagraphAllowsDisplay(paragraph) || paragraph.Descendants().Any(IsDeletionRangeStart))
                return null;

            var spans = new List<CommentSpan>();
            var positions = new Dictionary<XElement, int>();
            var length = 0;
            var hidden = false;
            foreach (var child in paragraph.Elements())
            {
                if (child.Name == W("pPr"))
                    continue;
                var start = length;
                if (!MapCommentInline(child, positions, ref length, ref hidden))
                    return null;
                if (length != start)
                    spans.Add(new CommentSpan(child, start, length - start));
            }
            return new CommentParagraph(paragraph, length, hidden, spans, positions);
        }

        private bool MapCommentInline(XElement node, Dictionary<XElement, int> positions, ref int length, ref bool hidden)
        {
            if (node.Name.Namespace != _word)
                return false;
            switch (node.Name.LocalName)
            {
                case "r":
                    if (node.Elements().All(child => child.Name == W("rPr") || child.Name == W("commentReference")))
                    {
                        foreach (var reference in node.Elements(W("commentReference")))
                            positions[reference] = length;
                        return true;
                    }
                    if (!PropertiesAllowDisplay(node, "rPr", "rStyle", null, "character"))
                    {
                        hidden = true;
                        return !node.Descendants(W("fldChar")).Any();
                    }
                    foreach (var child in node.Elements())
                    {
                        if (child.Name == W("commentReference"))
                            positions[child] = length;
                        else if (CommentRunChildLength(child) is int childLength)
                            length += childLength;
                        else
                            return false;
                    }
                    return length <= MaxText;
                case "commentRangeStart" or "commentRangeEnd":
                    if (!node.Nodes().Any())
                        positions[node] = length;
                    return true;
                case "del" or "moveFrom":
                    return true;
                case "hyperlink" or "ins" or "moveTo" or "smartTag" or "customXml":
                    foreach (var child in node.Elements())
                        if (!MapCommentInline(child, positions, ref length, ref hidden))
                            return false;
                    return true;
                case "bookmarkStart" or "bookmarkEnd" or "proofErr":
                    return true;
                default:
                    return false;
            }
        }

        private int? CommentRunChildLength(XElement child)
        {
            if (child.Name.Namespace != _word)
                return null;
            return child.Name.LocalName switch
            {
                "t" when child.Nodes().All(node => node is XText) && !child.Value.Contains('\r') => child.Value.Length,
                "br" or "cr" or "tab" or "ptab" when !child.Nodes().Any() => 1,
                "rPr" or "lastRenderedPageBreak" => 0,
                _ => null
            };
        }

        private void AddCommentAnchor(CommentParagraph paragraph, int id, int start, int length)
        {
            if (start < 0 || length < 0 || start > paragraph.Length || length > paragraph.Length - start)
                throw new InvalidDataException("Choose a valid comment selection.");
            var end = start + length;
            ValidateCommentBoundary(paragraph, start);
            ValidateCommentBoundary(paragraph, end);

            // Insert the end first so splitting a run does not move the start offset.
            if (length == 0)
            {
                InsertCommentBoundary(paragraph, start, atEnd: false, CommentReferenceRun(id));
                return;
            }
            InsertCommentBoundary(paragraph, end, atEnd: true, CommentMarkerElement("commentRangeEnd", id), CommentReferenceRun(id));
            var updated = MapCommentParagraph(paragraph.Xml)!;
            InsertCommentBoundary(updated, start, atEnd: false, CommentMarkerElement("commentRangeStart", id));
        }

        private void ValidateCommentBoundary(CommentParagraph paragraph, int offset)
        {
            var span = paragraph.Spans.FirstOrDefault(span => offset > span.Start && offset < span.Start + span.Length);
            if (span is null)
                return;
            if (span.Xml.Name != W("r") || ReadRun(span.Xml, 0) is null)
                throw new InvalidDataException("Choose a comment selection outside unsupported inline Word content.");
            var within = offset - span.Start;
            foreach (var child in span.Xml.Elements())
            {
                var length = CommentRunChildLength(child)!.Value;
                if (within > 0 && within < length && child.Name == W("t"))
                {
                    var value = child.Value;
                    if (char.IsHighSurrogate(value[within - 1]) && char.IsLowSurrogate(value[within]))
                        throw new InvalidDataException("Choose a selection that does not split a character.");
                    return;
                }
                within -= length;
            }
        }

        private void InsertCommentBoundary(CommentParagraph paragraph, int offset, bool atEnd, params XElement[] markers)
        {
            var inside = paragraph.Spans.FirstOrDefault(span => offset > span.Start && offset < span.Start + span.Length);
            if (inside is not null)
            {
                SplitCommentRun(inside.Xml, offset - inside.Start, markers);
                return;
            }
            if (atEnd && paragraph.Spans.LastOrDefault(span => span.Start + span.Length == offset) is { } before)
                before.Xml.AddAfterSelf(markers);
            else if (paragraph.Spans.FirstOrDefault(span => span.Start == offset) is { } after)
                after.Xml.AddBeforeSelf(markers);
            else
                paragraph.Xml.Add(markers);
        }

        private void SplitCommentRun(XElement run, int offset, XElement[] markers)
        {
            var (left, right) = SplitTextRun(run, offset);
            run.ReplaceWith(left, markers, right);
        }

        private (XElement Left, XElement Right) SplitTextRun(XElement run, int offset, bool allowNoteReferences = false)
        {
            var left = new XElement(run.Name, run.Attributes());
            var right = new XElement(run.Name, run.Attributes());
            var position = 0;
            foreach (var node in run.Nodes())
            {
                if (node is XElement properties && properties.Name == W("rPr"))
                {
                    left.Add(properties);
                    right.Add(properties);
                    continue;
                }
                var length = node is XElement child && !(allowNoteReferences && IsNoteReference(child))
                    ? CommentRunChildLength(child)!.Value : 0;
                if (position >= offset)
                    right.Add(node);
                else if (position + length <= offset)
                    left.Add(node);
                else
                {
                    var text = (XElement)node;
                    var boundary = offset - position;
                    left.Add(SplitTextElement(text, text.Value[..boundary]));
                    right.Add(SplitTextElement(text, text.Value[boundary..]));
                }
                position += length;
            }
            return (left, right);
        }

        private static XElement SplitTextElement(XElement original, string text)
        {
            var split = new XElement(original.Name, original.Attributes(), text);
            if (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]))
                split.SetAttributeValue(XNamespace.Xml + "space", "preserve");
            return split;
        }

        private XElement CommentMarkerElement(string name, int id) => new(W(name), new XAttribute(W("id"), CommentId(id)));

        private XElement CommentReferenceRun(int id) => new(W("r"), CommentMarkerElement("commentReference", id));

        private void MirrorCommentAnchor(List<CommentMarker> markers, CommentMarker[] replies, int id)
        {
            var sourceStart = markers.Find(marker => marker.Xml.Name == W("commentRangeStart"));
            var sourceEnd = markers.Find(marker => marker.Xml.Name == W("commentRangeEnd"));
            var sourceReference = markers.Single(marker => marker.Xml.Name == W("commentReference"));
            if (sourceStart is not null && sourceEnd is not null)
            {
                LastMatchingMarker(sourceStart, replies).AddAfterSelf(CommentMarkerElement("commentRangeStart", id));
                LastMatchingMarker(sourceEnd, replies).AddAfterSelf(CommentMarkerElement("commentRangeEnd", id));
                LastMatchingMarker(sourceReference, replies, runParent: true).Parent!.AddAfterSelf(CommentReferenceRun(id));
            }
            else
            {
                LastMatchingMarker(sourceReference, replies, runParent: true).AddAfterSelf(CommentMarkerElement("commentReference", id));
            }
        }

        private static XElement LastMatchingMarker(CommentMarker source, CommentMarker[] replies, bool runParent = false)
        {
            var parent = runParent ? source.Xml.Parent?.Parent : source.Xml.Parent;
            var latest = source;
            foreach (var reply in replies)
                if (reply.Order > latest.Order && reply.Source == source.Source && reply.Position == source.Position &&
                    reply.Xml.Name == source.Xml.Name && (runParent ? reply.Xml.Parent?.Parent : reply.Xml.Parent) == parent)
                    latest = reply;
            return latest.Xml;
        }

        private void RemoveCommentMarker(XElement marker)
        {
            var run = marker.Name == W("commentReference") && marker.Parent?.Name == W("r") ? marker.Parent : null;
            marker.Remove();
            if (run is not null && !HasOtherNodes(run) && run.Elements().All(child => child.Name == W("rPr")))
                run.Remove();
        }
    }
}
