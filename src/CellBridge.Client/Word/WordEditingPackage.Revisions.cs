using System.Globalization;
using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private sealed record RevisionEntry(WordTrackedChange View, XElement Element);

        internal WordTrackedChange[] ReadRevisions(int maxRevisions, int remainingText, string limitMessage)
        {
            var revisions = new List<WordTrackedChange>();
            foreach (var source in ReviewableBlocks(_blocks.Length))
            {
                var paragraph = new List<RevisionEntry>();
                if (ReadReviewParagraph(source, _blocks[source], paragraph) is null)
                    continue;
                foreach (var entry in paragraph)
                {
                    remainingText -= entry.View.Text.Length;
                    if (revisions.Count == maxRevisions || remainingText < 0)
                        throw new InvalidDataException(limitMessage);
                    revisions.Add(entry.View);
                }
            }
            return revisions.ToArray();
        }

        private IEnumerable<int> ReviewableBlocks(int count)
        {
            var ranges = count == _blocks.Length ? BlockRanges : _blockRanges ?? ScanBlockRanges(count);
            for (var index = 0; index < count; index++)
            {
                if (ranges[index].Isolated && _blocks[index].Name == W("p"))
                    yield return index;
            }
        }

        private WordParagraphProjection? ReviewParagraph(int index, XElement block) => ReadReviewParagraph(index, block);

        private WordParagraphProjection? ReadReviewParagraph(int source, XElement block, List<RevisionEntry>? revisions = null)
        {
            var properties = block.Element(W("pPr"));
            var paragraphMark = properties?.Element(W("rPr"))?.Elements().Where(IsTextRevision).ToArray() ?? [];
            var hasRev = paragraphMark.Length != 0 || block.Elements().Any(IsTextRevision);
            if (!hasRev && !block.Elements().Any(IsCommentRangeBoundary) &&
                !block.Elements(W("r")).Elements(W("commentReference")).Any())
                return null;
            if (!_displayableDefaults || !StyleAllowsDisplay(_defaultCharacterStyleId, "character") ||
                !ParagraphAllowsDisplay(block) || HasOtherNodes(block) || paragraphMark.Length > 1 ||
                properties?.Elements(W("rPr")).Skip(1).Any() == true ||
                properties?.Descendants().Any(node => IsTextRevision(node) && !paragraphMark.Contains(node) ||
                    node.Name.Namespace == _word && node.Name.LocalName is "moveFrom" or "moveTo") == true)
                return null;

            var runs = new List<WordRunProjection>();
            var offset = 0;
            var ids = new HashSet<string>(StringComparer.Ordinal);
            foreach (var child in block.Elements())
            {
                if (child == properties || IsReviewMarker(child))
                    continue;
                if (child.Name == W("r"))
                {
                    if (ReadReviewRun(child, runs.Count) is not { } run)
                        return null;
                    runs.Add(run);
                    offset += run.Text.Length;
                    continue;
                }
                if (!IsTextRevision(child) || ReadTrackedRuns(child) is not { } tracked ||
                    !ReadRevisionId(child, ids, out var id))
                    return null;

                var insertion = child.Name == W("ins");
                var text = string.Concat(tracked.Select(run => run.Text));
                revisions?.Add(Revision(source, child, id, insertion ? "insert" : "delete", text, offset,
                    insertion ? text.Length : 0, canReview: true));
                if (insertion)
                {
                    foreach (var run in tracked)
                        runs.Add(run with { SourceRun = runs.Count });
                    offset += text.Length;
                }
            }

            if (paragraphMark.Length == 1)
            {
                var marker = paragraphMark[0];
                if (marker.Nodes().Any() || !ReadRevisionId(marker, ids, out var id))
                    return null;
                revisions?.Add(Revision(source, marker, id, marker.Name == W("ins") ? "paragraphInsert" : "paragraphDelete",
                    "¶", offset, 0, CanMergeParagraphMark(source)));
            }

            var styleId = AttributeValue(properties?.Element(W("pStyle"))) ?? _defaultStyleId;
            var spacing = ReadLineSpacing(properties);
            return new WordParagraphProjection(source, ReadStyleKind(styleId), ReadAlignment(properties, styleId) ?? "left",
                runs.ToArray(), ReadOnly: true, List: properties is null ? null : ReadList(properties),
                Restriction: hasRev ? WordProjectionRestriction.TrackedChanges : WordProjectionRestriction.Comments,
                LineSpacing: spacing.Multiple, LineRule: spacing.Rule, LineTwips: spacing.Twips);
        }

        private bool IsTextRevision(XElement element) => element.Name == W("ins") || element.Name == W("del");

        private bool IsCommentRangeBoundary(XElement element) => element.Name == W("commentRangeStart") ||
            element.Name == W("commentRangeEnd");

        private bool IsReviewMarker(XElement element) => !element.Nodes().Any() &&
            (element.Name == W("proofErr") ||
             (IsCommentRangeBoundary(element) || element.Name == W("bookmarkStart") || element.Name == W("bookmarkEnd")) &&
             element.Attribute(W("id")) is { Value.Length: > 0 });

        private WordRunProjection? ReadReviewRun(XElement element, int index)
        {
            var references = element.Elements(W("commentReference"));
            if (!references.Any())
                return ReadRun(element, index);
            if (HasOtherNodes(element) || references.Any(reference =>
                reference.Nodes().Any() || reference.Attribute(W("id")) is null))
                return null;
            if (element.Elements().All(child => child.Name == W("rPr") || child.Name == W("commentReference")))
                return new WordRunProjection("", SourceRun: index);
            var textRun = new XElement(element);
            textRun.Elements(W("commentReference")).Remove();
            return ReadRun(textRun, index);
        }

        private WordRunProjection[]? ReadTrackedRuns(XElement revision)
        {
            if (HasOtherNodes(revision) || !revision.HasElements)
                return null;
            var deletion = revision.Name == W("del");
            var runs = new List<WordRunProjection>();
            foreach (var original in revision.Elements())
            {
                if (original.Name != W("r") || deletion && original.Elements(W("t")).Any())
                    return null;
                var run = original;
                if (deletion)
                {
                    run = new XElement(original);
                    run.Attribute(W("rsidDel"))?.Remove();
                    RenameRevisionText(run, "delText", "t");
                }
                if (ReadRun(run, runs.Count) is not { } read)
                    return null;
                runs.Add(read);
            }
            return runs.ToArray();
        }

        private bool ReadRevisionId(XElement element, HashSet<string> ids, out string id)
        {
            id = "";
            if (!long.TryParse((string?)element.Attribute(W("id")), NumberStyles.AllowLeadingSign,
                    CultureInfo.InvariantCulture, out var value) ||
                (string?)element.Attribute(W("author")) is not { Length: > 0 })
                return false;
            id = value.ToString(CultureInfo.InvariantCulture);
            return ids.Add(id);
        }

        private RevisionEntry Revision(int source, XElement element, string id, string kind, string text, int start,
            int length, bool canReview) => new(new WordTrackedChange(kind + ":" + id, source, kind, text,
                (string)element.Attribute(W("author"))!, (string?)element.Attribute(W("date")),
                start, length, canReview && !_locked), element);

        private bool IsReviewableParagraph(int source) =>
            !_locked && (uint)source < (uint)_blocks.Length && ReviewableBlocks(source + 1).Contains(source);

        private RevisionEntry? FindRevision(int source, string? id)
        {
            var revisions = new List<RevisionEntry>();
            return ReadReviewParagraph(source, _blocks[source], revisions) is null
                ? null : revisions.Find(entry => entry.View.Id == id);
        }

        private void ApplyRevision(WordReviewAction action, string author)
        {
            var source = action.Source;
            if (!IsReviewableParagraph(source))
                throw new InvalidDataException("Choose a paragraph that can be reviewed in the browser.");
            var block = _blocks[source];
            if (action.Kind == "suggest")
            {
                if (block.Element(W("hyperlink")) is not null)
                    throw new InvalidDataException("Use Word to suggest changes in paragraphs containing hyperlinks.");
                if (block.Elements(W("bookmarkStart")).Any(marker => (string?)marker.Attribute(W("name")) != "_GoBack"))
                    throw new InvalidDataException("Edit bookmarked headings directly or use Word to suggest changes.");
                if (action.Text is null || ReadParagraph(source, block) is not { } paragraph)
                    throw new InvalidDataException("Only editable paragraphs can receive a text suggestion.");
                var revision = CreateRevisionWriter(author);
                RewriteRevisionText(block, paragraph.Runs, action.Text,
                    runs => revision("del", runs),
                    run => revision("ins", run));
                return;
            }

            if (FindRevision(source, action.Id) is not { } target ||
                !target.View.CanReview || action.Start is int start && start != target.View.Start ||
                action.Length is int length && length != target.View.Length)
                throw new InvalidDataException("Choose a current tracked change that can be reviewed in the browser.");

            var element = target.Element;
            if (action.Kind == "editInsertion")
            {
                if (target.View.Kind != "insert" || action.Text is null)
                    throw new InvalidDataException("Choose an inserted text change to edit.");
                if (action.Text.Length == 0)
                    element.Remove();
                else
                    RewriteRevisionText(element, ReadTrackedRuns(element)!, action.Text, wrapDeletion: null, run => run);
                return;
            }

            ApplyDecision(source, target, action.Kind == "accept" ? WordReviewDecision.Accept : WordReviewDecision.Reject);
        }

        private void ApplyDecision(int source, RevisionEntry target, WordReviewDecision decision)
        {
            var element = target.Element;
            var insertion = element.Name == W("ins");
            var accept = decision == WordReviewDecision.Accept;
            if (element.Parent != _blocks[source])
            {
                if (accept == insertion)
                    element.Remove();
                else
                    MergeParagraphMark(source);
            }
            else if (accept == insertion)
            {
                var runs = element.Elements().ToArray();
                foreach (var run in runs)
                {
                    if (!insertion)
                    {
                        run.Attribute(W("rsidDel"))?.Remove();
                        RenameRevisionText(run, "delText", "t");
                    }
                    run.Remove();
                }
                element.ReplaceWith(runs);
            }
            else
            {
                element.Remove();
            }
        }

        private bool CanMergeParagraphMark(int source)
        {
            if (source + 1 == _blocks.Length)
                return false;
            var block = _blocks[source];
            var next = _blocks[source + 1];
            return next.Name == W("p") && CanJoin(block) && CanJoin(next) &&
                (ReadParagraph(source + 1, next) ?? ReviewParagraph(source + 1, next)) is not null;

            bool CanJoin(XElement paragraph) => paragraph.Elements().All(child =>
                child.Name == W("r") && !child.Elements(W("commentReference")).Any() ||
                IsTextRevision(child) || child.Name == W("pPr") &&
                !child.Elements().Any(property => property.Name == W("sectPr") || property.Name == W("pPrChange")));
        }

        private void MergeParagraphMark(int source)
        {
            // Removing this paragraph mark leaves the following mark and its paragraph properties.
            var paragraph = _blocks[source];
            var content = paragraph.Elements().Where(child => child.Name != W("pPr")).ToArray();
            foreach (var child in content)
                child.Remove();
            var next = _blocks[source + 1];
            if (next.Element(W("pPr")) is { } properties)
                properties.AddAfterSelf(content);
            else
                next.AddFirst(content);
            paragraph.Remove();
        }

        private void RenameRevisionText(XElement run, string before, string after)
        {
            foreach (var text in run.Elements(W(before)))
                text.Name = W(after);
        }

        private Func<string, object?, XElement> CreateRevisionWriter(string author)
        {
            var ids = new HashSet<int>();
            foreach (var element in _document.Descendants())
                if (int.TryParse((string?)element.Attribute(W("id")), NumberStyles.AllowLeadingSign,
                        CultureInfo.InvariantCulture, out var id))
                    ids.Add(id);
            var next = 0;
            var date = DateTime.UtcNow.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
            return (kind, content) =>
            {
                while (ids.Contains(next))
                    next++;
                return new XElement(W(kind), new XAttribute(W("id"), next++), new XAttribute(W("author"), author),
                    new XAttribute(W("date"), date), content);
            };
        }

        private void RewriteRevisionText(XElement container, WordRunProjection[] runs, string newText,
            Func<XElement[], XElement>? wrapDeletion, Func<XElement, XElement> wrapInsertion)
        {
            newText = NormalizeLineBreaks(newText);
            var oldText = string.Concat(runs.Select(run => run.Text));
            if (oldText == newText)
                return;

            var start = 0;
            while (start < oldText.Length && start < newText.Length && oldText[start] == newText[start])
                start++;
            if (SplitsSurrogate(oldText, start) || SplitsSurrogate(newText, start))
                start--;
            var oldEnd = oldText.Length;
            var newEnd = newText.Length;
            while (oldEnd > start && newEnd > start && oldText[oldEnd - 1] == newText[newEnd - 1])
            {
                oldEnd--;
                newEnd--;
            }
            if (SplitsSurrogate(oldText, oldEnd) || SplitsSurrogate(newText, newEnd))
            {
                oldEnd++;
                newEnd++;
            }

            var elements = container.Elements(W("r")).ToArray();
            var slices = new List<(XElement Run, int Start, int End, int Length)>();
            var offset = 0;
            XElement? previous = null;
            XElement? following = null;
            for (var index = 0; index < elements.Length; index++)
            {
                var element = elements[index];
                var length = runs[index].Text.Length;
                var end = offset + length;
                if (length != 0 && offset < oldEnd && end > start)
                    slices.Add((element, Math.Max(0, start - offset), Math.Min(length, oldEnd - offset), length));
                if (end <= start)
                    previous = element;
                if (offset >= start)
                    following ??= element;
                offset = end;
            }

            if (slices.Count == 0)
            {
                var inserted = wrapInsertion(NewRevisionRun(previous ?? following, newText[start..newEnd]));
                if (previous is not null)
                    previous.AddAfterSelf(inserted);
                else if (following is not null)
                    following.AddBeforeSelf(inserted);
                else
                    container.Add(inserted);
                return;
            }

            var first = slices[0];
            var last = slices[^1];
            if (first.Run != last.Run && !first.Run.ElementsAfterSelf().TakeWhile(element => element != last.Run)
                    .SequenceEqual(slices.Skip(1).SkipLast(1).Select(slice => slice.Run)) ||
                slices.Any(slice => slice.Run.Elements(W("t")).Any(text => text.Value.Contains('\r'))))
                throw new InvalidDataException("Keep the existing Word markers outside the suggested text range.");

            if (first.Start > 0)
                first.Run.AddBeforeSelf(SliceRevisionRun(first.Run, 0, first.Start, keepTrailing: false));
            if (wrapDeletion is not null && oldEnd > start)
            {
                var deleted = slices.Select(slice => SliceRevisionRun(slice.Run, slice.Start, slice.End,
                    keepTrailing: slice.End == slice.Length)).ToArray();
                foreach (var run in deleted)
                    RenameRevisionText(run, "t", "delText");
                first.Run.AddBeforeSelf(wrapDeletion(deleted));
            }
            if (newEnd > start)
                first.Run.AddBeforeSelf(wrapInsertion(NewRevisionRun(first.Run, newText[start..newEnd])));
            if (last.End < last.Length)
                first.Run.AddBeforeSelf(SliceRevisionRun(last.Run, last.End, last.Length, keepTrailing: true));
            foreach (var slice in slices)
                slice.Run.Remove();
        }

        private static bool SplitsSurrogate(string text, int offset) =>
            offset > 0 && offset < text.Length && char.IsLowSurrogate(text[offset]);

        private XElement NewRevisionRun(XElement? source, string text) => new(W("r"),
            source?.Element(W("rPr")) is { } properties ? new XElement(properties) : null, TextElements(text));

        private XElement SliceRevisionRun(XElement source, int start, int end, bool keepTrailing)
        {
            var slice = new XElement(source.Name, source.Attributes());
            var offset = 0;
            foreach (var child in source.Elements())
            {
                if (child.Name == W("rPr") ||
                    IsRenderedPageBreak(child) && offset >= start && (offset < end || keepTrailing && offset == end))
                {
                    slice.Add(new XElement(child));
                    continue;
                }
                if (IsRenderedPageBreak(child))
                    continue;
                var length = child.Name == W("t") ? child.Value.Length : 1;
                var from = Math.Max(0, start - offset);
                var to = Math.Min(length, end - offset);
                if (from < to)
                    slice.Add(from == 0 && to == length ? new XElement(child) : TextElement(child.Value[from..to]));
                offset += length;
            }
            return slice;
        }
    }
}
