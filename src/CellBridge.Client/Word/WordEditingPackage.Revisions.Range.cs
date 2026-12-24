using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private void ApplyRangeSuggestion(WordReviewAction action, string author)
        {
            var source = action.Source;
            if (action.Start is not int start || action.EndSource is not int endSource || action.End is not int end ||
                endSource < source || endSource >= _blocks.Length || end < 0 ||
                action.Id is not null || action.Length is not null || action.Text is not null ||
                action.ReplacementParagraphs is not { Length: > 0 } replacement)
                throw new InvalidDataException("Choose a start, an end and replacement text for the suggestion.");
            if (replacement.Length - 1 > MaxParagraphs - _blocks.Length ||
                replacement.Sum(text => (long)(text?.Length ?? 0)) > MaxText ||
                replacement.Any(text => text is null || !IsXmlText(text)))
                throw new InvalidDataException("The suggestion exceeds the browser's limits or contains unsupported text.");

            var paragraphs = new WordParagraphProjection[endSource - source + 1];
            for (var index = source; index <= endSource; index++)
            {
                var paragraph = _blocks[index];
                if (!BlockRanges[index].Isolated || paragraph.Name != W("p") ||
                    ReadParagraph(index, paragraph) is not { } projection ||
                    paragraph.Elements().Any(child => child.Name != W("pPr") && child.Name != W("r")))
                    throw new InvalidDataException("Select consecutive editable paragraphs without hyperlinks or Word markers.");
                paragraphs[index - source] = projection;
            }

            var firstText = string.Concat(paragraphs[0].Runs.Select(run => run.Text));
            var lastText = source == endSource ? firstText : string.Concat(paragraphs[^1].Runs.Select(run => run.Text));
            if (start > firstText.Length || end > lastText.Length || source == endSource && end < start ||
                SplitsSurrogate(firstText, start) || SplitsSurrogate(lastText, end))
                throw new InvalidDataException("Choose a valid text range in the selected paragraphs.");

            var revision = CreateRevisionWriter(author);
            for (var index = source; index <= endSource; index++)
            {
                var paragraph = _blocks[index];
                var runs = paragraphs[index - source].Runs;
                var from = index == source ? start : 0;
                var to = index == endSource ? end : runs.Sum(run => run.Text.Length);
                var (before, deleted, after) = SplitSuggestionRuns(paragraph, runs, from, to);
                XElement? insertion = null;
                if (index == source)
                {
                    var format = deleted.FirstOrDefault() ?? before.LastOrDefault() ?? after.FirstOrDefault();
                    // The original paragraph retains its attributes and mark. Rejecting inserted marks
                    // rejoins the new paragraphs into this one and restores the original formatting.
                    for (var line = 0; line < replacement.Length - 1; line++)
                    {
                        var inserted = new XElement(W("p"), paragraph.Attributes().Where(a => a.IsNamespaceDeclaration),
                            paragraph.Element(W("pPr")) is { } properties ? new XElement(properties) : null,
                            before, InsertedText(replacement[line], format));
                        before.Clear();
                        AddRevisionMark(inserted, revision("ins", null));
                        paragraph.AddBeforeSelf(inserted);
                    }
                    insertion = InsertedText(replacement[^1], format);
                }
                paragraph.Add(before, insertion);
                if (deleted.Count != 0)
                {
                    foreach (var run in deleted)
                        RenameRevisionText(run, "t", "delText");
                    paragraph.Add(revision("del", deleted));
                }
                paragraph.Add(after);
                if (index != endSource)
                    AddRevisionMark(paragraph, revision("del", null));
            }

            XElement? InsertedText(string text, XElement? format) => text.Length == 0 ? null
                : revision("ins", NewRevisionRun(format, NormalizeLineBreaks(text)));
        }

        private (List<XElement> Before, List<XElement> Deleted, List<XElement> After) SplitSuggestionRuns(
            XElement paragraph, WordRunProjection[] runs, int start, int end)
        {
            var before = new List<XElement>();
            var deleted = new List<XElement>();
            var after = new List<XElement>();
            var offset = 0;
            var elements = paragraph.Elements(W("r")).ToArray();
            for (var index = 0; index < elements.Length; index++)
            {
                var run = elements[index];
                var length = runs[index].Text.Length;
                run.Remove();
                if (offset + length <= start)
                    before.Add(run);
                else if (offset >= end)
                    after.Add(run);
                else if (offset >= start && offset + length <= end)
                    deleted.Add(run);
                else
                {
                    if (run.Elements(W("t")).Any(text => text.Value.Contains('\r')))
                        throw new InvalidDataException("Open this paragraph in Word to change its line breaks.");
                    var from = Math.Max(0, start - offset);
                    var to = Math.Min(length, end - offset);
                    if (from != 0)
                        before.Add(SliceRevisionRun(run, 0, from, keepTrailing: false));
                    if (from != to)
                        deleted.Add(SliceRevisionRun(run, from, to, keepTrailing: to == length));
                    if (to != length)
                        after.Add(SliceRevisionRun(run, to, length, keepTrailing: true));
                }
                offset += length;
            }
            return (before, deleted, after);
        }

        private void AddRevisionMark(XElement paragraph, XElement revision)
        {
            var properties = paragraph.Element(W("pPr")) ?? AddParagraphProperties(paragraph);
            var runProperties = properties.Element(W("rPr"));
            if (runProperties is null)
            {
                runProperties = new XElement(W("rPr"));
                properties.Add(runProperties);
            }
            runProperties.AddFirst(revision);
        }
    }
}
