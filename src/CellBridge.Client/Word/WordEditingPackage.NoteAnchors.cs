using System.Text.Json.Serialization;
using System.Xml.Linq;

namespace CellBridge.Client.Word;

[JsonNumberHandling(JsonNumberHandling.Strict)]
[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
internal sealed record WordNoteAnchorProjection([property: JsonRequired] string Kind, [property: JsonRequired] int Id,
    [property: JsonRequired] int Offset);

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private const string NoteAnchorError = "Keep Word note markers in order within their original editable section.";

        private WordParagraphProjection? ReadParagraphWithNoteAnchors(int source, XElement block)
        {
            if (_locked || _trackChanges || _noteReferenceCount is 0 or > MaxNoteReferences ||
                !block.Elements(W("r")).Elements().Any(IsNoteReference) || !HasNoteAnchorParagraphShape(source, block))
                return null;

            var runs = block.Elements(W("r")).ToArray();
            foreach (var run in runs)
                if (run.Elements().Any(IsNoteReference) &&
                    (StandaloneNoteMarker(run) is null || ReadRun(run, 0, allowNoteReferences: true) is null))
                    return null;

            var anchors = new List<WordNoteAnchorProjection>();
            foreach (var anchor in EnumerateNoteAnchors(runs))
            {
                if (anchors.Count == MaxParagraphNoteReferences || anchor.Story.ReferenceCounts.GetValueOrDefault(anchor.Id) != 1 ||
                    anchor.Story.Entries.GetValueOrDefault(anchor.Id) is not { } note ||
                    ReadNoteText(anchor.Story, note) is null || EditableNoteText(anchor.Story, note) is null)
                    return null;
                anchors.Add(new(anchor.Story.Kind, anchor.Id, anchor.Offset));
            }
            return anchors.Count > 0 && ReadParagraph(source, block, excludeNoteReferenceRuns: true) is { } paragraph
                ? paragraph with { NoteAnchors = anchors.ToArray() } : null;
        }

        private bool HasNoteAnchorParagraphShape(int source, XElement block) =>
            !block.Elements(W("proofErr")).Any() && HasNoteParagraphShape(source, block) &&
            !BlockRanges[source].ContinuesPermission && (source == 0 || !BlockRanges[source - 1].ContinuesPermission);

        private XElement? StandaloneNoteMarker(XElement run)
        {
            var marker = run.Element(W("footnoteReference")) ?? run.Element(W("endnoteReference"));
            return marker is not null && run.Elements().All(child => child == marker || child.Name == W("rPr")) ? marker : null;
        }

        private Dictionary<(string Kind, int Id), XElement> ValidateNoteAnchors(WordParagraphProjection[] paragraphs,
            WordParagraphProjection[] original, int[] regions)
        {
            var expected = new List<(int Region, NoteAnchor Anchor)>();
            for (var index = 0; index < original.Length; index++)
                if (original[index].NoteAnchors is not null)
                    foreach (var anchor in EnumerateNoteAnchors(_blocks[index].Elements(W("r"))))
                        expected.Add((regions[index], anchor));

            var region = 0;
            var position = 0;
            int? previousSource = null;
            foreach (var paragraph in paragraphs)
            {
                if (paragraph.NoteAnchors is { Length: > 0 } anchors)
                {
                    if (paragraph.ReadOnly || anchors.Length > MaxParagraphNoteReferences ||
                        paragraph.Runs.Any(run => run.Link is not null) ||
                        (paragraph.Source ?? paragraph.SplitFrom) is int source && !HasNoteAnchorParagraphShape(source, _blocks[source]) ||
                        previousSource is int previous && HasRevisedParagraphMark(_blocks[previous]))
                        throw new InvalidDataException(NoteAnchorError);

                    var text = string.Concat(paragraph.Runs.Select(run => NormalizeLineBreaks(run.Text)));
                    var offset = 0;
                    foreach (var anchor in anchors)
                    {
                        if (anchor is null || position == expected.Count || anchor.Offset < offset || anchor.Offset > text.Length ||
                            SplitsSurrogate(text, anchor.Offset))
                            throw new InvalidDataException(NoteAnchorError);
                        var (expectedRegion, native) = expected[position++];
                        if (region != expectedRegion || anchor.Kind != native.Story.Kind || anchor.Id != native.Id)
                            throw new InvalidDataException(NoteAnchorError);
                        offset = anchor.Offset;
                    }
                }
                if (paragraph.ReadOnly)
                    region++;
                previousSource = paragraph.Source;
            }
            if (position != expected.Count)
                throw new InvalidDataException(NoteAnchorError);

            // Copy each marker run on insertion so it can move ahead of its original paragraph.
            return expected.ToDictionary(item => (item.Anchor.Story.Kind, item.Anchor.Id), item => item.Anchor.Marker.Parent!);
        }

        private bool EditRunsWithNoteAnchors(XElement paragraph, WordRunProjection[] before, WordRunProjection[] after,
            WordNoteAnchorProjection[]? previous, WordNoteAnchorProjection[]? anchors,
            Dictionary<(string Kind, int Id), XElement> noteRuns)
        {
            var ignoreSource = after.All(run => run.SourceRun is null);
            if ((previous ?? []).SequenceEqual(anchors ?? []) &&
                MergeRuns(before, ignoreSource).SequenceEqual(MergeRuns(after, ignoreSource)))
                return false;

            if (previous is not null)
                foreach (var anchor in previous)
                    noteRuns[(anchor.Kind, anchor.Id)].Remove();

            EditRuns(paragraph, before, after);
            foreach (var anchor in anchors ?? [])
            {
                var runs = paragraph.Elements(W("r")).Where(run => StandaloneNoteMarker(run) is null).ToArray();
                var projection = Array.ConvertAll(runs, run => ReadRun(run, 0) ?? throw new InvalidDataException(NoteAnchorError));
                PlaceNoteReference(paragraph, runs, projection, anchor.Offset, new XElement(noteRuns[(anchor.Kind, anchor.Id)]));
            }
            return true;
        }
    }
}
