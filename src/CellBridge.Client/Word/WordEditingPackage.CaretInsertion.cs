using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private const string CaretInsertionError = "Choose a valid caret position in an editable Word text paragraph.";

        private (int Index, XElement? Continuation) LocateCaretInsertion(int source, int offset)
        {
            if ((uint)source >= (uint)_blocks.Length || offset < 0 ||
                !BlockRanges[source].Isolated || _blocks[source].Name != W("p") ||
                source > 0 && HasRevisedParagraphMark(_blocks[source - 1]) ||
                ReadParagraph(source, _blocks[source]) is not { ReadOnly: false } projection)
                throw new InvalidDataException(CaretInsertionError);

            var text = string.Concat(projection.Runs.Select(run => run.Text));
            if (offset > text.Length || SplitsSurrogate(text, offset) || !IsXmlText(text))
                throw new InvalidDataException(CaretInsertionError);
            if (offset == text.Length)
                return (source + 1, null);
            if (offset == 0)
                return (source, null);

            if (_blocks.Length > MaxParagraphs - 2)
                throw new InvalidDataException("The edit exceeds the browser's paragraph limit.");
            return (source + 1, SplitCaretParagraph(_blocks[source], projection.Runs, offset));
        }

        private XElement SplitCaretParagraph(XElement paragraph, WordRunProjection[] runs, int offset)
        {
            var properties = paragraph.Element(W("pPr"));
            if (properties is not null && (properties != paragraph.Elements().First() || HasOtherNodes(properties)))
                throw new InvalidDataException(CaretInsertionError);

            var elements = ParagraphInlineElements(paragraph).Where(element => element.Name == W("r")).ToArray();
            var runIndex = 0;
            while (offset > 0 && offset >= runs[runIndex].Text.Length)
                offset -= runs[runIndex++].Text.Length;
            var boundary = elements[runIndex];
            var container = boundary.Parent!;
            var topLevel = container == paragraph ? boundary : container;
            if (SplitsParagraphMarkers(topLevel))
                throw new InvalidDataException("Choose a caret position outside Word bookmarks and proofing marks.");

            if (offset != 0)
            {
                if (boundary.Elements(W("t")).Any(text => text.Value.Contains('\r')))
                    throw new InvalidDataException("Open this paragraph in Word to change its line breaks.");
                var (left, right) = SplitTextRun(boundary, offset);
                boundary.ReplaceWith(left, right);
                boundary = right;
            }

            if (container != paragraph)
            {
                if (!boundary.ElementsBeforeSelf().Any())
                    boundary = container;
                else
                {
                    var link = new XElement(container.Name, container.Attributes());
                    MoveFollowingNodes(boundary, link);
                    container.AddAfterSelf(link);
                    boundary = link;
                }
            }

            // The original retains paragraph identities used by Word and its comments part.
            var continuation = new XElement(paragraph.Name, paragraph.Attributes().Where(attribute =>
                    attribute.IsNamespaceDeclaration || attribute.Name.Namespace == _word ||
                    attribute.Name.Namespace == MarkupCompatibility ||
                    attribute.Name.Namespace == XNamespace.Xml && attribute.Name.LocalName is "lang" or "space"),
                properties);
            MoveFollowingNodes(boundary, continuation);
            return continuation;
        }

        private bool SplitsParagraphMarkers(XElement boundary)
        {
            var bookmark = false;
            var spelling = 0;
            var grammar = 0;
            foreach (var marker in boundary.ElementsBeforeSelf())
            {
                if (marker.Name == W("bookmarkStart"))
                    bookmark = true;
                else if (marker.Name == W("bookmarkEnd"))
                    bookmark = false;
                else if (marker.Name == W("proofErr"))
                    switch ((string?)marker.Attribute(W("type")))
                    {
                        case "spellStart": spelling++; break;
                        case "spellEnd": spelling--; break;
                        case "gramStart": grammar++; break;
                        case "gramEnd": grammar--; break;
                    }
            }
            return bookmark || spelling != 0 || grammar != 0;
        }

        private static void MoveFollowingNodes(XNode start, XElement destination)
        {
            for (XNode? node = start; node is not null;)
            {
                var next = node.NextNode;
                node.Remove();
                destination.Add(node);
                node = next;
            }
        }

        private void PlaceInsertedBlock(int index, XElement block, XElement? continuation)
        {
            var next = index < _blocks.Length ? _blocks[index] : _section;
            if (next is null)
                _body.Add(block, continuation);
            else
                next.AddBeforeSelf(block, continuation);
        }
    }
}
