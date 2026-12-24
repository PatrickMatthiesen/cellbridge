using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Word;

internal sealed record WordFootnoteLayout(int Offset, int Number, string Text);
internal sealed record WordReferenceLayout(string Kind, string Text, int? Target = null, int? Page = null,
    string? Prefix = null, int? Number = null);

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private readonly Dictionary<int, string?> _footnoteText = new();
        private readonly Dictionary<int, int> _footnoteNumbers = new();
        private readonly Dictionary<string, XElement?> _bookmarks = new(StringComparer.Ordinal);
        private readonly Dictionary<XElement, int> _bookmarkDestinations = new();
        private readonly Dictionary<int, string> _bookmarkLinks = new();
        private int _remainingFootnoteReferences = 64;

        private void IndexReferences(MainDocumentPart main)
        {
            var starts = _body.Descendants(W("bookmarkStart")).Take(513).ToArray();
            if (starts.Length <= 512)
            {
                foreach (var start in starts)
                {
                    if ((string?)start.Attribute(W("name")) is { Length: > 0 and <= 128 } name &&
                        !_bookmarks.TryAdd(name, start))
                        _bookmarks[name] = null;
                }
            }

            if (main.FootnotesPart is not { } part || !_body.Descendants(W("footnoteReference")).Any())
                return;
            var path = PartPath(part);
            if (!_zip.Contains(path) || _zip.PartLength(path) is <= 0 or > 512 * 1024)
                return;

            try
            {
                var budget = new PackageMemoryBudget(8 * 1024 * 1024);
                var root = _zip.ReadXml(path, budget, 32).Root;
                if (root?.Name != W("footnotes"))
                    return;
                var notes = root.Elements(W("footnote")).Take(257).ToArray();
                if (notes.Length > 256)
                    return;
                foreach (var note in notes)
                {
                    if (!TryReadFootnoteId(note, out var id))
                        continue;
                    if (!_footnoteText.TryAdd(id, ReadFootnoteText(note)))
                        _footnoteText[id] = null;
                }
            }
            catch (Exception error) when (error is InvalidDataException or IOException or XmlException)
            {
                // Ignore an invalid optional part.
            }
        }

        private string? ReadFootnoteText(XElement note)
        {
            if ((string?)note.Attribute(W("type")) is not (null or "normal") || HasOtherNodes(note))
                return null;
            var paragraphs = note.Elements().Take(9).ToArray();
            if (paragraphs.Length > 8 || paragraphs.Any(p => p.Name != W("p") ||
                !HasReferenceParagraphShape(p, out var runs) || runs.Any(run => !IsReferenceRun(run, "footnoteRef"))))
                return null;
            var text = string.Join('\n', paragraphs.Select(ReadDisplayText).Where(line => line is not null)).Trim();
            return text.Length is > 0 and <= 1024 ? text : null;
        }

        private WordBlockLayout ReadReferences(XElement block, int source, string display, WordBlockLayout layout)
        {
            if ((_bookmarks.Count == 0 && _footnoteText.Count == 0) || !HasReferenceParagraphShape(block, out var children))
                return layout;
            if (children is [var hyperlink, ..] && hyperlink.Name == W("hyperlink") &&
                _bookmarkLinks.Count < 256 && (string?)hyperlink.Attribute(W("anchor")) is { } anchor &&
                _bookmarks.GetValueOrDefault(anchor) is not null && !HasOtherNodes(hyperlink) &&
                hyperlink.Attributes().All(a => a.IsNamespaceDeclaration || a.Name == W("anchor") || a.Name == W("history")) &&
                (children.Length == 1 ? hyperlink.Elements().All(run => IsReferenceRun(run)) :
                    HasPlainParagraphProperties(block, block.Element(W("pPr"))) && ReadContentsRow(children, anchor) is not null))
            {
                _bookmarkLinks.Add(source, anchor);
            }
            else if (ReadFullParagraphBookmark(children) is { } bookmark && _bookmarks.GetValueOrDefault(bookmark.Name) == bookmark.Start &&
                children[1..^1].All(run => IsReferenceRun(run)))
            {
                _bookmarkDestinations.Add(bookmark.Start, source);
            }
            else if (_remainingFootnoteReferences > 0 && _footnoteText.Count > 0 &&
                children.All(run => IsReferenceRun(run, "footnoteReference")))
            {
                return layout with { Footnotes = ReadFootnoteReferences(children, display.Length) };
            }
            return layout;
        }

        private ContentsRow? ReadContentsRow(XElement[] children, string anchor)
        {
            if (children is not [var hyperlink, var tab, var begin, var code, var separate, var result, var end] ||
                hyperlink.Name != W("hyperlink") || !IsReferenceName(anchor) || HasOtherNodes(hyperlink) ||
                hyperlink.Attributes().Any(a => !a.IsNamespaceDeclaration && a.Name != W("anchor") && a.Name != W("history")) ||
                ReadCachedBookmarkRun(tab) is not { } marker || marker.Name != W("tab") ||
                marker.HasAttributes || marker.Nodes().Any() ||
                ReadCachedReferenceField([begin, code, separate, result, end]) is not { } field)
                return null;

            var tokens = field.Tokens;
            if (tokens is not { Length: 2 or 3 } ||
                !tokens[0].Equals("PAGEREF", StringComparison.OrdinalIgnoreCase) || tokens[1] != anchor ||
                tokens.Length == 3 && tokens[2] != @"\h")
                return null;

            var runs = hyperlink.Elements().Take(17).ToArray();
            return runs.Length is > 0 and <= 16 && ReadReferenceText(runs, allowEmptyLabelSlot: true) is { } label &&
                (IsReferenceText(label.Text) || label.EmptyLabelSlot is not null) ? new(hyperlink, anchor, label, field) : null;
        }

        private CachedReferenceField? ReadCachedReferenceField(XElement[] runs)
        {
            if (runs is not [var begin, var code, var separate, var result, var end] ||
                !IsMarker(begin, "begin") || !IsMarker(separate, "separate") || !IsMarker(end, "end") ||
                ReadCachedBookmarkRun(code) is not { } instruction ||
                ReadCachedBookmarkRun(result) is not { } cached ||
                ReadFieldText([instruction], W("instrText"), 160) is not { } fieldText ||
                ReadFieldText([cached], W("t"), 10) is not { Length: > 0 } number || number[0] == '0' ||
                !int.TryParse(number, NumberStyles.None, CultureInfo.InvariantCulture, out var value) || value <= 0)
                return null;
            return new(instruction, cached, value, fieldText.Split([' ', '\t', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries));

            bool IsMarker(XElement run, string type) =>
                ReadCachedBookmarkRun(run) is { } field && field.Name == W("fldChar") && IsPlainFieldMarker(field, type);
        }

        private XElement? ReadCachedBookmarkRun(XElement run, XElement? emptyLabelSlot = null)
        {
            if (run.Name != W("r") || HasOtherNodes(run) ||
                run.Attributes().Any(a => !a.IsNamespaceDeclaration &&
                    (a.Name.Namespace != _word || a.Name.LocalName is not ("rsidR" or "rsidRPr"))) ||
                !PropertiesAllowDisplay(run, "rPr", "rStyle", null, "character", allowImplicitCharacterBase: true))
                return null;

            return run.Elements().Where(element => element != emptyLabelSlot).Take(3).ToArray() switch
            {
                [var content] when content.Name != W("rPr") => content,
                [var properties, var content] when properties.Name == W("rPr") && !HasOtherNodes(properties) &&
                    properties.Attributes().All(a => a.IsNamespaceDeclaration) &&
                    properties.Elements().All(IsSupportedRunProperty) &&
                    properties.Elements().GroupBy(property => property.Name).All(group => group.Count() == 1) => content,
                _ => null
            };
        }

        private void ResolveBookmarkLinks(WordBlockLayout[] layouts, WordParagraphProjection[] paragraphs)
        {
            var references = ReadEditableReferences(paragraphs);
            foreach (var (source, bookmark) in references.Bookmarks)
            {
                _bookmarkDestinations[bookmark.Start] = source;
                layouts[source] = layouts[source] with { Bookmark = source };
            }
            foreach (var (source, name) in _bookmarkLinks)
            {
                if (_bookmarks[name] is not { } start || !_bookmarkDestinations.TryGetValue(start, out var destination))
                    continue;
                layouts[source] = layouts[source] with { BookmarkLink = destination };
                layouts[destination] = layouts[destination] with { Bookmark = destination };
            }
            foreach (var (source, reference) in references.Layouts)
            {
                layouts[source] = layouts[source] with { Reference = reference };
                if (reference.Target is { } destination)
                {
                    layouts[source] = layouts[source] with { BookmarkLink = destination };
                    layouts[destination] = layouts[destination] with { Bookmark = destination };
                }
            }
        }

        private WordFootnoteLayout[]? ReadFootnoteReferences(XElement[] runs, int displayLength)
        {
            var references = new List<(int Offset, int Id, string Text)>();
            var offset = 0;
            foreach (var run in runs)
            {
                if (!PropertiesAllowDisplay(run, "rPr", "rStyle", null, "character"))
                    continue;
                foreach (var child in run.Elements().Where(e => e.Name != W("rPr")))
                {
                    if (child.Name == W("footnoteReference"))
                    {
                        if (references.Count < Math.Min(8, _remainingFootnoteReferences) &&
                            child.Attributes().All(a => a.Name == W("id")) && TryReadFootnoteId(child, out var id) &&
                            _footnoteText.GetValueOrDefault(id) is { } text)
                            references.Add((offset, id, text));
                    }
                    else
                        offset += child.Name == W("t") ? child.Value.Length : 1;
                }
            }
            if (references.Count == 0 || offset != displayLength)
                return null;
            _remainingFootnoteReferences -= references.Count;
            return references.Select(reference =>
            {
                _footnoteNumbers.TryAdd(reference.Id, _footnoteNumbers.Count + 1);
                return new WordFootnoteLayout(reference.Offset, _footnoteNumbers[reference.Id], reference.Text);
            }).ToArray();
        }

        private bool TryReadFootnoteId(XElement element, out int id) =>
            int.TryParse((string?)element.Attribute(W("id")), NumberStyles.None, CultureInfo.InvariantCulture, out id) && id > 0;

        private bool HasReferenceParagraphShape(XElement paragraph, out XElement[] children)
        {
            children = paragraph.Elements().Where(e => e.Name != W("pPr")).ToArray();
            var properties = paragraph.Element(W("pPr"));
            return !HasOtherNodes(paragraph) && !paragraph.Elements(W("pPr")).Skip(1).Any() &&
                (properties is null || !HasOtherNodes(properties) &&
                    properties.Elements().All(e => e.Name.Namespace == _word && ParagraphProperties.Contains(e.Name.LocalName)));
        }

        private bool IsReferenceRun(XElement run, string? marker = null) =>
            run.Name == W("r") && !HasOtherNodes(run) && !run.Elements(W("rPr")).Skip(1).Any() &&
            run.Elements().All(e => e.Name.Namespace == _word && (e.Name.LocalName switch
            {
                "rPr" => e.Elements().All(p => p.Name.Namespace == _word && !p.HasElements),
                "t" => e.Nodes().All(node => node is XText),
                "tab" or "cr" or "br" => !e.Nodes().Any(),
                _ => e.Name.LocalName == marker && !e.Nodes().Any()
            }));
    }
}
