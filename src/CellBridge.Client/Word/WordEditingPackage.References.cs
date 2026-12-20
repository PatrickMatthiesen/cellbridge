using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Word;

internal sealed record WordFootnoteLayout(int Offset, int Number, string Text);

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
            if (children is [var hyperlink] && hyperlink.Name == W("hyperlink") &&
                _bookmarkLinks.Count < 256 && (string?)hyperlink.Attribute(W("anchor")) is { } anchor &&
                _bookmarks.GetValueOrDefault(anchor) is not null && !HasOtherNodes(hyperlink) &&
                hyperlink.Attributes().All(a => a.IsNamespaceDeclaration || a.Name == W("anchor") || a.Name == W("history")) &&
                hyperlink.Elements().All(run => IsReferenceRun(run)))
            {
                _bookmarkLinks.Add(source, anchor);
            }
            else if (children.Length >= 2 && children[0].Name == W("bookmarkStart") &&
                children[^1].Name == W("bookmarkEnd") &&
                !children[0].Nodes().Any() && !children[^1].Nodes().Any() &&
                children[0].Attributes().All(a => a.Name == W("id") || a.Name == W("name")) &&
                children[^1].Attributes().All(a => a.Name == W("id")) &&
                (string?)children[0].Attribute(W("name")) is { } name && _bookmarks.GetValueOrDefault(name) == children[0] &&
                (string?)children[0].Attribute(W("id")) is { Length: > 0 } id &&
                (string?)children[^1].Attribute(W("id")) == id &&
                children[1..^1].All(run => IsReferenceRun(run)))
            {
                _bookmarkDestinations.Add(children[0], source);
            }
            else if (_remainingFootnoteReferences > 0 && _footnoteText.Count > 0 &&
                children.All(run => IsReferenceRun(run, "footnoteReference")))
            {
                return layout with { Footnotes = ReadFootnoteReferences(children, display.Length) };
            }
            return layout;
        }

        private void ResolveBookmarkLinks(WordBlockLayout[] layouts)
        {
            foreach (var (source, name) in _bookmarkLinks)
            {
                if (_bookmarks[name] is not { } start || !_bookmarkDestinations.TryGetValue(start, out var destination))
                    continue;
                layouts[source] = layouts[source] with { BookmarkLink = destination };
                layouts[destination] = layouts[destination] with { Bookmark = destination };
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
