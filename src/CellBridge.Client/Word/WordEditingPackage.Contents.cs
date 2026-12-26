using System.Globalization;
using System.Text.Json.Serialization;
using System.Xml.Linq;

namespace CellBridge.Client.Word;

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
[JsonNumberHandling(JsonNumberHandling.Strict)]
internal sealed record WordReferenceEdit
{
    [Flags]
    internal enum Fields { Text = 1, Target = 2, Page = 4, Prefix = 8, Entries = 16, Offset = 32, NoteId = 64 }

    private Fields _provided;

    [JsonConstructor]
    public WordReferenceEdit()
    {
    }

    internal WordReferenceEdit(string Kind, int Source, string? Text = null, int? Target = null, int? Page = null,
        string? Prefix = null, WordContentsEntry[]? Entries = null, int? Offset = null, int? NoteId = null)
    {
        this.Kind = Kind;
        this.Source = Source;
        if (Text is not null) this.Text = Text;
        if (Target is not null) this.Target = Target;
        if (Page is not null) this.Page = Page;
        if (Prefix is not null) this.Prefix = Prefix;
        if (Entries is not null) this.Entries = Entries;
        if (Offset is not null) this.Offset = Offset;
        if (NoteId is not null) this.NoteId = NoteId;
    }

    [JsonRequired]
    public string Kind { get; init; } = null!;
    [JsonRequired]
    public int Source { get; init; }
    public string? Text { get; init { field = value; _provided |= Fields.Text; } }
    public int? Target { get; init { field = value; _provided |= Fields.Target; } }
    public int? Page { get; init { field = value; _provided |= Fields.Page; } }
    public string? Prefix { get; init { field = value; _provided |= Fields.Prefix; } }
    public WordContentsEntry[]? Entries { get; init { field = value; _provided |= Fields.Entries; } }
    public int? Offset { get; init { field = value; _provided |= Fields.Offset; } }
    public int? NoteId { get; init { field = value; _provided |= Fields.NoteId; } }

    internal bool HasOnly(Fields allowed) => (_provided & ~allowed) == 0;
}
[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
[JsonNumberHandling(JsonNumberHandling.Strict)]
internal sealed record WordContentsEntry([property: JsonRequired] int Target, [property: JsonRequired] string Text,
    int? Page = null, bool RefreshLevel = false);

internal static partial class WordEditingPackage
{
    internal static MemoryStream EditReference(Stream input, WordReferenceEdit edit)
    {
        var (output, validation, layout) = SaveReferenceEdit(input, edit);
        if (validation is not { } expected)
            return output;
        try
        {
            WithProjectionDocument(output, document => document.ValidateReferenceEdit(expected), layout, projectSavedPackage: true);
            output.Position = 0;
            return output;
        }
        catch
        {
            output.Dispose();
            throw;
        }
    }

    internal static (MemoryStream Package, Func<Action<string?>?, WordEditingView>? Read) PrepareReferenceEdit(
        Stream input, WordReferenceEdit edit)
    {
        var (output, validation, _) = SaveReferenceEdit(input, edit);
        if (validation is null)
            return (output, null);

        return (output, appendStructure => WithProjectionDocument(output, document =>
        {
            document.ValidateReferenceEdit(validation);
            return document.ReadView(appendStructure, reuse: null);
        }, LayoutMode.Display, projectSavedPackage: true));
    }

    private static (MemoryStream Package, ReferenceValidation? Validation, LayoutMode Layout) SaveReferenceEdit(
        Stream input, WordReferenceEdit edit)
    {
        ReferenceValidation? validation = null;
        var layout = NoteKindForEdit(edit?.Kind) is null ? LayoutMode.None : LayoutMode.NoteEdit;
        var output = WithProjectionDocument(input, document => document.EditReference(edit, out validation), layout);
        return (output, validation, layout);
    }

    private sealed record ReferenceValidation(int BlockCount, Dictionary<int, WordReferenceLayout> Layouts, NoteValidation? Note = null);

    private sealed partial class Document
    {
        private const int MaxContentsRows = 256;
        private const int MaxReferenceText = 2048;
        private const string ReferenceTargetError = "Choose a current Word contents row or caption that can be edited.";
        private const string ContentsTargetError = "Choose the first row of a supported Word contents list.";
        private const string ReferenceTextError = "Use single-line reference text with no more than 2,048 characters.";

        private sealed record ReferenceText(XElement[] Nodes, string Text, XElement? EmptyLabelSlot = null);
        private sealed record CachedReferenceField(XElement Instruction, XElement Result, int Number, string[] Tokens);
        private sealed record ContentsRow(XElement Link, string Anchor, ReferenceText Label, CachedReferenceField Field);
        private sealed record BookmarkRange(XElement Start, XElement End, string Name);
        private sealed record BookmarkInventory(Dictionary<int, int> Ids, Dictionary<string, int> Names);
        private sealed record ReferenceCaption(ReferenceText Prefix, ReferenceText Suffix, XElement Begin, XElement End, int Number);

        private sealed class ReferenceIndex
        {
            internal Dictionary<int, string?> Headings { get; } = new();
            internal Dictionary<int, BookmarkRange> Bookmarks { get; } = new();
            internal Dictionary<int, ContentsRow> Entries { get; } = new();
            internal Dictionary<int, ReferenceCaption> Captions { get; } = new();
            internal Dictionary<int, WordReferenceLayout> Layouts { get; } = new();
            internal HashSet<string> ReservedNames { get; } = new(StringComparer.OrdinalIgnoreCase);
            internal HashSet<int> ReservedIds { get; } = new();
        }

        private BookmarkInventory? _bookmarkInventory;

        private BookmarkInventory ReadBookmarkInventory()
        {
            var bookmarkIds = new Dictionary<int, int>();
            var bookmarkNames = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (var node in _body.Descendants())
            {
                if (node.Name != W("bookmarkStart") && node.Name != W("bookmarkEnd"))
                    continue;
                if (TryReadBookmarkId(node, out var id))
                    bookmarkIds[id] = bookmarkIds.GetValueOrDefault(id) + 1;
                if (node.Name == W("bookmarkStart") && (string?)node.Attribute(W("name")) is { } name)
                    bookmarkNames[name] = bookmarkNames.GetValueOrDefault(name) + 1;
            }
            return new(bookmarkIds, bookmarkNames);
        }

        private ReferenceIndex ReadEditableReferences(WordParagraphProjection[]? paragraphs = null)
        {
            var index = new ReferenceIndex();
            if (_locked || _trackChanges)
                return index;

            var bookmarks = _bookmarkInventory ??= ReadBookmarkInventory();
            index.ReservedIds.UnionWith(bookmarks.Ids.Keys);
            index.ReservedNames.UnionWith(bookmarks.Names.Keys);
            index.ReservedNames.UnionWith(_body.Descendants(W("hyperlink")).Select(link => (string?)link.Attribute(W("anchor")))
                .OfType<string>());

            var destinations = new Dictionary<string, int>(StringComparer.Ordinal);
            for (var source = 0; source < _blocks.Length; source++)
            {
                var block = _blocks[source];
                if (!IsReferenceParagraph(source, block, out var children))
                    continue;

                var bookmark = ReadFullParagraphBookmark(children);
                var outlineLevel = ReadOutlineLevel(block.Element(W("pPr")));
                if ((bookmark is not null || outlineLevel is not null) &&
                    (paragraphs is null ? ReadParagraph(source, block) : paragraphs[source]) is { ReadOnly: false } paragraph)
                {
                    var text = string.Concat(paragraph.Runs.Select(run => run.Text));
                    if (outlineLevel is not null && IsReferenceText(text.Trim()) &&
                        (bookmark is not null || !children.Any(child => child.Name == W("bookmarkStart") || child.Name == W("bookmarkEnd"))))
                        index.Headings.Add(source, bookmark?.Name);
                    if (bookmark is not null)
                    {
                        index.Bookmarks.Add(source, bookmark);
                        destinations.Add(bookmark.Name, source);
                        if (outlineLevel is not null)
                            index.Layouts.Add(source, new("heading", text));
                    }
                }
                else if (children is [var first, ..] && first.Name == W("hyperlink") &&
                    (string?)first.Attribute(W("anchor")) is { } anchor &&
                    ReadContentsRow(children, anchor) is { } row)
                {
                    index.Entries.Add(source, row);
                }
                else if (ReadReferenceCaption(children) is { } caption)
                {
                    index.Captions.Add(source, caption);
                    index.Layouts.Add(source, new("caption", caption.Suffix.Text, Prefix: caption.Prefix.Text, Number: caption.Number));
                }
            }

            foreach (var (source, row) in index.Entries)
                if (destinations.TryGetValue(row.Anchor, out var target))
                    index.Layouts.Add(source, new("entry", row.Label.Text, target, row.Field.Number));

            return index;
        }

        private bool IsReferenceParagraph(int source, XElement block, out XElement[] children)
        {
            children = [];
            if (block.Name != W("p") || !BlockRanges[source].Isolated ||
                source > 0 && HasRevisedParagraphMark(_blocks[source - 1]))
                return false;

            var properties = block.Element(W("pPr"));
            if (properties is not null && (properties != block.Elements().First() || HasOtherNodes(properties) ||
                properties.Descendants().Any(element => PreventsTableLayout(element) ||
                    element.Name == W("sectPr") ||
                    element.Name.Namespace == _word && IsPageSetupRestriction(element.Name.LocalName))))
                return false;
            return HasPlainParagraphProperties(block, properties) && HasReferenceParagraphShape(block, out children);
        }

        private BookmarkRange? ReadFullParagraphBookmark(XElement[] children)
        {
            if (children is not [var start, .., var end] || start.Name != W("bookmarkStart") || end.Name != W("bookmarkEnd") ||
                (string?)start.Attribute(W("name")) is not { } name || !IsReferenceName(name) ||
                name.Equals("_GoBack", StringComparison.OrdinalIgnoreCase) || !TryReadBookmarkId(start, out var id) ||
                start.Attribute(W("id"))?.Value != end.Attribute(W("id"))?.Value || start.Nodes().Any() || end.Nodes().Any() ||
                start.Attributes().Any(a => a.Name != W("id") && a.Name != W("name")) ||
                end.Attributes().Any(a => a.Name != W("id")))
                return null;
            var inventory = _bookmarkInventory ??= ReadBookmarkInventory();
            return inventory.Names.GetValueOrDefault(name) == 1 && inventory.Ids.GetValueOrDefault(id) == 2
                ? new(start, end, name) : null;
        }

        private ReferenceCaption? ReadReferenceCaption(XElement[] children)
        {
            var begin = Array.FindIndex(children, child => child.Element(W("fldChar")) is not null);
            if (begin < 0 || begin > children.Length - 5 ||
                ReadCachedReferenceField(children[begin..(begin + 5)]) is not { } field)
                return null;
            var tokens = field.Tokens;
            if (tokens.Length is not (2 or 4) || !tokens[0].Equals("SEQ", StringComparison.OrdinalIgnoreCase) ||
                !IsReferenceName(tokens[1]) || tokens.Length == 4 &&
                (tokens[2] != @"\*" || !tokens[3].Equals("ARABIC", StringComparison.OrdinalIgnoreCase)))
                return null;
            return ReadReferenceText(children[..begin]) is { } prefix &&
                ReadReferenceText(children[(begin + 5)..]) is { } suffix
                ? new(prefix, suffix, children[begin], children[begin + 4], field.Number)
                : null;
        }

        private ReferenceText? ReadReferenceText(XElement[] runs, bool allowEmptyLabelSlot = false)
        {
            if (runs.Length > 64)
                return null;

            var nodes = new List<XElement>();
            XElement? emptyLabelSlot = null;
            foreach (var run in runs)
            {
                XElement? marker = null;
                if (allowEmptyLabelSlot && run.Elements(W("t")).Take(3).ToArray() is [_, var slot] &&
                    slot == run.Elements().Last() && !slot.Nodes().Any() &&
                    slot.Attributes().Take(2).ToArray() is [var space] && space.Name == XNamespace.Xml + "space" && space.Value == "preserve")
                    marker = slot;
                if (ReadCachedBookmarkRun(run, marker) is not { } text || text.Name != W("t") ||
                    text.Nodes().Any(node => node is not XText) ||
                    text.Attributes().Any(a => !a.IsNamespaceDeclaration && a.Name != XNamespace.Xml + "space") ||
                    emptyLabelSlot is not null && (marker is not null || text.Value.Length != 0))
                    return null;
                emptyLabelSlot ??= marker;
                nodes.Add(text);
            }
            var value = string.Concat(nodes.Select(node => node.Value));
            return IsReferenceText(value, allowBlank: true) ? new(nodes.ToArray(), value, emptyLabelSlot) : null;
        }

        private bool TryReadBookmarkId(XElement element, out int id) =>
            int.TryParse((string?)element.Attribute(W("id")), NumberStyles.None, CultureInfo.InvariantCulture, out id);

        private static bool IsReferenceName(string name) =>
            name.Length is > 0 and <= 128 && (char.IsLetter(name[0]) || name[0] == '_') &&
            name.All(character => char.IsLetterOrDigit(character) || character == '_');

        private static bool IsReferenceText(string? text, bool allowBlank = false) =>
            text is { Length: <= MaxReferenceText } && (allowBlank || !string.IsNullOrWhiteSpace(text)) &&
            !text.Any(character => character < ' ' || character is '\u0085' or '\u2028' or '\u2029') && IsXmlText(text);

        internal MemoryStream EditReference(WordReferenceEdit? edit, out ReferenceValidation? validation)
        {
            validation = null;
            if (_locked)
                throw new InvalidDataException("Open this protected or signed document in Word to edit it.");
            if (_trackChanges)
                throw new InvalidDataException("Use suggestions when Word Track Changes is on.");
            if (edit is not null && NoteKindForEdit(edit.Kind) is { } noteKind)
            {
                var output = EditNote(edit, noteKind, out var note);
                if (note is not null)
                    validation = new(_blocks.Length, [], note);
                return output;
            }
            if (edit is null || edit.Page <= 0 ||
                edit.Text is not null && !IsReferenceText(edit.Text, allowBlank: true) ||
                edit.Prefix is not null && !IsReferenceText(edit.Prefix, allowBlank: true))
                throw new InvalidDataException(ReferenceTextError);

            var index = ReadEditableReferences();
            var expected = new Dictionary<int, WordReferenceLayout>();
            var blockCount = _blocks.Length;
            var changed = edit.Kind switch
            {
                "editEntry" when edit.HasOnly(WordReferenceEdit.Fields.Text | WordReferenceEdit.Fields.Target | WordReferenceEdit.Fields.Page) &&
                    edit.Target is { } target &&
                    IsReferenceText(edit.Text) => EditContentsRow(edit.Source, target, edit.Text!, edit.Page, index, expected),
                "editCaption" when edit.HasOnly(WordReferenceEdit.Fields.Text | WordReferenceEdit.Fields.Prefix) &&
                    edit.Text is not null => EditReferenceCaption(edit.Source, edit.Text, edit.Prefix, index, expected),
                "setContents" when edit.HasOnly(WordReferenceEdit.Fields.Entries) &&
                    edit.Entries is { } entries => SetContents(edit.Source, entries, index, expected, out blockCount),
                _ => throw new InvalidDataException(ReferenceTargetError)
            };
            if (!changed)
                return _zip.UnchangedForEditor();

            validation = new(blockCount, expected);
            return SaveDocumentForEditor();
        }

        internal bool ValidateReferenceEdit(ReferenceValidation validation)
        {
            Project();
            if (validation.Note is { } note)
                return _blocks.Length == validation.BlockCount && ValidateNoteEdit(note) ? true :
                    throw new InvalidDataException("The saved Word note could not be verified.");
            var actual = ReadEditableReferences().Layouts;
            if (_blocks.Length != validation.BlockCount ||
                validation.Layouts.Any(pair => actual.GetValueOrDefault(pair.Key) != pair.Value))
                throw new InvalidDataException("The saved Word references could not be verified.");
            return true;
        }

        private bool RefreshContentsLabels(ReferenceIndex index, Dictionary<string, (string Before, string After)> edits)
        {
            var changed = false;
            foreach (var row in index.Entries.Values)
            {
                if (!edits.TryGetValue(row.Anchor, out var edit) || !IsReferenceText(edit.After, allowBlank: true))
                    continue;

                var label = row.Label;
                if (edit.Before.Length == 0)
                {
                    if (IsReferenceText(label.Text + edit.After, allowBlank: true) &&
                        label.EmptyLabelSlot is { PreviousNode: XElement content } slot)
                    {
                        content.Value += edit.After;
                        if (char.IsWhiteSpace(content.Value[0]) || char.IsWhiteSpace(content.Value[^1]))
                            content.SetAttributeValue(XNamespace.Xml + "space", "preserve");
                        slot.Remove();
                        changed = true;
                    }
                    continue;
                }

                // Only synchronize a complete suffix. A manually rewritten label stays independent.
                if (!label.Text.EndsWith(edit.Before, StringComparison.Ordinal))
                    continue;
                var offset = label.Text.Length - edit.Before.Length;
                if (offset > 0 && !char.IsWhiteSpace(label.Text[offset - 1]) && !char.IsPunctuation(label.Text[offset - 1]))
                    continue;
                var updated = label.Text[..offset] + edit.After;
                if (!IsReferenceText(updated, allowBlank: true))
                    continue;

                var first = edit.After.Length == 0 ? FindLabelRun(label, offset) : null;
                changed |= ReplaceReferenceText(label, updated);
                label.EmptyLabelSlot?.Remove();
                if (first is not null)
                    // This empty text element remembers the suffix's original formatting run across saves.
                    first.AddAfterSelf(new XElement(W("t"), new XAttribute(XNamespace.Xml + "space", "preserve")));
            }
            return changed;
        }

        private static XElement? FindLabelRun(ReferenceText label, int offset)
        {
            foreach (var node in label.Nodes)
            {
                if (offset < node.Value.Length)
                    return node;
                offset -= node.Value.Length;
            }
            return null;
        }

        private bool EditContentsRow(int source, int target, string text, int? page, ReferenceIndex index,
            Dictionary<int, WordReferenceLayout> expected)
        {
            if (index.Layouts.GetValueOrDefault(source) is not { Kind: "entry" } entry)
                throw new InvalidDataException(ReferenceTargetError);

            var anchor = target == entry.Target ? index.Entries[source].Anchor : EnsureContentsBookmark(target, index);
            var cachedPage = page ?? entry.Page!.Value;
            if (!UpdateContentsRow(index.Entries[source], anchor, text, cachedPage))
                return false;
            expected.Add(source, new("entry", text, target, cachedPage));
            return true;
        }

        private bool EditReferenceCaption(int source, string suffix, string? prefix, ReferenceIndex index,
            Dictionary<int, WordReferenceLayout> expected)
        {
            if (index.Captions.GetValueOrDefault(source) is not { } caption)
                throw new InvalidDataException(ReferenceTargetError);
            prefix ??= caption.Prefix.Text;
            if (prefix == caption.Prefix.Text && suffix == caption.Suffix.Text)
                return false;
            ReplaceCaptionText(caption.Prefix, prefix, caption.Begin, before: true);
            ReplaceCaptionText(caption.Suffix, suffix, caption.End, before: false);
            expected.Add(source, new("caption", suffix, Prefix: prefix, Number: caption.Number));
            return true;
        }

        private void ReplaceCaptionText(ReferenceText original, string text, XElement boundary, bool before)
        {
            if (original.Nodes.Length > 0)
                ReplaceReferenceText(original, text);
            else if (text.Length > 0)
            {
                var run = new XElement(W("r"), TextElement(text));
                if (before)
                    boundary.AddBeforeSelf(run);
                else
                    boundary.AddAfterSelf(run);
            }
        }

        private bool SetContents(int source, WordContentsEntry[] entries, ReferenceIndex index,
            Dictionary<int, WordReferenceLayout> expected, out int blockCount)
        {
            if (entries.Length > MaxContentsRows ||
                entries.Any(entry => entry is null || !IsReferenceText(entry.Text) || entry.Page <= 0 ||
                    !index.Headings.ContainsKey(entry.Target)))
                throw new InvalidDataException("Use up to 256 contents rows with valid headings, labels and page numbers.");

            var first = source == -1 ? 0 : source;
            var end = first;
            if (source == -1)
            {
                if (_blocks.Length > 0 && IsContentsCandidate(0, index))
                    throw new InvalidDataException(ContentsTargetError);
            }
            else
            {
                if ((uint)source >= (uint)_blocks.Length || index.Layouts.GetValueOrDefault(source)?.Kind != "entry" ||
                    source > 0 && IsContentsCandidate(source - 1, index))
                    throw new InvalidDataException(ContentsTargetError);
                while (end < _blocks.Length && IsContentsCandidate(end, index))
                    end++;
            }

            var oldCount = end - first;
            if (oldCount > MaxContentsRows || Enumerable.Range(first, oldCount)
                .Any(current => index.Layouts.GetValueOrDefault(current)?.Kind != "entry"))
                throw new InvalidDataException(ContentsTargetError);
            var delta = entries.Length - oldCount;
            blockCount = _blocks.Length + delta;
            if (blockCount > MaxParagraphs)
                throw new InvalidDataException("The edit exceeds the browser's paragraph limit.");

            var matches = MatchContentsRows(first, oldCount, entries, index);
            var template = oldCount == 0 ? null : new XElement(_blocks[first]);
            var rows = new List<XElement>();
            var changed = delta != 0;
            for (var offset = 0; offset < entries.Length; offset++)
            {
                var entry = entries[offset];
                var anchor = EnsureContentsBookmark(entry.Target, index);
                var number = first + offset;
                var target = entry.Target >= end ? entry.Target + delta : entry.Target;
                int page;
                XElement paragraph;
                if (matches[offset] is { } current)
                {
                    var row = index.Entries[current];
                    page = entry.Page ?? row.Field.Number;
                    changed |= UpdateContentsRow(row, anchor, entry.Text, page) || current != number;
                    paragraph = _blocks[current];
                }
                else
                {
                    page = entry.Page ?? 1;
                    paragraph = template is null
                        ? NewContentsParagraph(anchor, entry.Text, page)
                        : CopyContentsParagraph(template, index.Entries[first].Anchor, anchor, entry.Text, page);
                    changed = true;
                }
                if (matches[offset] is null || entry.RefreshLevel)
                {
                    var level = ReadOutlineLevel(_blocks[entry.Target].Element(W("pPr"))) ?? 1;
                    changed |= WriteContentsIndent(paragraph, level);
                }
                rows.Add(paragraph);
                expected.Add(number, new("entry", entry.Text, target, page));
            }
            if (!changed)
                return false;

            for (var current = first; current < end; current++)
                _blocks[current].Remove();
            var next = end < _blocks.Length ? _blocks[end] : _section;
            if (next is null)
                _body.Add(rows);
            else
                next.AddBeforeSelf(rows);
            return true;
        }

        private static int?[] MatchContentsRows(int first, int count, WordContentsEntry[] entries, ReferenceIndex index)
        {
            var available = Enumerable.Range(first, count).ToList();
            var matches = new int?[entries.Length];
            // Reserve matching labels and caches before reusing a row that points to the same heading.
            Match((entry, row) => entry.Text == row.Text && entry.Page == row.Page);
            Match((entry, row) => entry.Text == row.Text);
            Match((_, _) => true);
            return matches;

            void Match(Func<WordContentsEntry, WordReferenceLayout, bool> predicate)
            {
                for (var offset = 0; offset < entries.Length; offset++)
                {
                    if (matches[offset] is not null)
                        continue;
                    var entry = entries[offset];
                    var position = available.FindIndex(source =>
                        index.Layouts[source] is { } row && row.Target == entry.Target && predicate(entry, row));
                    if (position < 0)
                        continue;
                    matches[offset] = available[position];
                    available.RemoveAt(position);
                }
            }
        }

        private bool IsContentsCandidate(int source, ReferenceIndex index)
        {
            if (index.Entries.ContainsKey(source))
                return true;
            var block = _blocks[source];
            if (block.Name != W("p"))
                return false;

            var style = AttributeValue(block.Element(W("pPr"))?.Element(W("pStyle")));
            return style == "ContentsRow" || style?.StartsWith("CellBridgeContentsRow", StringComparison.Ordinal) == true ||
                block.Descendants(W("hyperlink")).Any() &&
                block.Descendants(W("instrText")).Any(code => code.Value.TrimStart().StartsWith("PAGEREF", StringComparison.OrdinalIgnoreCase));
        }

        private string EnsureContentsBookmark(int source, ReferenceIndex index)
        {
            if (!index.Headings.TryGetValue(source, out var heading))
                throw new InvalidDataException("Choose a supported Word heading for the contents link.");
            if (heading is not null)
                return heading;

            var id = 0;
            while (!index.ReservedIds.Add(id))
                id++;
            var number = InvariantNumber(id);
            var name = "CellBridgeContents" + number;
            for (var suffix = 1; !index.ReservedNames.Add(name); suffix++)
                name = "CellBridgeContents" + number + "_" + InvariantNumber(suffix);
            var paragraph = _blocks[source];
            var first = paragraph.Elements().First(element => element.Name != W("pPr"));
            first.AddBeforeSelf(new XElement(W("bookmarkStart"), new XAttribute(W("id"), number), new XAttribute(W("name"), name)));
            paragraph.Add(new XElement(W("bookmarkEnd"), new XAttribute(W("id"), number)));
            index.Headings[source] = name;
            return name;
        }

        private bool UpdateContentsRow(ContentsRow row, string anchor, string text, int page)
        {
            var changed = ReplaceReferenceText(row.Label, text);
            if (changed || anchor != row.Anchor)
                row.Label.EmptyLabelSlot?.Remove();
            if (anchor != row.Anchor)
            {
                row.Link.SetAttributeValue(W("anchor"), anchor);
                var code = row.Field.Instruction.Value;
                var command = row.Field.Tokens[0];
                var start = code.IndexOf(command, StringComparison.Ordinal) + command.Length;
                start = code.IndexOf(row.Anchor, start, StringComparison.Ordinal);
                row.Field.Instruction.Value = code[..start] + anchor + code[(start + row.Anchor.Length)..];
                changed = true;
            }
            if (page != row.Field.Number)
            {
                row.Field.Result.Value = InvariantNumber(page);
                changed = true;
            }
            return changed;
        }

        private XElement CopyContentsParagraph(XElement template, string fromAnchor, string anchor, string text, int page)
        {
            var copy = new XElement(template);
            // Word uses paragraph IDs to associate comments and other metadata with an existing paragraph.
            copy.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration &&
                (attribute.Name.Namespace != _word || attribute.Name.LocalName is not ("rsidR" or "rsidRPr" or "rsidRDefault" or "rsidP")))
                .Remove();
            HasReferenceParagraphShape(copy, out var children);
            var row = ReadContentsRow(children, fromAnchor) ?? throw new InvalidDataException(ContentsTargetError);
            UpdateContentsRow(row, anchor, text, page);
            return copy;
        }

        private XElement NewContentsParagraph(string anchor, string text, int page) =>
            new(W("p"), new XElement(W("pPr"), ValueElement("pStyle", EnsureContentsStyle())),
                new XElement(W("hyperlink"), new XAttribute(W("anchor"), anchor), new XAttribute(W("history"), "1"),
                    new XElement(W("r"), new XElement(W("rPr"), ValueElement("color", "0563C1"), ValueElement("u", "single")),
                        TextElement(text))),
                new XElement(W("r"), new XElement(W("tab"))),
                FieldMarker("begin", dirty: true),
                new XElement(W("r"), new XElement(W("instrText"), new XAttribute(XNamespace.Xml + "space", "preserve"),
                    $" PAGEREF {anchor} \\h ")),
                FieldMarker("separate"), new XElement(W("r"), TextElement(InvariantNumber(page))), FieldMarker("end"));

        private bool WriteContentsIndent(XElement paragraph, int level)
        {
            // Use an absolute left indent so a previously generated row can serve as the template.
            var twips = Math.Min(level - 1, 6) * 240;
            var properties = paragraph.Element(W("pPr"));
            var chain = ParagraphPropertyChain(properties);
            var logical = ReadParagraphToggle(FindParagraphProperty(chain, "bidi")) ? "end" : "start";
            var logicalChars = logical + "Chars";
            var inheritedOrDirect = FindParagraphAttribute(chain, "ind", logicalChars, "leftChars", logical, "left");
            if (twips == 0 && inheritedOrDirect is null)
                return false;

            var useLogical = _word.NamespaceName == Strict || inheritedOrDirect?.Name.LocalName == logical ||
                inheritedOrDirect?.Name.LocalName == logicalChars;
            var value = InvariantNumber(twips);
            if (inheritedOrDirect?.Name.LocalName == (useLogical ? logical : "left") && inheritedOrDirect.Value == value)
                return false;
            var indent = GetOrAddLayoutProperty(properties ?? AddParagraphProperties(paragraph), "ind");
            indent.SetAttributeValue(W(logicalChars), null);
            indent.SetAttributeValue(W("leftChars"), null);
            indent.SetAttributeValue(W(useLogical ? "left" : logical), null);
            indent.SetAttributeValue(W(useLogical ? logical : "left"), value);
            return true;
        }

        private XElement FieldMarker(string type, bool dirty = false) =>
            new(W("r"), new XElement(W("fldChar"), new XAttribute(W("fldCharType"), type),
                dirty ? new XAttribute(W("dirty"), "1") : null));

        private string EnsureContentsStyle()
        {
            foreach (var id in _stylesById.Keys)
            {
                if (id != "ContentsRow" && !id.StartsWith("CellBridgeContentsRow", StringComparison.Ordinal))
                    continue;
                var paragraph = new XElement(W("p"), new XElement(W("pPr"), ValueElement("pStyle", id)));
                if (ParagraphAllowsDisplay(paragraph) && ReadParagraphLayout(paragraph)?.DotLeader is > 0)
                    return id;
            }

            var styleId = "CellBridgeContentsRow";
            for (var suffix = 1; _stylesById.ContainsKey(styleId); suffix++)
                styleId = "CellBridgeContentsRow" + InvariantNumber(suffix);
            var defaults = WordPageSetup.Default;
            var section = _body.Descendants(W("sectPr")).FirstOrDefault();
            var margin = section?.Element(W("pgMar"));
            var width = PagePoints(section?.Element(W("pgSz")), "w", defaults.Width) -
                PagePoints(margin, "left", defaults.Left) - PagePoints(margin, "right", defaults.Right);
            if (width is < 72 or > WordPageSetup.MaxSize || !double.IsFinite(width))
                width = defaults.Width - defaults.Left - defaults.Right;
            var tabs = new XElement(W("tabs"), new XElement(W("tab"), new XAttribute(W("val"), "right"),
                new XAttribute(W("leader"), "dot"), new XAttribute(W("pos"), InvariantNumber(WordPageSetup.Twips(width)))));
            var style = new XElement(W("style"), new XAttribute(W("type"), "paragraph"), new XAttribute(W("styleId"), styleId),
                ValueElement("name", "Contents entry"), new XElement(W("pPr"), tabs));
            AppendStyleDefinition(style);
            _stylesById.Add(styleId, style);
            return styleId;
        }

        private static bool ReplaceReferenceText(ReferenceText original, string updated)
        {
            var before = original.Text;
            if (before == updated)
                return false;

            var start = 0;
            while (start < before.Length && start < updated.Length && before[start] == updated[start])
                start++;
            if (SplitsSurrogate(before, start) || SplitsSurrogate(updated, start))
                start--;
            var oldEnd = before.Length;
            var newEnd = updated.Length;
            while (oldEnd > start && newEnd > start && before[oldEnd - 1] == updated[newEnd - 1])
            {
                oldEnd--;
                newEnd--;
            }
            if (SplitsSurrogate(before, oldEnd) || SplitsSurrogate(updated, newEnd))
            {
                oldEnd++;
                newEnd++;
            }

            var offset = 0;
            var next = start;
            foreach (var node in original.Nodes)
            {
                var prior = node.Value;
                var end = offset + prior.Length;
                // Keep characters outside the edit in their original formatting runs.
                var affected = start == oldEnd
                    ? next < newEnd && offset <= start && end >= start
                    : offset < oldEnd && end > start;
                if (affected)
                {
                    var left = Math.Max(0, start - offset);
                    var right = Math.Min(prior.Length, oldEnd - offset);
                    var until = end >= oldEnd ? newEnd : Math.Min(newEnd, next + right - left);
                    if (SplitsSurrogate(updated, until))
                        until++;
                    var value = string.Concat(prior.AsSpan(0, left), updated.AsSpan(next, until - next), prior.AsSpan(right));
                    if (value != prior)
                    {
                        node.Value = value;
                        if (value.Length > 0 && (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[^1])))
                            node.SetAttributeValue(XNamespace.Xml + "space", "preserve");
                    }
                    next = until;
                }
                offset = end;
            }
            return true;
        }

        private static string InvariantNumber(int number) => number.ToString(CultureInfo.InvariantCulture);
    }
}
