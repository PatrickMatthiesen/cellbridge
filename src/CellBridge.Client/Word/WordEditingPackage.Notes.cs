using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Word;

internal static partial class WordEditingPackage
{
    private static string? NoteKindForEdit(string? kind) => kind switch
    {
        "insertFootnote" or "editFootnote" or "deleteFootnote" => "footnote",
        "insertEndnote" or "editEndnote" or "deleteEndnote" => "endnote",
        _ => null
    };

    private sealed record NoteValidation(int Source, string Kind, int Id, int? Offset, string? Text, string BodyText);

    private sealed partial class Document
    {
        private const int MaxNotePartEntries = 256;
        private const int MaxNoteReferences = 64;
        private const int MaxParagraphNoteReferences = 8;
        private const int MaxNoteText = 1024;
        private const string NoteTargetError = "Choose a note or caret in a supported Word body paragraph.";
        private const string NoteTextError = "Use nonblank, single-line note text with no more than 1,024 characters.";
        private const string NotePartError = "This Word notes part cannot accept another note.";

        private sealed class NoteStory(string kind)
        {
            internal string Kind { get; } = kind;
            internal string? Path { get; set; }
            internal XDocument? Xml { get; set; }
            internal bool CanAppend { get; set; } = true;
            internal Dictionary<int, XElement?> Entries { get; } = new();
            internal Dictionary<int, int> ReferenceCounts { get; } = new();
            internal Dictionary<int, int> Ordinals { get; } = new();
            internal NoteNumbering? Numbering { get; set; }
        }

        private readonly record struct NoteNumbering(int Start, bool LowerRoman)
        {
            private static readonly string[] Hundreds = ["", "c", "cc", "ccc", "cd", "d", "dc", "dcc", "dccc", "cm"];
            private static readonly string[] Tens = ["", "x", "xx", "xxx", "xl", "l", "lx", "lxx", "lxxx", "xc"];
            private static readonly string[] Ones = ["", "i", "ii", "iii", "iv", "v", "vi", "vii", "viii", "ix"];

            internal string? Format(int index)
            {
                var number = Start + index;
                if (!LowerRoman)
                    return number.ToString(CultureInfo.InvariantCulture);
                if (number is < 1 or > 3999)
                    return null;
                return new string('m', number / 1000) + Hundreds[number / 100 % 10] + Tens[number / 10 % 10] + Ones[number % 10];
            }
        }

        private sealed record NoteAnchor(NoteStory Story, XElement Marker, int Id, int Offset);

        private readonly NoteStory _footnotes = new("footnote");
        private readonly NoteStory _endnotes = new("endnote");
        private int _noteReferenceCount;
        private int _remainingNoteReferences = MaxNoteReferences;

        private void IndexNotes(MainDocumentPart main, XElement? settings)
        {
            IndexNotePart(_footnotes, main.FootnotesPart);
            IndexNotePart(_endnotes, main.EndnotesPart);
            _footnotes.Numbering = ReadNoteNumbering(settings, _footnotes.Kind);
            _endnotes.Numbering = ReadNoteNumbering(settings, _endnotes.Kind);
            foreach (var marker in _body.Descendants().Where(IsNoteReference))
            {
                if (!TryReadNoteId(marker, out var id) || id <= 0)
                    continue;
                var story = NoteStoryForMarker(marker);
                story.ReferenceCounts[id] = story.ReferenceCounts.GetValueOrDefault(id) + 1;
                if (!IsPlainNoteReference(marker, out _) || marker.Ancestors().Any(IsExcludedDisplayContent))
                    continue;

                _noteReferenceCount++;
                story.Ordinals.TryAdd(id, story.Ordinals.Count);
            }
        }

        private NoteNumbering? ReadNoteNumbering(XElement? settings, string kind)
        {
            var name = W(kind + "Pr");
            if (_body.Descendants(name).Any(sectionProperties => sectionProperties.Ancestors(W("sectPr")).Any() &&
                sectionProperties.Descendants().Any(element => element.Name.Namespace == _word &&
                    element.Name.LocalName is "numFmt" or "numStart" or "numRestart")))
                return null;

            // MS-OI29500 §2.1.306: Word defaults endnotes to lowerRoman.
            var defaultFormat = kind == "endnote" ? "lowerRoman" : "decimal";
            var matches = settings?.Descendants(name).Take(2).ToArray();
            if (matches is null or [])
                return new(1, defaultFormat == "lowerRoman");
            if (matches is not [var properties] || properties.Parent != settings ||
                ReadValue("numRestart", "continuous") != "continuous")
                return null;

            var format = ReadValue("numFmt", defaultFormat);
            if (format is not ("decimal" or "lowerRoman") ||
                !ushort.TryParse(ReadValue("numStart", "1"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var start))
                return null;
            return new(start, format == "lowerRoman");

            string? ReadValue(string localName, string defaultValue) =>
                properties.Descendants(W(localName)).Take(2).ToArray() switch
                {
                    [] => defaultValue,
                    [var element] when element.Parent == properties && !element.HasElements && !HasOtherNodes(element) &&
                        element.Attributes().All(attribute => attribute.IsNamespaceDeclaration || attribute.Name == W("val"))
                        => AttributeValue(element),
                    _ => null
                };
        }

        private void IndexNotePart(NoteStory story, OpenXmlPart? part)
        {
            if (part is null)
                return;
            story.Path = PartPath(part);
            story.CanAppend = false;
            if (!_zip.Contains(story.Path) || _zip.PartLength(story.Path) is <= 0 or > 512 * 1024)
                return;

            try
            {
                var xml = _zip.ReadXml(story.Path, new PackageMemoryBudget(8 * 1024 * 1024), 32);
                if (xml.Root?.Name != W(story.Kind + "s"))
                    return;

                var notes = xml.Root.Elements(W(story.Kind)).Take(MaxNotePartEntries + 1).ToArray();
                if (notes.Length > MaxNotePartEntries)
                    return;
                story.Xml = xml;
                story.CanAppend = notes.Length < MaxNotePartEntries && !HasOtherNodes(xml.Root) &&
                    xml.Root.Elements().All(note => note.Name == W(story.Kind));
                foreach (var note in notes)
                {
                    if (!TryReadNoteId(note, out var id))
                    {
                        story.CanAppend = false;
                        continue;
                    }
                    if (!story.Entries.TryAdd(id, note))
                    {
                        story.Entries[id] = null;
                        story.CanAppend = false;
                    }
                }
            }
            catch (Exception error) when (error is InvalidDataException or IOException or XmlException)
            {
                // Optional malformed parts remain untouched and cannot be edited.
            }
        }

        private bool IsNoteReference(XElement element) =>
            element.Name.Namespace == _word && element.Name.LocalName is "footnoteReference" or "endnoteReference";

        private NoteStory NoteStoryForMarker(XElement marker) => marker.Name == W("footnoteReference") ? _footnotes : _endnotes;

        private bool TryReadNoteId(XElement element, out int id) =>
            int.TryParse((string?)element.Attribute(W("id")), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out id);

        private bool IsPlainNoteReference(XElement marker, out int id) =>
            TryReadNoteId(marker, out id) && id > 0 && !marker.Nodes().Any() &&
            marker.Attributes().All(attribute => attribute.IsNamespaceDeclaration || attribute.Name == W("id") ||
                attribute.Name == W("customMarkFollows") && IsOff(attribute.Value));

        private bool IsNoteParagraphChild(XElement child) =>
            child.Name == W("r") || child.Name == W("proofErr") && !child.Nodes().Any() &&
            child.Attributes().All(attribute => attribute.Name == W("type")) &&
            (string?)child.Attribute(W("type")) is "spellStart" or "spellEnd" or "gramStart" or "gramEnd";

        private IEnumerable<NoteAnchor> EnumerateNoteAnchors(IEnumerable<XElement> runs)
        {
            var offset = 0;
            foreach (var run in runs)
            {
                if (!PropertiesAllowDisplay(run, "rPr", "rStyle", null, "character", allowImplicitCharacterBase: true))
                    continue;
                foreach (var child in run.Elements())
                {
                    if (IsNoteReference(child))
                    {
                        if (IsPlainNoteReference(child, out var id))
                            yield return new(NoteStoryForMarker(child), child, id, offset);
                    }
                    else if (child.Name == W("t"))
                        offset += child.Value.Length;
                    else if (child.Name.Namespace == _word && child.Name.LocalName is "tab" or "br" or "cr")
                        offset++;
                }
            }
        }

        private WordFootnoteLayout[]? ReadNoteReferences(int source, XElement block, XElement[] children, int displayLength)
        {
            if (_remainingNoteReferences == 0 || !children.Any(child => child.Elements().Any(IsNoteReference)) ||
                !children.All(child => IsNoteParagraphChild(child) && (child.Name != W("r") ||
                    IsReferenceRun(child, "footnoteReference", "endnoteReference"))))
                return null;

            var runs = children.Where(child => child.Name == W("r")).ToArray();
            if (runs.Where(run => PropertiesAllowDisplay(run, "rPr", "rStyle", null, "character", allowImplicitCharacterBase: true))
                .SelectMany(run => run.Elements()).Sum(NoteDisplayLength) != displayLength)
                return null;

            var canEdit = !_locked && !_trackChanges && ReadNoteParagraph(source, block) is not null;
            var result = new List<WordFootnoteLayout>();
            foreach (var anchor in EnumerateNoteAnchors(runs))
            {
                if (anchor.Story.Entries.GetValueOrDefault(anchor.Id) is not { } note ||
                    ReadNoteText(anchor.Story, note) is not { } text ||
                    !anchor.Story.Ordinals.TryGetValue(anchor.Id, out var index))
                    continue;

                var number = anchor.Story.Numbering?.Format(index);
                result.Add(new(anchor.Offset, number, text, anchor.Story.Kind, anchor.Id,
                    canEdit && anchor.Story.ReferenceCounts.GetValueOrDefault(anchor.Id) == 1 &&
                    EditableNoteText(anchor.Story, note) is not null));
                if (result.Count == Math.Min(_remainingNoteReferences, MaxParagraphNoteReferences))
                    break;
            }
            _remainingNoteReferences -= result.Count;
            return result.Count == 0 ? null : result.ToArray();

            int NoteDisplayLength(XElement child) => child.Name == W("t") ? child.Value.Length :
                child.Name.Namespace == _word && child.Name.LocalName is "tab" or "br" or "cr" ? 1 : 0;
        }

        private string? ReadNoteText(NoteStory story, XElement note)
        {
            if ((string?)note.Attribute(W("type")) is not (null or "normal") || HasOtherNodes(note))
                return null;
            var paragraphs = note.Elements().Take(9).ToArray();
            if (paragraphs.Length > 8 || paragraphs.Any(p => p.Name != W("p") ||
                !HasReferenceParagraphShape(p, out var runs) ||
                runs.Any(run => !IsReferenceRun(run, story.Kind + "Ref"))))
                return null;
            var text = string.Join('\n', paragraphs.Select(ReadDisplayText).Where(line => line is not null)).Trim();
            return text.Length is > 0 and <= MaxNoteText ? text : null;
        }

        private XElement? EditableNoteText(NoteStory story, XElement note)
        {
            if (note.Elements().Take(2).ToArray() is not [var paragraph] ||
                !HasPlainParagraphProperties(paragraph, paragraph.Element(W("pPr"))) ||
                paragraph.Descendants().Any(PreventsTableLayout) ||
                note.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                    attribute.Name != W("id") && attribute.Name != W("type")))
                return null;

            XElement? text = null;
            var hasNumber = false;
            var noteRef = W(story.Kind + "Ref");
            foreach (var run in paragraph.Elements(W("r")))
            {
                var content = run.Elements().Where(child => child.Name != W("rPr")).ToArray();
                if (ReadRun(new XElement(run.Name, run.Attributes(), run.Elements().Where(child => child.Name != noteRef)),
                        0, allowNoteReferences: true) is null)
                    return null;
                foreach (var child in content)
                {
                    if (child.Name == noteRef && !hasNumber && text is null && !child.HasAttributes && !child.Nodes().Any())
                        hasNumber = true;
                    else if (child.Name == W("t") && IsReferenceText(child.Value, allowBlank: true))
                    {
                        if (!string.IsNullOrWhiteSpace(child.Value))
                        {
                            if (text is not null)
                                return null;
                            text = child;
                        }
                    }
                    else if (child.Name != W("tab") || text is not null)
                        return null;
                }
            }
            return text;
        }

        private WordParagraphProjection? ReadNoteParagraph(int source, XElement paragraph) =>
            HasNoteParagraphShape(source, paragraph) ? ReadParagraph(source, paragraph, allowNoteReferences: true) : null;

        private bool HasNoteParagraphShape(int source, XElement paragraph) =>
            IsReferenceParagraph(source, paragraph, out var children) && children.All(IsNoteParagraphChild) &&
            !children.SelectMany(child => child.Elements(W("t"))).Any(text => text.Value.Contains('\r'));

        private bool CanInsertNote(int source, XElement block, WordParagraphProjection paragraph, WordFootnoteLayout[]? notes)
        {
            if (_locked || _trackChanges || _noteReferenceCount >= MaxNoteReferences ||
                !_footnotes.CanAppend && !_endnotes.CanAppend || block.Name != W("p"))
                return false;
            if (paragraph.NoteAnchors is { } anchors)
                return anchors.Length < MaxParagraphNoteReferences;
            if (!paragraph.ReadOnly)
                return HasNoteParagraphShape(source, block);
            return notes is not null && ReadNoteParagraph(source, block) is not null &&
                !EnumerateNoteAnchors(block.Elements(W("r"))).Skip(MaxParagraphNoteReferences - 1).Any();
        }

        private MemoryStream EditNote(WordReferenceEdit edit, string kind, out NoteValidation? validation)
        {
            validation = null;
            if ((uint)edit.Source >= (uint)_blocks.Length ||
                ReadNoteParagraph(edit.Source, _blocks[edit.Source]) is not { } projection)
                throw new InvalidDataException(NoteTargetError);

            var story = kind == "footnote" ? _footnotes : _endnotes;
            var paragraph = _blocks[edit.Source];
            var runs = paragraph.Elements(W("r")).ToArray();
            var anchors = EnumerateNoteAnchors(runs).ToArray();
            var bodyText = string.Concat(projection.Runs.Select(run => run.Text));
            var text = edit.Text?.Trim();

            if (edit.Kind is "insertFootnote" or "insertEndnote")
            {
                if (!edit.HasOnly(WordReferenceEdit.Fields.Text | WordReferenceEdit.Fields.Offset) ||
                    edit.Offset is not int offset || (uint)offset > (uint)bodyText.Length || SplitsSurrogate(bodyText, offset))
                    throw new InvalidDataException(NoteTargetError);
                if (!IsValidNoteText(edit.Text))
                    throw new InvalidDataException(NoteTextError);
                if (!story.CanAppend || anchors.Length >= MaxParagraphNoteReferences || _noteReferenceCount >= MaxNoteReferences)
                    throw new InvalidDataException(NotePartError);

                var id = 1;
                while (story.Entries.ContainsKey(id) || story.ReferenceCounts.ContainsKey(id))
                    id++;
                PlaceNoteReference(paragraph, runs, projection.Runs, offset,
                    NewNoteNumberRun(story.Kind + "Reference", new XAttribute(W("id"), id)));
                if (story.Xml is null)
                    CreateNotePart(story);
                story.Xml!.Root!.Add(new XElement(W(kind), new XAttribute(W("id"), id),
                    new XElement(W("p"), NewNoteNumberRun(kind + "Ref"),
                        new XElement(W("r"), new XElement(W("t"), new XAttribute(XNamespace.Xml + "space", "preserve"), " " + text)))));
                _changes[story.Path!] = story.Xml;
                validation = new(edit.Source, kind, id, offset, text, bodyText);
                return SaveDocumentForEditor();
            }

            var delete = edit.Kind is "deleteFootnote" or "deleteEndnote";
            var allowed = delete ? WordReferenceEdit.Fields.NoteId : WordReferenceEdit.Fields.NoteId | WordReferenceEdit.Fields.Text;
            if (!edit.HasOnly(allowed) || edit.NoteId is not > 0 ||
                story.ReferenceCounts.GetValueOrDefault(edit.NoteId.Value) != 1 ||
                anchors.FirstOrDefault(anchor => anchor.Story == story && anchor.Id == edit.NoteId.Value) is not { } selected ||
                story.Entries.GetValueOrDefault(selected.Id) is not { } note || ReadNoteText(story, note) is not { } current ||
                EditableNoteText(story, note) is not { } slot)
                throw new InvalidDataException(NoteTargetError);

            if (delete)
            {
                var run = selected.Marker.Parent!;
                selected.Marker.Remove();
                if (run.Elements().All(child => child.Name == W("rPr")))
                    run.Remove();
                note.Remove();
            }
            else
            {
                if (!IsValidNoteText(edit.Text))
                    throw new InvalidDataException(NoteTextError);
                if (text == current)
                    return _zip.UnchangedForEditor();
                var original = slot.Value;
                slot.Value = original[..(original.Length - original.TrimStart().Length)] + text + original[original.TrimEnd().Length..];
                if (char.IsWhiteSpace(slot.Value[0]) || char.IsWhiteSpace(slot.Value[^1]))
                    slot.SetAttributeValue(XNamespace.Xml + "space", "preserve");
            }
            _changes[story.Path!] = story.Xml!;
            validation = new(edit.Source, kind, selected.Id, delete ? null : selected.Offset, text, bodyText);
            return delete ? SaveDocumentForEditor() : SavePartsForEditor();
        }

        private static bool IsValidNoteText(string? text) => text is { Length: <= MaxNoteText } && IsReferenceText(text);

        private bool ValidateNoteEdit(NoteValidation expected)
        {
            var block = _blocks[expected.Source];
            if (ReadNoteParagraph(expected.Source, block) is not { } projection ||
                string.Concat(projection.Runs.Select(run => run.Text)) != expected.BodyText)
                return false;

            var story = expected.Kind == "footnote" ? _footnotes : _endnotes;
            if (expected.Offset is not int offset)
                return !story.ReferenceCounts.ContainsKey(expected.Id) && !story.Entries.ContainsKey(expected.Id);

            return story.ReferenceCounts.GetValueOrDefault(expected.Id) == 1 &&
                EnumerateNoteAnchors(block.Elements(W("r"))).Any(anchor =>
                    anchor.Story == story && anchor.Id == expected.Id && anchor.Offset == offset) &&
                story.Entries.GetValueOrDefault(expected.Id) is { } note &&
                ReadNoteText(story, note) == expected.Text && EditableNoteText(story, note) is not null;
        }

        private void PlaceNoteReference(XElement paragraph, XElement[] runs, WordRunProjection[] projection, int offset,
            XElement reference)
        {
            for (var index = 0; index < runs.Length; index++)
            {
                var length = projection[index].Text.Length;
                if (offset >= length)
                {
                    offset -= length;
                    continue;
                }

                var run = runs[index];
                if (SplitsParagraphMarkers(run))
                    throw new InvalidDataException("Choose a caret position outside Word proofing marks.");
                if (offset == 0)
                    run.AddBeforeSelf(reference);
                else
                {
                    var (left, right) = SplitTextRun(run, offset, allowNoteReferences: true);
                    run.ReplaceWith(left, reference, right);
                }
                return;
            }
            paragraph.Add(reference);
        }

        private XElement NewNoteNumberRun(string marker, XAttribute? id = null) =>
            new(W("r"), new XElement(W("rPr"), new XElement(W("vertAlign"), new XAttribute(W("val"), "superscript"))),
                new XElement(W(marker), id));

        private void CreateNotePart(NoteStory story)
        {
            var name = story.Kind + "s";
            var directory = _documentPath[..(_documentPath.LastIndexOf('/') + 1)];
            var types = _types.Root!;
            var names = types.Elements(ContentTypes + "Override").Select(type => (string?)type.Attribute("PartName"))
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            var target = name + ".xml";
            for (var suffix = 1; _zip.Contains(directory + target) || names.Contains("/" + directory + target); suffix++)
                target = name + suffix.ToString(CultureInfo.InvariantCulture) + ".xml";
            story.Path = directory + target;

            var root = MainRelationships.Root!;
            var relationships = root.Elements(Relationships + "Relationship");
            var typeName = DocumentRelationshipNamespace.NamespaceName + "/" + name;
            if (relationships.Any(relationship => ((string?)relationship.Attribute("Type"))?.EndsWith("/" + name,
                    StringComparison.Ordinal) == true))
                throw new InvalidDataException(NotePartError);
            var ids = relationships.Select(relationship => (string?)relationship.Attribute("Id")).ToHashSet(StringComparer.Ordinal);
            var relationshipId = "rIdBrowser" + name;
            for (var suffix = 1; ids.Contains(relationshipId); suffix++)
                relationshipId = "rIdBrowser" + name + suffix.ToString(CultureInfo.InvariantCulture);

            root.Add(new XElement(Relationships + "Relationship", new XAttribute("Id", relationshipId),
                new XAttribute("Type", typeName), new XAttribute("Target", target)));
            types.Add(new XElement(ContentTypes + "Override", new XAttribute("PartName", "/" + story.Path),
                new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml." + name + "+xml")));
            _changes[MainRelationshipsPath] = MainRelationships;
            _changes[ContentTypesPath] = _types;

            story.Xml = new XDocument(new XElement(W(name), new XAttribute(XNamespace.Xmlns + "w", _word.NamespaceName),
                NewNoteSeparator(story.Kind, -1, "separator"), NewNoteSeparator(story.Kind, 0, "continuationSeparator")));
        }

        private XElement NewNoteSeparator(string kind, int id, string type) =>
            new(W(kind), new XAttribute(W("type"), type), new XAttribute(W("id"), id),
                new XElement(W("p"), new XElement(W("r"), new XElement(W(type)))));
    }
}
