using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbook
{
    private const int MaxNoteLength = 4096;
    private const int MaxNotesPerSheet = 256;
    private const int MaxNoteCharactersPerSheet = 128 * 1024;
    private const int MaxProjectedNoteCharacters = 512 * 1024;
    private const int MaxNotePartBytes = 1024 * 1024;
    private const string NoteAuthor = "CellBridge";
    private const string CommentsRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
    private const string VmlRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";
    private const string DrawingRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
    private const string SpreadsheetDrawingNamespace =
        "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    private const string CommentsContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
    private const string VmlContentType = "application/vnd.openxmlformats-officedocument.vmlDrawing";
    private static readonly XNamespace NoteContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
    private static readonly XNamespace Vml = "urn:schemas-microsoft-com:vml";
    private static readonly XNamespace VmlOffice = "urn:schemas-microsoft-com:office:office";
    private static readonly XNamespace VmlExcel = "urn:schemas-microsoft-com:office:excel";
    private static readonly XName NoteDrawingId = OfficeRelationships + "id";

    private sealed record WorksheetNote(string Text, XElement Comment, XElement Shape);
    private sealed record WorksheetNoteParts(XElement DrawingLink, XElement CommentsRelationship, XElement VmlRelationship,
        string CommentsPath, string VmlPath, XDocument Comments, XDocument Drawing,
        Dictionary<CellAddress, WorksheetNote> Notes, bool Generated);

    private static (IReadOnlyDictionary<string, string>? Notes, bool CanEditNotes) ReadNotes(
        ExcelPackage workbook, uint sheetId, ExcelWorksheet worksheet, BrowserSheetLayout layout, ref int remainingCharacters)
    {
        if (!SupportsNoteDimensions(workbook.LoadedWorksheetRoot(sheetId)!, worksheet) ||
            !TryReadNoteParts(workbook, sheetId, out _, out var parts))
            return default;
        if (parts is null)
            return (null, HasNoteShapeBlock(sheetId));

        var projected = new Dictionary<string, string>(StringComparer.Ordinal);
        var characters = 0;
        foreach (var (address, note) in parts.Notes)
        {
            if (!Grid.Contains(address) || layout.RowHeights.GetValueOrDefault(address.Row, 1) == 0 ||
                layout.ColumnWidths.GetValueOrDefault(address.Column, 1) == 0 ||
                IsMergedNoteInterior(worksheet, address))
                continue;
            var reference = address.ToString();
            characters += reference.Length + note.Text.Length;
            projected.Add(reference, note.Text);
        }
        if (characters > remainingCharacters)
            return default;
        remainingCharacters -= characters;
        workbook.Charge(128L * projected.Count + 2L * characters);
        return (projected.Count == 0 ? null : projected, parts.Generated);
    }

    private static MemoryStream EditNote(ExcelPackage workbook, uint sheetId, ExcelWorksheet worksheet,
        BrowserWorkbookEdit edit)
    {
        var address = ParseAddress(edit.Range);
        var removing = edit.Kind == "removeNote";
        var text = edit.Name;
        if (!removing && !IsPlainNoteText(text))
            throw InputError($"Enter nonblank note text up to {MaxNoteLength} characters using supported text characters.");

        worksheet.ValidatePlainEditing(MaxColumns, MaxRestrictedRanges);
        var root = workbook.LoadedWorksheetRoot(sheetId)!;
        if (worksheet.PlainEditingReadOnly || !SupportsNoteDimensions(root, worksheet) ||
            IsMergedNoteInterior(worksheet, address) || !IsVisibleNoteCell(worksheet, address) ||
            !HasNoteShapeBlock(sheetId) || !TryReadNoteParts(workbook, sheetId, out var relationships, out var parts) ||
            parts is { Generated: false })
            throw UnsupportedNotes();

        var existing = parts?.Notes.GetValueOrDefault(address);
        if (removing ? existing is null : existing?.Text == text)
            return workbook.UnchangedForEditor();
        if (!removing && (existing is null && parts?.Notes.Count >= MaxNotesPerSheet ||
            (parts?.Notes.Values.Sum(note => note.Text.Length) ?? 0) - (existing?.Text.Length ?? 0) + text!.Length >
                MaxNoteCharactersPerSheet))
            throw InputError("This worksheet has reached the browser's cell note limit.");

        var updates = new Dictionary<string, XDocument>(StringComparer.OrdinalIgnoreCase);
        var addingParts = parts is null;
        if (parts is null)
        {
            var suffix = Guid.NewGuid().ToString("N");
            var directory = workbook.SheetPath(sheetId)[..(workbook.SheetPath(sheetId).LastIndexOf('/') + 1)];
            var commentsPath = directory + "cellbridge-notes/comments-" + suffix + ".xml";
            var vmlPath = directory + "cellbridge-notes/notes-" + suffix + ".vml";
            if (!workbook.CanAddLeafPart(commentsPath) || !workbook.CanAddLeafPart(vmlPath))
                throw UnsupportedNotes();

            relationships ??= new XDocument(new XElement(PackageRelationships + "Relationships"));
            var commentsRelationship = AddNoteRelationship(CommentsRelationshipType, commentsPath);
            var drawingsRelationship = AddNoteRelationship(VmlRelationshipType, vmlPath);
            var drawingLink = new XElement(S + "legacyDrawing",
                new XAttribute(NoteDrawingId, (string)drawingsRelationship.Attribute("Id")!));
            // legacyDrawing precedes the remaining drawing references, tableParts and worksheet extensions.
            var next = root.Elements().FirstOrDefault(element => element.Name.Namespace == S &&
                element.Name.LocalName is "legacyDrawingHF" or "picture" or "oleObjects" or "controls" or
                    "webPublishItems" or "tableParts" or "extLst");
            if (next is null)
                root.Add(drawingLink);
            else
                next.AddBeforeSelf(drawingLink);

            AddNoteContentType(commentsPath, CommentsContentType);
            AddNoteContentType(vmlPath, VmlContentType);
            parts = new WorksheetNoteParts(drawingLink, commentsRelationship, drawingsRelationship, commentsPath, vmlPath,
                new XDocument(new XElement(S + "comments", new XElement(S + "authors", new XElement(S + "author", NoteAuthor)),
                    new XElement(S + "commentList"))),
                NewNoteDrawing(sheetId), [], Generated: true);

            XElement AddNoteRelationship(string type, string path)
            {
                var id = "rIdCellBridgeNote" + suffix + (type == CommentsRelationshipType ? "Comments" : "Drawing");
                if (relationships.Root!.Elements().Any(entry => Required(entry, "Id") == id) ||
                    root.DescendantsAndSelf().Attributes().Any(attribute =>
                        attribute.Name.Namespace == OfficeRelationships && attribute.Value.Trim() == id))
                    throw UnsupportedNotes();
                var relation = new XElement(PackageRelationships + "Relationship",
                    new XAttribute("Id", id), new XAttribute("Type", type),
                    new XAttribute("Target", path[directory.Length..]));
                relationships.Root!.Add(relation);
                return relation;
            }
        }

        if (removing && parts.Notes.Count == 1)
        {
            parts.DrawingLink.Remove();
            parts.CommentsRelationship.Remove();
            parts.VmlRelationship.Remove();
            string[] removed = [parts.CommentsPath, parts.VmlPath];
            workbook.ContentTypeDocument().Root!.Elements(NoteContentTypes + "Override").Where(entry =>
                removed.Any(path => string.Equals((string?)entry.Attribute("PartName"), "/" + path,
                    StringComparison.OrdinalIgnoreCase))).Remove();
            return workbook.SaveWorksheetPartsForEditor(sheetId, relationships!, updates, removed, updateMetadata: true);
        }

        if (removing)
        {
            existing!.Comment.Remove();
            existing.Shape.Remove();
        }
        else if (existing is not null)
            existing.Comment.Element(S + "text")!.ReplaceWith(NewNoteText(text!));
        else
        {
            var idBase = checked((int)sheetId * 1024);
            var shapeIds = parts.Notes.Values.Select(note => (string)note.Shape.Attribute("id")!).ToHashSet(StringComparer.Ordinal);
            var id = Enumerable.Range(idBase + 1, MaxNotesPerSheet).First(candidate => !shapeIds.Contains(NoteShapeId(candidate)));
            parts.Comments.Root!.Element(S + "commentList")!.Add(new XElement(S + "comment",
                new XAttribute("ref", address.ToString()), new XAttribute("authorId", 0), NewNoteText(text!)));
            parts.Drawing.Root!.Add(NewNoteShape(address, id));
        }

        updates.Add(parts.CommentsPath, parts.Comments);
        if (removing || existing is null)
            updates.Add(parts.VmlPath, parts.Drawing);
        return workbook.SaveWorksheetPartsForEditor(sheetId, relationships!, updates, [], addingParts);

        void AddNoteContentType(string path, string contentType) =>
            workbook.ContentTypeDocument().Root!.Add(new XElement(NoteContentTypes + "Override",
                new XAttribute("PartName", "/" + path), new XAttribute("ContentType", contentType)));
    }

    internal static bool HasGeneratedNotes(ExcelPackage workbook, uint sheetId)
    {
        _ = workbook.Sheet(sheetId);
        return TryReadNoteParts(workbook, sheetId, out _, out var parts, allowDrawing: false) &&
            parts is { Generated: true };
    }

    internal static void ValidateNoteMerge(ExcelPackage workbook, uint sheetId, CellRange range)
    {
        const string unsupported = "Open this worksheet in Excel to merge cells with unsupported notes.";
        var links = workbook.WorksheetRelationshipDocument(sheetId)?.Root?.Elements(PackageRelationships + "Relationship")
            .Where(relationship => (string?)relationship.Attribute("Type") == CommentsRelationshipType)
            .Take(2).ToArray() ?? [];
        if (links.Length == 0)
            return;

        if (links is not [var link] ||
            workbook.ReadWorksheetLeafPart(sheetId, link, CommentsContentType, MaxNotePartBytes, out var document) is null ||
            document?.Root is not { } root || root.Name != S + "comments" ||
            root.Elements(S + "commentList").Take(2).ToArray() is not [var list])
            throw InputError(unsupported);

        // A note may have no corresponding cell record, and its text may use rich formatting.
        foreach (var comment in list.Elements())
        {
            if (comment.Name != S + "comment" ||
                !ExcelPlainTable.TryRange((string?)comment.Attribute("ref"), out var reference) ||
                reference.Start != reference.End)
                throw InputError(unsupported);
            if (range.Contains(reference.Start) && reference.Start != range.Start)
                throw InputError("Move or remove notes in the other selected cells before merging.");
        }
    }

    internal static void ShiftNotes(ExcelPackage workbook, uint sheetId, WorksheetPart sheet,
        BrowserWorkbookStructure.AxisShift shift)
    {
        if (!TryReadNoteParts(workbook, sheetId, out _, out var parts, allowDrawing: false) || parts is not { Generated: true } ||
            sheet.WorksheetCommentsPart is not { } commentsPart ||
            sheet.Worksheet!.GetFirstChild<LegacyDrawing>() is not { } legacy || legacy.Id?.Value is not { } drawingId ||
            !sheet.TryGetPartById(drawingId, out var related) || related is not VmlDrawingPart vmlPart)
            throw UnsupportedNotes();

        var changed = false;
        foreach (var (address, note) in parts.Notes)
        {
            if (shift.MapPoint(shift.Coordinate(address)) is not { } point)
            {
                note.Comment.Remove();
                note.Shape.Remove();
                changed = true;
            }
            else if (point != shift.Coordinate(address))
            {
                var moved = shift.WithCoordinate(address, point);
                note.Comment.SetAttributeValue("ref", moved.ToString());
                var id = int.Parse(((string)note.Shape.Attribute("id")!).AsSpan(8), CultureInfo.InvariantCulture);
                note.Shape.ReplaceWith(NewNoteShape(moved, id));
                changed = true;
            }
        }

        if (!changed)
            return;
        if (!parts.Comments.Root!.Element(S + "commentList")!.HasElements)
        {
            legacy.Remove();
            sheet.DeletePart(commentsPart);
            sheet.DeletePart(vmlPart);
            return;
        }
        Save(commentsPart, parts.Comments);
        Save(vmlPart, parts.Drawing);

        static void Save(OpenXmlPart part, XDocument document)
        {
            using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
            document.Save(stream, SaveOptions.DisableFormatting);
        }
    }

    private static bool TryReadNoteParts(ExcelPackage workbook, uint sheetId, out XDocument? relationships,
        out WorksheetNoteParts? parts, bool allowDrawing = true)
    {
        parts = null;
        relationships = null;
        try
        {
            var root = workbook.LoadedWorksheetRoot(sheetId)!;
            if (root.Elements().Any(child => child.Name.Namespace != S || child.Name.LocalName is
                "legacyDrawingHF" or "picture" or "oleObjects" or "controls" or "extLst"))
                return false;
            var link = root.Elements(S + "legacyDrawing").SingleOrDefault();
            var drawingLink = root.Elements(S + "drawing").SingleOrDefault();
            if (drawingLink is not null && !allowDrawing)
                return false;
            relationships = workbook.WorksheetRelationshipDocument(sheetId);
            var relationshipRoot = relationships?.Root;
            if (relationshipRoot is not null && (relationshipRoot.Name != PackageRelationships + "Relationships" ||
                !PlainMarkup(relationshipRoot)))
                return false;

            var relationshipIds = new HashSet<string>(StringComparer.Ordinal);
            XElement? commentsLink = null;
            XElement? vmlLink = null;
            XElement? drawingRelationship = null;
            foreach (var relationship in relationshipRoot?.Elements() ?? [])
            {
                if (relationship.Name != PackageRelationships + "Relationship" ||
                    !PlainMarkup(relationship, "Id", "Type", "Target", "TargetMode") || relationship.HasElements ||
                    (string?)relationship.Attribute("Id") is not { Length: > 0 } id ||
                    !relationshipIds.Add(XmlConvert.VerifyNCName(id)) ||
                    (string?)relationship.Attribute("Type") is not { Length: > 0 } type ||
                    (string?)relationship.Attribute("Target") is not { Length: > 0 } ||
                    (string?)relationship.Attribute("TargetMode") is not (null or "Internal" or "External") ||
                    type.EndsWith("/threadedComment", StringComparison.OrdinalIgnoreCase) ||
                    type.EndsWith("/threadedComments", StringComparison.OrdinalIgnoreCase))
                    return false;
                if (type == CommentsRelationshipType)
                {
                    if (commentsLink is not null)
                        return false;
                    commentsLink = relationship;
                }
                else if (type == VmlRelationshipType)
                {
                    if (vmlLink is not null)
                        return false;
                    vmlLink = relationship;
                }
                else if (type == DrawingRelationshipType)
                {
                    if (!allowDrawing || drawingRelationship is not null)
                        return false;
                    drawingRelationship = relationship;
                }
            }

            if (drawingLink is not null || drawingRelationship is not null)
            {
                if (drawingLink is null || drawingRelationship is null ||
                    !IsIndependentNoteWorksheetDrawing(workbook, sheetId, root, drawingLink, drawingRelationship))
                    return false;
            }

            if (link is null || commentsLink is null || vmlLink is null)
                return link is null && commentsLink is null && vmlLink is null;
            var commentsId = Required(commentsLink, "Id");
            if (!PlainMarkup(link, NoteDrawingId) || link.HasElements || link.Attribute(NoteDrawingId) is not { } anchor ||
                anchor.Value != Required(vmlLink, "Id") || root.DescendantsAndSelf().Attributes().Any(attribute =>
                    attribute != anchor && attribute.Name.Namespace == OfficeRelationships &&
                    (attribute.Value.Trim() == anchor.Value || attribute.Value.Trim() == commentsId)))
                return false;

            if (workbook.ReadWorksheetLeafPart(sheetId, commentsLink, CommentsContentType, MaxNotePartBytes, out var comments)
                is not { } commentsPath || workbook.ReadWorksheetLeafPart(sheetId, vmlLink, VmlContentType, MaxNotePartBytes,
                    out var drawing) is not { } vmlPath ||
                ReadNoteShapes(drawing!.Root, sheetId, out var generatedDrawing) is not { } shapes ||
                ReadPlainNotes(comments!.Root, shapes, out var generatedComments) is not { } notes)
                return false;

            parts = new(link, commentsLink, vmlLink, commentsPath, vmlPath, comments, drawing, notes,
                generatedDrawing && generatedComments && PlainDocument(comments) && PlainDocument(drawing) &&
                PlainDocument(relationships!));
            return true;
        }
        catch (Exception error) when (error is InvalidDataException or IOException or XmlException or ArgumentException or
            InvalidOperationException or FormatException or OverflowException or NotSupportedException or OpenXmlPackageException)
        {
            return false;
        }
    }

    private static bool IsIndependentNoteWorksheetDrawing(ExcelPackage workbook, uint sheetId, XElement root,
        XElement link, XElement relationship)
    {
        if (link.HasElements || !PlainMarkup(link, NoteDrawingId) || link.Attribute(NoteDrawingId) is not { } id ||
            id.Value != Required(relationship, "Id") || (string?)relationship.Attribute("TargetMode") == "External" ||
            root.DescendantsAndSelf().Attributes().Any(attribute => attribute != id &&
                attribute.Name.Namespace == OfficeRelationships && attribute.Value.Trim() == id.Value) ||
            workbook.TypedWorkbook() is not { } book || workbook.TypedWorksheet(book, sheetId) is not { } sheet ||
            !sheet.TryGetPartById(id.Value, out var related) || related is not DrawingsPart drawing ||
            sheet.Parts.Count(pair => pair.OpenXmlPart is DrawingsPart) != 1 ||
            drawing.GetParentParts().Take(2).Count() != 1)
            return false;

        // Note edits preserve the DrawingML part and its children without interpreting the drawing objects.
        using var reader = OpenPartReader(drawing, BrowserWorkbookCharts.MaxDrawingPartBytes);
        if (!reader.IsStartElement("wsDr", SpreadsheetDrawingNamespace))
            return false;
        reader.Skip();
        return reader.MoveToContent() == XmlNodeType.None;
    }

    private static Dictionary<CellAddress, WorksheetNote>? ReadPlainNotes(XElement? root,
        Dictionary<CellAddress, XElement> shapes, out bool generated)
    {
        generated = false;
        if (root?.Name != S + "comments" || !PlainMarkup(root) ||
            root.Elements().Take(3).ToArray() is not [var authors, var list] ||
            authors.Name != S + "authors" || !PlainMarkup(authors) ||
            list.Name != S + "commentList" || !PlainMarkup(list))
            return null;

        var authorEntries = authors.Elements().Take(MaxNotesPerSheet + 1).ToArray();
        if (authorEntries.Length is 0 or > MaxNotesPerSheet || authorEntries.Any(author =>
                author.Name != S + "author" || !PlainLeafText(author, allowSpace: false)))
            return null;

        var notes = new Dictionary<CellAddress, WorksheetNote>();
        var characters = 0;
        foreach (var comment in list.Elements())
        {
            if (notes.Count >= MaxNotesPerSheet || comment.Name != S + "comment" ||
                !PlainMarkup(comment, "ref", "authorId") ||
                !TryNoteAddress((string?)comment.Attribute("ref"), out var address) ||
                !int.TryParse((string?)comment.Attribute("authorId"), NumberStyles.None, CultureInfo.InvariantCulture, out var author) ||
                author >= authorEntries.Length || comment.Elements().Take(2).ToArray() is not [var body] ||
                body.Name != S + "text" || !PlainMarkup(body) || body.Elements().Take(2).ToArray() is not [var text] ||
                text.Name != S + "t" || !PlainLeafText(text, allowSpace: true) || text.Value.Length > MaxNoteLength * 7 ||
                !shapes.TryGetValue(address, out var shape))
                return null;

            var plain = DecodeString(text.Value);
            if (!IsPlainNoteText(plain) || !notes.TryAdd(address, new WorksheetNote(plain, comment, shape)) ||
                (characters += plain.Length) > MaxNoteCharactersPerSheet)
                return null;
        }

        if (notes.Count == 0 || notes.Count != shapes.Count)
            return null;
        generated = authorEntries is [var entry] && entry.Value == NoteAuthor;
        return notes;
    }

    private static Dictionary<CellAddress, XElement>? ReadNoteShapes(XElement? root, uint sheetId, out bool generated)
    {
        generated = false;
        if (root?.Name != "xml" || !PlainMarkup(root))
            return null;
        var layout = root.Elements(VmlOffice + "shapelayout").SingleOrDefault();
        var shapeType = root.Elements(Vml + "shapetype").SingleOrDefault();
        var typeId = (string?)shapeType?.Attribute("id");
        if (typeId != "_x0000_t202" ||
            (string?)shapeType?.Attribute(VmlOffice + "spt") != "202" ||
            shapeType!.Elements().Any(child => child.HasElements || child.Name != Vml + "stroke" && child.Name != Vml + "path") ||
            layout?.Elements().Any(child => child.HasElements || child.Name != VmlOffice + "idmap") == true ||
            root.DescendantsAndSelf().Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                (attribute.Name.Namespace == OfficeRelationships || attribute.Name.LocalName is "relid" or "src" or "href")) ||
            root.Elements().Any(child => child != layout && child != shapeType && child.Name != Vml + "shape"))
            return null;

        var template = HasNoteShapeBlock(sheetId) ? NewNoteDrawing(sheetId).Root! : null;
        generated = template is not null && XNode.DeepEquals(layout, template.Element(VmlOffice + "shapelayout")) &&
            XNode.DeepEquals(shapeType, template.Element(Vml + "shapetype"));
        var ids = new HashSet<string>(StringComparer.Ordinal);
        var shapes = new Dictionary<CellAddress, XElement>();
        foreach (var shape in root.Elements(Vml + "shape"))
        {
            var data = shape.Elements(VmlExcel + "ClientData").SingleOrDefault();
            if (shapes.Count >= MaxNotesPerSheet || (string?)shape.Attribute("type") != "#" + typeId ||
                (string?)shape.Attribute("id") is not { Length: > 0 and <= 128 } id || !ids.Add(id) ||
                (string?)data?.Attribute("ObjectType") != "Note" ||
                !IsPlainVmlNoteShape(shape, data!) ||
                !TryNoteCoordinate(data!, "Row", CellAddress.LastRow, out var row) ||
                !TryNoteCoordinate(data!, "Column", CellAddress.LastColumn, out var column))
                return null;

            var address = new CellAddress(row, column);
            if (!shapes.TryAdd(address, shape))
                return null;
            var idBase = (long)sheetId * 1024;
            generated = generated && id.StartsWith("_x0000_s", StringComparison.Ordinal) &&
                int.TryParse(id.AsSpan(8), NumberStyles.None, CultureInfo.InvariantCulture, out var number) &&
                number > idBase && number <= idBase + MaxNotesPerSheet && XNode.DeepEquals(shape, NewNoteShape(address, number));
        }
        return shapes;
    }

    private static bool IsPlainVmlNoteShape(XElement shape, XElement data)
    {
        if (shape.Nodes().Any(node => node is not XElement && !IsMarkupSpace(node)))
            return false;
        foreach (var child in shape.Elements())
        {
            if (child == data)
            {
                if (!PlainMarkup(data, "ObjectType") || data.Elements().Any(value =>
                    value.Name.Namespace != VmlExcel || value.Name.LocalName is not
                        ("MoveWithCells" or "SizeWithCells" or "Anchor" or "AutoFill" or "Row" or "Column" or
                         "Visible" or "Locked" or "TextHAlign" or "TextVAlign") ||
                    !PlainLeafText(value, allowSpace: false)))
                    return false;
            }
            else if (child.Name == Vml + "textbox")
            {
                if (child.Elements().Take(2).ToArray() is not [var div] ||
                    div.Name != "div" || div.HasElements || div.Nodes().Any(node => !IsMarkupSpace(node)))
                    return false;
            }
            else if (child.Nodes().Any(node => !IsMarkupSpace(node)) || child.Name.Namespace != Vml ||
                child.Name.LocalName is not ("fill" or "shadow" or "path" or "stroke"))
                return false;
        }
        return true;
    }

    private static bool TryNoteAddress(string? text, out CellAddress address)
    {
        address = default;
        if (text is not { Length: >= 2 and <= 10 })
            return false;
        address = CellAddress.Parse(text);
        return text.Equals(address.ToString(), StringComparison.Ordinal);
    }

    private static bool TryNoteCoordinate(XElement data, string name, int maximum, out int oneBased)
    {
        oneBased = 0;
        var element = data.Elements(VmlExcel + name).SingleOrDefault();
        if (element is null || !PlainLeafText(element, allowSpace: false) ||
            !int.TryParse(element.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var zeroBased) ||
            zeroBased >= maximum)
            return false;
        oneBased = zeroBased + 1;
        return true;
    }

    private static bool IsPlainNoteText(string? text)
    {
        if (text is not { Length: > 0 and <= MaxNoteLength } || string.IsNullOrWhiteSpace(text) ||
            text.Any(character => char.IsControl(character) && character is not ('\n' or '\r' or '\t')))
            return false;
        try
        {
            XmlConvert.VerifyXmlChars(text);
            return true;
        }
        catch (XmlException)
        {
            return false;
        }
    }

    private static bool SupportsNoteDimensions(XElement root, ExcelWorksheet worksheet) =>
        !IsTrue(root.Element(S + "sheetFormatPr")?.Attribute("zeroHeight")) &&
        worksheet.DefaultRowHeight != 0 && worksheet.DefaultColumnWidth != 0;

    private static bool IsVisibleNoteCell(ExcelWorksheet worksheet, CellAddress address)
    {
        if (worksheet.RowDimensions(address.Row).Any(row => row.Index == address.Row && (row.Hidden || row.Height == 0)))
            return false;
        var column = worksheet.ColumnDimensions().LastOrDefault(column => address.Column >= column.Min && address.Column <= column.Max);
        return !column.Hidden && column.Width != 0;
    }

    private static bool IsMergedNoteInterior(ExcelWorksheet worksheet, CellAddress address) =>
        worksheet.MergedRanges.Any(range => range.Contains(address) && range.Start != address);

    private static bool PlainMarkup(XElement element, params XName[] attributes) =>
        ExcelPlainTable.HasOnlyAttributes(element, attributes) &&
        element.Nodes().All(node => node is XElement || IsMarkupSpace(node));

    private static bool PlainLeafText(XElement element, bool allowSpace) =>
        ExcelPlainTable.HasOnlyAttributes(element, allowSpace ? [XNamespace.Xml + "space"] : []) &&
        element.Nodes().All(node => node is XText) &&
        (string?)element.Attribute(XNamespace.Xml + "space") is null or "preserve" or "default";

    private static bool IsMarkupSpace(XNode node) => node is XText text && string.IsNullOrWhiteSpace(text.Value);

    private static bool PlainDocument(XDocument document) =>
        document.Nodes().All(node => node == document.Root || IsMarkupSpace(node));

    private static bool HasNoteShapeBlock(uint sheetId) => sheetId <= (int.MaxValue - MaxNotesPerSheet) / 1024;

    private static XElement NewNoteText(string text) => new(S + "text", new XElement(S + "t",
        new XAttribute(XNamespace.Xml + "space", "preserve"), EncodeString(text)));

    private static string NoteShapeId(int id) => "_x0000_s" + id.ToString(CultureInfo.InvariantCulture);

    private static XDocument NewNoteDrawing(uint sheetId) => new(new XElement("xml",
        new XAttribute(XNamespace.Xmlns + "v", Vml.NamespaceName),
        new XAttribute(XNamespace.Xmlns + "o", VmlOffice.NamespaceName),
        new XAttribute(XNamespace.Xmlns + "x", VmlExcel.NamespaceName),
        new XElement(VmlOffice + "shapelayout", new XAttribute(Vml + "ext", "edit"),
            new XElement(VmlOffice + "idmap", new XAttribute(Vml + "ext", "edit"), new XAttribute("data", sheetId))),
        new XElement(Vml + "shapetype", new XAttribute("id", "_x0000_t202"), new XAttribute("coordsize", "21600,21600"),
            new XAttribute(VmlOffice + "spt", "202"), new XAttribute("path", "m,l,21600r21600,l21600,xe"),
            new XElement(Vml + "stroke", new XAttribute("joinstyle", "miter")),
            new XElement(Vml + "path", new XAttribute("gradientshapeok", "t"),
                new XAttribute(VmlOffice + "connecttype", "rect")))));

    private static XElement NewNoteShape(CellAddress address, int id)
    {
        // VML anchors use zero-based column/row indices and pixel offsets.
        var left = Math.Min(address.Column, CellAddress.LastColumn - 3);
        var top = Math.Clamp(address.Row - 2, 0, CellAddress.LastRow - 5);
        var anchor = FormattableString.Invariant($"{left}, 15, {top}, 2, {left + 2}, 31, {top + 4}, 1");
        return new XElement(Vml + "shape", new XAttribute("id", NoteShapeId(id)), new XAttribute("type", "#_x0000_t202"),
            new XAttribute("style", "position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:1;visibility:hidden"),
            new XAttribute("fillcolor", "#ffffe1"), new XAttribute(VmlOffice + "insetmode", "auto"),
            new XElement(Vml + "fill", new XAttribute("color2", "#ffffe1")),
            new XElement(Vml + "shadow", new XAttribute("on", "t"), new XAttribute("color", "black"),
                new XAttribute("obscured", "t")),
            new XElement(Vml + "path", new XAttribute(VmlOffice + "connecttype", "none")),
            new XElement(Vml + "textbox", new XAttribute("style", "mso-direction-alt:auto"),
                new XElement("div", new XAttribute("style", "text-align:left"))),
            new XElement(VmlExcel + "ClientData", new XAttribute("ObjectType", "Note"),
                new XElement(VmlExcel + "MoveWithCells"), new XElement(VmlExcel + "SizeWithCells"),
                new XElement(VmlExcel + "Anchor", anchor), new XElement(VmlExcel + "AutoFill", "False"),
                new XElement(VmlExcel + "Row", address.Row - 1), new XElement(VmlExcel + "Column", address.Column - 1)));
    }

    private static InvalidDataException UnsupportedNotes() =>
        InputError("Open this worksheet in Excel to change its cell notes, or choose a visible cell on a supported worksheet.");
}
