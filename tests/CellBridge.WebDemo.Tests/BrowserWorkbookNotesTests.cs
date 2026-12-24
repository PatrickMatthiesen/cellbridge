using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookNotesTests
{
    private static readonly XNamespace Vml = "urn:schemas-microsoft-com:vml";
    private static readonly XNamespace VmlExcel = "urn:schemas-microsoft-com:office:excel";
    private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    [Fact]
    public void WritesPlainNativeNotesAndRemovesThePartsAfterTheLastNote()
    {
        const string text = " =42 <tag>& _x0041_\r\nNext\tline 😀 ";
        using var source = CreateWorkbook();
        var original = Project(source);
        Assert.True(original.CanEditNotes);
        Assert.Null(original.Notes);

        using var first = Edit(source, "setNote", "a1", text);
        using var added = Edit(first, "setNote", "B4", "A note on a blank cell");
        Assert.Equal(text, Project(added).Notes!["A1"]);
        Assert.Equal("A note on a blank cell", Project(added).Notes!["B4"]);
        Assert.True(Project(added).CanEditNotes);
        Assert.False(Project(added).ReadOnly);

        using (var document = Open(added))
        {
            var sheet = GetSheet(document);
            var comments = sheet.WorksheetCommentsPart!.Comments!;
            Assert.Equal("CellBridge", Assert.Single(comments.GetFirstChild<Authors>()!.Elements<Author>()).Text);
            var notes = comments.GetFirstChild<CommentList>()!.Elements<Comment>().ToArray();
            Assert.Equal(new[] { "A1", "B4" }, notes.Select(note => note.Reference!.Value));
            Assert.All(notes, note =>
            {
                Assert.Equal(0U, note.AuthorId!.Value);
                Assert.Single(note.GetFirstChild<CommentText>()!.Elements<Text>());
            });
            var legacy = sheet.Worksheet!.GetFirstChild<LegacyDrawing>()!;
            var drawing = Assert.IsType<VmlDrawingPart>(sheet.GetPartById(legacy.Id!.Value!));
            using var contents = drawing.GetStream();
            var shapes = XDocument.Load(contents).Root!.Elements(Vml + "shape").ToArray();
            Assert.Equal(2, shapes.Length);
            Assert.Equal(("0", "0"), ShapeCell(shapes[0]));
            Assert.Equal(("3", "1"), ShapeCell(shapes[1]));
            Assert.All(shapes, shape =>
            {
                var clientData = shape.Element(VmlExcel + "ClientData")!;
                Assert.Equal("Note", (string?)clientData.Attribute("ObjectType"));
                Assert.Equal(8, clientData.Element(VmlExcel + "Anchor")!.Value.Split(',').Length);
            });
            Assert.Empty(new OpenXmlValidator().Validate(document));
        }

        using var changed = Edit(added, "setNote", "A1", "Revised");
        Assert.Equal("Revised", Project(changed).Notes!["A1"]);
        Assert.Equal("A note on a blank cell", Project(changed).Notes!["B4"]);
        using var removedOne = Edit(changed, "removeNote", "A1");
        Assert.Equal("B4", Assert.Single(Project(removedOne).Notes!).Key);
        using var removedBoth = Edit(removedOne, "removeNote", "B4");
        Assert.Null(Project(removedBoth).Notes);
        Assert.True(Project(removedBoth).CanEditNotes);
        using (var document = Open(removedBoth))
        {
            Assert.Null(GetSheet(document).WorksheetCommentsPart);
            Assert.Null(GetSheet(document).Worksheet!.GetFirstChild<LegacyDrawing>());
            Assert.Empty(GetSheet(document).VmlDrawingParts);
            Assert.Empty(new OpenXmlValidator().Validate(document));
        }
        using var originalZip = new ZipArchive(source, ZipArchiveMode.Read, leaveOpen: true);
        using var removedZip = new ZipArchive(removedBoth, ZipArchiveMode.Read, leaveOpen: true);
        Assert.Equal(originalZip.Entries.Select(entry => entry.FullName).Order(),
            removedZip.Entries.Select(entry => entry.FullName).Order());
    }

    [Fact]
    public void ValueEditsAndWorksheetRenamesPreserveNotesAndShiftsMoveBothAnchors()
    {
        using var source = CreateWorkbook(twoSheets: true);
        using var upper = Edit(source, "setNote", "A1", "Upper");
        using var lower = Edit(upper, "setNote", "B3", "Lower");
        using var other = Edit(lower, "setNote", "B3", "Other sheet", "Other");
        other.Position = 0;
        using var value = BrowserWorkbook.Apply(other, [new("Main", "A1", "Changed")]);
        using var renamed = Edit(value, "renameSheet", "A1", "Renamed");
        using var row = Edit(renamed, "insertRow", "A2", sheet: "Renamed");
        using var column = Edit(row, "insertColumn", "A1", sheet: "Renamed");

        Assert.Equal("Changed", Assert.Single(Project(column, "Renamed").Cells, cell => cell.Address == "B1").Value);
        Assert.Equal("Upper", Project(column, "Renamed").Notes!["B1"]);
        Assert.Equal("Lower", Project(column, "Renamed").Notes!["C4"]);
        Assert.Equal("Other sheet", Project(column, "Other").Notes!["B3"]);
        using (var document = Open(column))
        {
            using var contents = Assert.Single(GetSheet(document, "Renamed").VmlDrawingParts).GetStream();
            var shapes = XDocument.Load(contents).Root!.Elements(Vml + "shape").ToArray();
            Assert.Equal(("0", "1"), ShapeCell(shapes[0]));
            Assert.Equal(("3", "2"), ShapeCell(shapes[1]));
        }

        using var deleted = Edit(column, "deleteRow", "A4", sheet: "Renamed");
        Assert.Equal("Upper", Assert.Single(Project(deleted, "Renamed").Notes!).Value);
        using var deletedLast = Edit(deleted, "deleteColumn", "B1", sheet: "Renamed");
        Assert.Null(Project(deletedLast, "Renamed").Notes);
        Assert.Equal("Other sheet", Project(deletedLast, "Other").Notes!["B3"]);
        using var reopened = Open(deletedLast);
        Assert.Null(GetSheet(reopened, "Renamed").WorksheetCommentsPart);
        Assert.Empty(GetSheet(reopened, "Renamed").VmlDrawingParts);
    }

    [Fact]
    public void RemovingNotesKeepsOtherWorksheetRelationships()
    {
        const string url = "https://example.test/keep";
        using var source = CreateWorkbook();
        using var linked = Edit(source, "setHyperlink", "A1", url);
        using var noted = Edit(linked, "setNote", "A1", "The cell also has a link");
        using var removed = Edit(noted, "removeNote", "A1");
        var projection = Project(removed);
        Assert.Null(projection.Notes);
        Assert.Equal(url, Assert.Single(projection.Links!).Value);
        using var document = Open(removed);
        Assert.Equal(url, Assert.Single(GetSheet(document).HyperlinkRelationships).Uri.OriginalString);
        Assert.Empty(new OpenXmlValidator().Validate(document));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void NotesAndNativeChartsRoundTripInEitherInsertionOrder(bool noteFirst)
    {
        using var source = CreateWorkbook();
        using var chartData = BrowserWorkbook.Apply(source,
            [new("Main", "B1", "Sales"), new("Main", "A2", "Jan"), new("Main", "B2", "5")]);
        using var first = noteFirst ? Edit(chartData, "setNote", "C1", "Chart note") : AddChart(chartData);
        using var combined = noteFirst ? AddChart(first) : Edit(first, "setNote", "C1", "Chart note");
        var projection = Project(combined);
        Assert.True(projection.CanEditNotes);
        Assert.Equal("Chart note", projection.Notes!["C1"]);
        Assert.Equal("Sales", Assert.Single(projection.Charts!).Title);
        using (var document = Open(combined))
        {
            var sheet = GetSheet(document);
            Assert.Single(sheet.DrawingsPart!.ChartParts);
            Assert.Single(sheet.VmlDrawingParts);
            Assert.Empty(new OpenXmlValidator().Validate(document));
        }
        Assert.Throws<InvalidDataException>(() => Edit(combined, "insertRow", "A3"));

        using var edited = Edit(combined, "setNote", "C1", "Updated note");
        using var moved = Edit(edited, "positionChart", "E5:H9", "Sales");
        Assert.Equal("Updated note", Project(moved).Notes!["C1"]);
        var movedChart = Assert.Single(Project(moved).Charts!);
        Assert.Equal(new(4, 4, 0, 0), movedChart.Start);

        using var noChart = Edit(moved, "deleteChart", "", "Sales");
        var withoutChart = Project(noChart);
        Assert.Null(withoutChart.Charts);
        Assert.True(withoutChart.CanEditNotes);
        Assert.Equal("Updated note", withoutChart.Notes!["C1"]);
        using (var document = Open(noChart))
            Assert.Empty(new OpenXmlValidator().Validate(document));

        using var noNote = Edit(moved, "removeNote", "C1");
        var withoutNote = Project(noNote);
        Assert.Null(withoutNote.Notes);
        Assert.True(withoutNote.CanEditNotes);
        var remainingChart = Assert.Single(withoutNote.Charts!);
        Assert.Equal(movedChart.Start, remainingChart.Start);
        Assert.Equal(new double?[] { 5 }, Assert.Single(remainingChart.Series).Values);
        using var beforeRemoval = Open(moved);
        var previousDrawing = GetSheet(beforeRemoval).DrawingsPart!;
        using var reopened = Open(noNote);
        var reopenedSheet = GetSheet(reopened);
        var reopenedDrawing = reopenedSheet.DrawingsPart!;
        Assert.Equal(PartBytes(previousDrawing), PartBytes(reopenedDrawing));
        Assert.Equal(PartBytes(Assert.Single(previousDrawing.ChartParts)),
            PartBytes(Assert.Single(reopenedDrawing.ChartParts)));
        Assert.Null(reopenedSheet.WorksheetCommentsPart);
        Assert.Empty(reopenedSheet.VmlDrawingParts);
        Assert.Empty(new OpenXmlValidator().Validate(reopened));

        static MemoryStream AddChart(MemoryStream stream)
        {
            stream.Position = 0;
            return BrowserWorkbook.Author(stream, new("addChart", "Main", "A1:B2", Name: "Sales", Type: "column"));
        }

        static byte[] PartBytes(OpenXmlPart part)
        {
            using var contents = part.GetStream();
            using var bytes = new MemoryStream();
            contents.CopyTo(bytes);
            return bytes.ToArray();
        }
    }

    [Fact]
    public void MergeRejectsCoveringAShiftedBlankCellNoteAndAllowsItAtTheAnchor()
    {
        using var source = CreateWorkbook();
        using var noted = Edit(source, "setNote", "B2", "Keep this note");
        using var shifted = Edit(noted, "insertRow", "A2");
        var before = shifted.ToArray();
        var error = Assert.Throws<InvalidDataException>(() => Edit(shifted, "merge", "A3:B3"));
        Assert.Contains("notes in the other selected cells", error.Message);
        Assert.Equal(before, shifted.ToArray());
        var afterRejection = Project(shifted);
        Assert.Empty(afterRejection.Layout.Merges);
        Assert.Equal("Keep this note", afterRejection.Notes!["B3"]);
        Assert.DoesNotContain(afterRejection.Cells, cell => cell.Address == "B3");

        using var merged = Edit(shifted, "merge", "B3:C3");
        Assert.Single(Project(merged).Layout.Merges);
        Assert.Equal("Keep this note", Project(merged).Notes!["B3"]);
        using (var document = Open(merged))
        {
            var sheet = GetSheet(document);
            Assert.Equal("B3:C3", Assert.Single(sheet.Worksheet!.Descendants<MergeCell>()).Reference!.Value);
            var note = Assert.Single(sheet.WorksheetCommentsPart!.Comments!.Descendants<Comment>());
            Assert.Equal("B3", note.Reference!.Value);
            Assert.Empty(new OpenXmlValidator().Validate(document));
        }

        using var split = Edit(merged, "split", "B3:C3");
        Assert.Empty(Project(split).Layout.Merges);
        Assert.Equal("Keep this note", Project(split).Notes!["B3"]);
        using var reopened = Open(split);
        Assert.Empty(new OpenXmlValidator().Validate(reopened));
    }

    [Fact]
    public void ProjectsImportedPlainTextWithDifferentNoteShapeFormatting()
    {
        using var source = CreateWorkbook();
        using var noted = Edit(source, "setNote", "A1", "Plain text");
        using var imported = new MemoryStream();
        noted.WriteTo(imported);
        imported.Position = 0;
        using (var zip = new ZipArchive(imported, ZipArchiveMode.Update, leaveOpen: true))
        {
            var vml = Assert.Single(zip.Entries, entry => entry.FullName.EndsWith(".vml", StringComparison.Ordinal));
            ChangePart(vml, root => Assert.Single(root.Elements(Vml + "shape")).SetAttributeValue("fillcolor", "#fff2cc"));
        }
        var projection = Project(imported);
        Assert.Equal("Plain text", Assert.Single(projection.Notes!).Value);
        Assert.False(projection.CanEditNotes);
        Assert.Throws<InvalidDataException>(() => Edit(imported, "setNote", "A1", "Revised"));
    }

    [Theory]
    [InlineData("worksheet")]
    [InlineData("workbook")]
    [InlineData("hiddenSheet")]
    [InlineData("hiddenRow")]
    [InlineData("hiddenColumn")]
    public void KeepsProtectedAndHiddenNotesOutOfTheProjection(string restriction)
    {
        var target = restriction == "hiddenSheet" ? "Other" : "Main";
        using var source = CreateWorkbook(twoSheets: true);
        using var noted = Edit(source, "setNote", "A1", "Private note", target);
        using var protectedFile = Amend(noted, document =>
        {
            var part = GetSheet(document, target);
            switch (restriction)
            {
                case "worksheet":
                    part.Worksheet!.AddChild(new SheetProtection { Sheet = true });
                    break;
                case "workbook":
                    document.WorkbookPart!.Workbook!.AddChild(new WorkbookProtection { LockStructure = true });
                    break;
                case "hiddenSheet":
                    Assert.Single(document.WorkbookPart!.Workbook!.Sheets!.Elements<Sheet>(),
                        sheet => sheet.Name!.Value == target).State = SheetStateValues.VeryHidden;
                    break;
                case "hiddenRow":
                    Assert.Single(part.Worksheet!.Descendants<Row>()).Hidden = true;
                    break;
                case "hiddenColumn":
                    part.Worksheet!.AddChild(new Columns(new Column
                    {
                        Min = 1U, Max = 1U, Hidden = true, Width = 12, CustomWidth = true
                    }));
                    break;
            }
        });

        Assert.Null(Project(protectedFile).Notes);
        if (restriction is "worksheet" or "workbook")
            Assert.False(Project(protectedFile).CanEditNotes);
        if (restriction == "hiddenSheet")
        {
            protectedFile.Position = 0;
            Assert.Single(BrowserWorkbook.Read(protectedFile));
        }
        Assert.Throws<InvalidDataException>(() => Edit(protectedFile, "setNote", "A1", "New", target));
        Assert.Throws<InvalidDataException>(() => Edit(protectedFile, "removeNote", "A1", sheet: target));
    }

    [Theory]
    [InlineData("richText")]
    [InlineData("mixedVML")]
    [InlineData("invalidRelationship")]
    [InlineData("sharedPart")]
    [InlineData("orphanedDrawingRelationship")]
    [InlineData("threadedComment")]
    public void LeavesUnsupportedNotePartsUntouchedAndTheWorkbookReadable(string kind)
    {
        using var source = CreateWorkbook(twoSheets: true);
        using var noted = Edit(source, "setNote", "A1", "First");
        using var damaged = new MemoryStream();
        noted.WriteTo(damaged);
        damaged.Position = 0;
        using (var zip = new ZipArchive(damaged, ZipArchiveMode.Update, leaveOpen: true))
        {
            var vml = Assert.Single(zip.Entries, entry => entry.FullName.EndsWith(".vml", StringComparison.Ordinal));
            var comments = Assert.Single(zip.Entries, entry => entry.FullName.Contains("/comments-", StringComparison.Ordinal));
            var relationship = Assert.Single(zip.Entries, entry => entry.FullName.Contains("/worksheets/_rels/", StringComparison.Ordinal));
            if (kind == "richText")
                ChangePart(comments, root =>
                {
                    var sheet = root.Name.Namespace;
                    var text = Assert.Single(root.Descendants(sheet + "t"));
                    text.ReplaceWith(new XElement(sheet + "r",
                        new XElement(sheet + "rPr", new XElement(sheet + "b")), new XElement(sheet + "t", "Private")));
                });
            else if (kind == "mixedVML")
                ChangePart(vml, root => root.Add(new XElement(Vml + "shape",
                    new XElement(VmlExcel + "ClientData", new XAttribute("ObjectType", "Button")))));
            else if (kind == "invalidRelationship")
                ChangePart(relationship, root => root.Elements().Single(relation =>
                    ((string)relation.Attribute("Type")!).EndsWith("/comments", StringComparison.Ordinal))
                    .SetAttributeValue("Target", "../missing.xml"));
            else if (kind == "sharedPart")
            {
                var rootRelationships = zip.GetEntry("_rels/.rels")!;
                ChangePart(rootRelationships, root => root.Add(Relation("secondOwner", "urn:cellbridge:other",
                    "/" + comments.FullName)));
            }
            else if (kind == "orphanedDrawingRelationship")
                ChangePart(relationship, root => root.Add(Relation("chartDrawing",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing", "../drawing.xml")));
            else
                ChangePart(relationship, root => root.Add(Relation("threaded",
                    "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment", "../threaded.xml")));
        }

        var projection = Project(damaged);
        Assert.Null(projection.Notes);
        Assert.False(projection.CanEditNotes);
        Assert.Equal("Original", Assert.Single(projection.Cells, cell => cell.Address == "A1").Value);
        Assert.Throws<InvalidDataException>(() => Edit(damaged, "setNote", "B2", "Second"));
        Assert.Throws<InvalidDataException>(() => Edit(damaged, "removeNote", "A1"));
        damaged.Position = 0;
        using var changedValue = BrowserWorkbook.Apply(damaged, [new("Main", "A1", "Changed")]);
        Assert.Equal("Changed", Assert.Single(Project(changedValue).Cells, cell => cell.Address == "A1").Value);
    }

    [Theory]
    [InlineData("A1:A1", "note")]
    [InlineData("A1:B2", "note")]
    [InlineData("$A$1", "note")]
    [InlineData("A10001", "note")]
    [InlineData("A1", null)]
    [InlineData("A1", " \r\n\t ")]
    [InlineData("A1", "A\u0001B")]
    public void RejectsRangesAndUnsupportedNoteText(string range, string? text)
    {
        using var source = CreateWorkbook();
        Assert.Throws<InvalidDataException>(() => Edit(source, "setNote", range, text));
    }

    [Fact]
    public void BoundsTextAt4096Characters()
    {
        using var source = CreateWorkbook();
        var text = new string('&', 4096);
        using var added = Edit(source, "setNote", "A1", text);
        Assert.Equal(text, Project(added).Notes!["A1"]);
        Assert.Throws<InvalidDataException>(() => Edit(added, "setNote", "A1", text + "a"));
    }

    private static (string Row, string Column) ShapeCell(XElement shape)
    {
        var data = shape.Element(VmlExcel + "ClientData")!;
        return (data.Element(VmlExcel + "Row")!.Value, data.Element(VmlExcel + "Column")!.Value);
    }

    private static BrowserSheet Project(MemoryStream stream, string name = "Main")
    {
        stream.Position = 0;
        return Assert.Single(BrowserWorkbook.Read(stream), sheet => sheet.Name == name);
    }

    private static MemoryStream Edit(MemoryStream stream, string kind, string range, string? text = null,
        string sheet = "Main")
    {
        stream.Position = 0;
        return BrowserWorkbook.Author(stream, new(kind, sheet, range, Name: text));
    }

    private static SpreadsheetDocument Open(MemoryStream stream)
    {
        stream.Position = 0;
        return SpreadsheetDocument.Open(stream, false);
    }

    private static WorksheetPart GetSheet(SpreadsheetDocument document, string name = "Main")
    {
        var workbook = document.WorkbookPart!;
        var sheet = Assert.Single(workbook.Workbook!.Sheets!.Elements<Sheet>(), entry => entry.Name!.Value == name);
        return (WorksheetPart)workbook.GetPartById(sheet.Id!.Value!);
    }

    private static MemoryStream Amend(MemoryStream source, Action<SpreadsheetDocument> edit)
    {
        var updated = new MemoryStream();
        source.WriteTo(updated);
        updated.Position = 0;
        using (var document = SpreadsheetDocument.Open(updated, true))
            edit(document);
        return updated;
    }

    private static void ChangePart(ZipArchiveEntry entry, Action<XElement> change)
    {
        using var stream = entry.Open();
        var document = XDocument.Load(stream);
        change(document.Root!);
        stream.Position = 0;
        stream.SetLength(0);
        document.Save(stream);
    }

    private static XElement Relation(string id, string type, string target) =>
        new(Relationships + "Relationship", new XAttribute("Id", id),
            new XAttribute("Type", type), new XAttribute("Target", target));

    private static MemoryStream CreateWorkbook(bool twoSheets = false)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            book.Workbook = new Workbook(new Sheets());
            AddSheet("Main", 1);
            if (twoSheets)
                AddSheet("Other", 2);

            void AddSheet(string name, uint id)
            {
                var sheet = book.AddNewPart<WorksheetPart>();
                sheet.Worksheet = new Worksheet(new SheetData(new Row(new Cell
                {
                    CellReference = "A1", DataType = CellValues.InlineString,
                    InlineString = new InlineString(new Text("Original"))
                }) { RowIndex = 1U }));
                book.Workbook.Sheets!.Append(new Sheet { Name = name, SheetId = id, Id = book.GetIdOfPart(sheet) });
            }
        }

        stream.Position = 0;
        return stream;
    }
}
