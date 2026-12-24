using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookAutoFilterTests
{
    private const string DataSheet = "Buyer team's!";
    private const string DatabaseName = "_xlnm._FilterDatabase";
    private const string DataPrefix = "'Buyer team''s!'!";

    [Fact]
    public void CreatesResizesAndRemovesTheNativeFilterWhilePreservingWorkbookContent()
    {
        using var source = CreateWorkbook((book, _) => book.Workbook!.AddChild(new DefinedNames(
            Database("Summary!$A$1:$B$3", 0),
            new DefinedName(DataPrefix + "$A$1:$Z$30") { Name = "_xlnm.Print_Area", LocalSheetId = 2U },
            new DefinedName(DataPrefix + "$1:$6") { Name = "_xlnm.Print_Titles", LocalSheetId = 2U },
            new DefinedName(DataPrefix + "$B$7") { Name = "CurrentValue", Comment = "Keep this metadata" })));
        using var withChart = BrowserWorkbook.Author(source, new("addChart", DataSheet, "A6:B8", Type: "column"));
        var originalLayout = Layout(withChart);
        Assert.Null(originalLayout.AutoFilter);
        Assert.True(originalLayout.CanEditAutoFilter);

        using var created = Edit(withChart, "setAutoFilter", "$a$6:$z$30");
        AssertFilter(created, "A6:Z30", DataPrefix + "$A$6:$Z$30", new(6, 1, 30, 26));
        AssertRejected(created, "removeAutoFilter", "A6:Z29");

        using var resized = Edit(created, "setAutoFilter", "B6:Z25");
        AssertFilter(resized, "B6:Z25", DataPrefix + "$B$6:$Z$25", new(6, 2, 25, 26));
        using var removed = Edit(resized, "removeAutoFilter", "b6:z25");
        var removedLayout = Layout(removed);
        Assert.Null(removedLayout.AutoFilter);
        Assert.True(removedLayout.CanEditAutoFilter);
        Assert.DoesNotContain("\"autoFilter\"", JsonSerializer.Serialize(removedLayout, JsonSerializerOptions.Web));

        using var before = Open(withChart);
        var originalBook = before.WorkbookPart!;
        var originalSheet = Worksheet(originalBook, DataSheet);
        foreach (var edited in new[] { created, resized, removed })
        {
            using var after = Open(edited);
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(after)
                .Select(error => $"{error.Path?.XPath}: {error.Description}"));
            var book = after.WorkbookPart!;
            var sheet = Worksheet(book, DataSheet);
            Assert.Equal(OtherNames(originalBook), OtherNames(book));
            Assert.Equal(Worksheet(originalBook, "Summary").Worksheet!.OuterXml, Worksheet(book, "Summary").Worksheet!.OuterXml);
            Assert.Equal(originalSheet.Worksheet!.GetFirstChild<SheetData>()!.OuterXml,
                sheet.Worksheet!.GetFirstChild<SheetData>()!.OuterXml);
            Assert.Equal(originalSheet.Worksheet!.GetFirstChild<DataValidations>()!.OuterXml,
                sheet.Worksheet!.GetFirstChild<DataValidations>()!.OuterXml);
            Assert.Equal(ReadPart(originalSheet.DrawingsPart!), ReadPart(sheet.DrawingsPart!));
            Assert.Equal(ReadPart(Assert.Single(originalSheet.DrawingsPart!.ChartParts)),
                ReadPart(Assert.Single(sheet.DrawingsPart!.ChartParts)));
        }
        using var reopened = Open(removed);
        Assert.Null(Worksheet(reopened.WorkbookPart!, DataSheet).Worksheet!.GetFirstChild<AutoFilter>());
        Assert.DoesNotContain(reopened.WorkbookPart!.Workbook!.DefinedNames!.Elements<DefinedName>(),
            name => name.Name?.Value == DatabaseName && name.LocalSheetId?.Value == 2U);
    }

    [Fact]
    public void ProjectsTheEightImportedSaltwakeRangeShapes()
    {
        var filteredSheets = new (string Name, string Range, string DatabaseReference, BrowserReadOnlyRange Projection)[]
        {
            ("Orders", "A6:Z30", "$A$6:$Z$30", new(6, 1, 30, 26)),
            ("Markets", "A6:H30", "$A$6:$H$30", new(6, 1, 30, 8)),
            ("Materials", "A6:O30", "$A$6:$O$30", new(6, 1, 30, 15)),
            ("Quotes", "A6:H30", "$A$6:$H$30", new(6, 1, 30, 8)),
            ("Components", "A6:S22", "$A$6:$S$22", new(6, 1, 22, 19)),
            ("Stations", "A6:P10", "$A$6:$P$10", new(6, 1, 10, 16)),
            ("Product recipes", "A6:I126", "$A$6:$I$126", new(6, 1, 126, 9)),
            ("Component recipes", "A6:I57", "$A$6:$I$57", new(6, 1, 57, 9))
        };
        using var source = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(source, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            book.Workbook = new Workbook(new Sheets());
            AddSheet(book, "Overview", 1);
            var names = new DefinedNames();
            book.Workbook.AddChild(names);
            for (var index = 0; index < filteredSheets.Length; index++)
            {
                var (name, range, reference, _) = filteredSheets[index];
                var sheet = AddSheet(book, name, (uint)index + 2);
                sheet.Worksheet!.AddChild(new AutoFilter { Reference = range });
                var qualifier = name.Contains(' ') ? $"'{name}'" : name;
                names.Append(Database($"{qualifier}!{reference}", (uint)index + 1));
            }
        }

        source.Position = 0;
        var sheets = BrowserWorkbook.Read(source);
        Assert.Null(sheets[0].Layout.AutoFilter);
        foreach (var (name, _, _, projection) in filteredSheets)
        {
            var layout = sheets.Single(sheet => sheet.Name == name).Layout;
            Assert.Equal(projection, layout.AutoFilter);
            Assert.True(layout.CanEditAutoFilter);
        }
    }

    [Fact]
    public void RepairsAStaleLocalDatabaseNameAndCanRemoveAFilterImportedWithoutOne()
    {
        using var stale = CreateWorkbook((book, _) =>
            book.Workbook!.AddChild(new DefinedNames(Database(DataPrefix + "$A$3:$C$10", 2))));
        using var repaired = Edit(stale, "setAutoFilter", "A6:B8");
        AssertFilter(repaired, "A6:B8", DataPrefix + "$A$6:$B$8", new(6, 1, 8, 2));
        using var removed = Edit(repaired, "removeAutoFilter", "A6:B8");
        using var document = Open(removed);
        Assert.Null(document.WorkbookPart!.Workbook!.DefinedNames);

        using var nameless = CreateWorkbook((_, sheet) => sheet.AddChild(new AutoFilter { Reference = "A6:B8" }));
        using var removedNameless = Edit(nameless, "removeAutoFilter", "A6:B8");
        Assert.Null(Layout(removedNameless).AutoFilter);
    }

    [Fact]
    public void SavesCombinesReplacesAndClearsNativeValueFilters()
    {
        const string range = "B6:C11";
        using var source = CreateFilterData();
        Assert.True(Layout(source).CanEditAutoFilterCriteria);
        var request = JsonSerializer.Deserialize<BrowserWorkbookEdit>(
            """{"kind":"setAutoFilterCriteria","sheet":"Buyer team's!","range":"B6:C11","filter":{"column":2,"values":["Open"],"includeBlanks":false}}""",
            JsonSerializerOptions.Web)!;
        source.Position = 0;
        using var first = BrowserWorkbook.Author(source, request);
        AssertSavedCriteria(first, [8, 10, 11, 12], new BrowserAutoFilterCriterion(2, ["Open"], false));
        AssertRejected(first, "setAutoFilter", "B6:C12");
        AssertRejected(first, "removeAutoFilter", range);
        AssertRejected(first, "rowHeight", "A8", type: "unhide");
        AssertRejected(first, "insertRow", "A8");
        AssertRejected(first, "merge", "B7:C7");
        AssertRejected(first, "setAutoFilterCriteria", "B6:C10", new(2, ["Open"], false));
        AssertRejected(first, "setAutoFilterCriteria", range, new(1, ["Open"], false));

        using var combined = Edit(first, "setAutoFilterCriteria", range, new(3, ["4"], false));
        AssertSavedCriteria(combined, [8, 9, 10, 11, 12], new(2, ["Open"], false), new(3, ["4"], false));
        using var replaced = Edit(combined, "setAutoFilterCriteria", range, new(2, ["Closed"], true));
        AssertSavedCriteria(replaced, [7, 9, 11, 12], new(2, ["Closed"], true), new(3, ["4"], false));
        using var clearedColumn = Edit(replaced, "clearAutoFilterCriteria", range, new(3, [], false));
        AssertSavedCriteria(clearedColumn, [7, 9, 12], new BrowserAutoFilterCriterion(2, ["Closed"], true));
        using var clearedAll = Edit(clearedColumn, "clearAutoFilterCriteria", range);
        AssertSavedCriteria(clearedAll, [12]);
        Assert.Equal(24d, Layout(clearedAll).RowHeights[7]);

        using var before = Open(source);
        using var after = Open(clearedAll);
        var original = Worksheet(before.WorkbookPart!, DataSheet).Worksheet!;
        var updated = Worksheet(after.WorkbookPart!, DataSheet).Worksheet!;
        Assert.Equal(original.GetFirstChild<DataValidations>()!.OuterXml, updated.GetFirstChild<DataValidations>()!.OuterXml);
        Assert.Equal(original.Descendants<Cell>().Select(cell => cell.OuterXml), updated.Descendants<Cell>().Select(cell => cell.OuterXml));
        Assert.Equal(Worksheet(before.WorkbookPart!, "Summary").Worksheet!.OuterXml,
            Worksheet(after.WorkbookPart!, "Summary").Worksheet!.OuterXml);
    }

    [Fact]
    public void SavedFilterUpdatesItsHiddenMaskAfterLiteralEdits()
    {
        const string range = "B6:C11";
        using var source = CreateFilterData();
        using var arrows = Edit(source, "setAutoFilter", range);
        using var filtered = Edit(arrows, "setAutoFilterCriteria", range, new(3, ["4"], true));
        AssertSavedCriteria(filtered, [9, 12], new BrowserAutoFilterCriterion(3, ["4"], true));
        filtered.Position = 0;
        Assert.False(BrowserWorkbook.Read(filtered).Single(sheet => sheet.Name == DataSheet).Cells
            .Single(cell => cell.Address == "C7").ReadOnly);
        filtered.Position = 0;
        using var changed = BrowserWorkbook.Apply(filtered,
            [new(DataSheet, "C7", "2", false), new(DataSheet, "C9", "4", false), new(DataSheet, "C11", "5", false)]);
        AssertSavedCriteria(changed, [7, 11, 12], new BrowserAutoFilterCriterion(3, ["4"], true));
        using var cleared = Edit(changed, "clearAutoFilterCriteria", range, new(3, [], false));
        AssertSavedCriteria(cleared, [12]);
        Assert.Equal(24d, Layout(cleared).RowHeights[7]);
    }

    [Theory]
    [InlineData("prehidden")]
    [InlineData("grouped")]
    [InlineData("mismatched mask")]
    public void RejectsFilteringWhenHiddenRowsCannotBeAssignedToTheFilter(string shape)
    {
        using var source = CreateFilterData(sheet =>
        {
            var row = sheet.Descendants<Row>().Single(item => item.RowIndex?.Value == 7U);
            if (shape == "grouped")
                row.OutlineLevel = 1;
            else
                row.Hidden = true;
            if (shape == "mismatched mask")
            {
                sheet.GetFirstChild<SheetProperties>()!.FilterMode = true;
                sheet.AddChild(new AutoFilter(new FilterColumn(new Filters(new Filter { Val = "Open" })) { ColumnId = 0U })
                    { Reference = "B6:C11" });
            }
        });
        AssertRejected(source, "setAutoFilterCriteria", "B6:C11", new(2, ["Open"], false));
        AssertRejected(source, "clearAutoFilterCriteria", "B6:C11");
        if (shape == "mismatched mask")
        {
            Assert.False(Layout(source).CanEditAutoFilterCriteria);
            source.Position = 0;
            Assert.True(BrowserWorkbook.Read(source).Single(sheet => sheet.Name == DataSheet).ReadOnly);
        }
    }

    [Theory]
    [InlineData("""<filters><dateGroupItem year="2026" dateTimeGrouping="year"/></filters>""")]
    [InlineData("""<dynamicFilter type="aboveAverage"/>""")]
    [InlineData("""<customFilters><customFilter operator="greaterThan" val="4"/></customFilters>""")]
    public void KeepsUnsupportedNativeCriteriaProtected(string criteria)
    {
        using var source = CreateFilterData(sheet =>
        {
            var column = new FilterColumn($"""<filterColumn xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" colId="0">{criteria}</filterColumn>""");
            sheet.AddChild(new AutoFilter(column) { Reference = "B6:C11" });
        });
        Assert.False(Layout(source).CanEditAutoFilterCriteria);
        AssertRejected(source, "clearAutoFilterCriteria", "B6:C11");
        AssertRejected(source, "setAutoFilterCriteria", "B6:C11", new(2, ["Open"], false));
    }

    [Theory]
    [InlineData("A6")]
    [InlineData("A6:Z6")]
    [InlineData("A6:Z30 A32:Z40")]
    [InlineData("A6:Z30,A32:Z40")]
    [InlineData("A06:Z30")]
    [InlineData("Z30:A6")]
    [InlineData("A:Z")]
    [InlineData("A6:DY30")]
    public void RejectsUnsupportedSelections(string range)
    {
        using var source = CreateWorkbook();
        AssertRejected(source, "setAutoFilter", range);
        AssertRejected(source, "removeAutoFilter", "A6:Z30");
    }

    [Theory]
    [InlineData("criteria")]
    [InlineData("hidden row")]
    [InlineData("hidden column")]
    [InlineData("filter mode")]
    [InlineData("sort state")]
    [InlineData("duplicate")]
    [InlineData("invalid ref")]
    [InlineData("outside grid")]
    public void PreservesUnsupportedImportedFilters(string shape)
    {
        using var source = CreateWorkbook((_, sheet) =>
        {
            var filter = new AutoFilter { Reference = "A6:Z30" };
            sheet.AddChild(filter);
            switch (shape)
            {
                case "criteria":
                    filter.Append(new FilterColumn(new Filters(new Filter { Val = "Open" })) { ColumnId = 0U });
                    break;
                case "hidden row":
                    sheet.GetFirstChild<SheetData>()!.Elements<Row>().Last().Hidden = true;
                    break;
                case "hidden column":
                    sheet.AddChild(new Columns(new Column { Min = 2U, Max = 2U, Hidden = true }));
                    break;
                case "filter mode":
                    sheet.AddChild(new SheetProperties { FilterMode = true });
                    break;
                case "sort state":
                    sheet.AddChild(new SortState { Reference = "A6:Z30" });
                    break;
                case "duplicate":
                    sheet.InsertAfter(new AutoFilter { Reference = "A6:Y30" }, filter);
                    break;
                case "invalid ref":
                    filter.Reference = "A6:Z30 A32:Z40";
                    break;
                case "outside grid":
                    filter.Reference = "A6:DY30";
                    break;
            }
        });
        var layout = Layout(source);
        Assert.False(layout.CanEditAutoFilter);
        if (shape is "duplicate" or "invalid ref" or "outside grid")
            Assert.Null(layout.AutoFilter);
        else
            Assert.Equal(new BrowserReadOnlyRange(6, 1, 30, 26), layout.AutoFilter);
        Assert.DoesNotContain("\"canEditAutoFilter\"", JsonSerializer.Serialize(layout, JsonSerializerOptions.Web));
        AssertRejected(source, "setAutoFilter", "A6:Z28");
        AssertRejected(source, "removeAutoFilter", "A6:Z30");
    }

    [Fact]
    public void RejectsAFilterOverATableOrMergeAndAllowsADisjointSelection()
    {
        using var source = CreateWorkbook((book, sheet) =>
        {
            sheet.AddChild(new MergeCells(new MergeCell { Reference = "A1:B1" }) { Count = 1U });
            var part = Worksheet(book, DataSheet);
            var table = part.AddNewPart<TableDefinitionPart>();
            table.Table = new Table(new TableColumns(new TableColumn { Id = 1U, Name = "Status" }) { Count = 1U })
                { Id = 1U, Name = "OrdersTable", DisplayName = "OrdersTable", Reference = "A6:A8" };
            sheet.AddChild(new TableParts(new TablePart { Id = part.GetIdOfPart(table) }) { Count = 1U });
        });

        AssertRejected(source, "setAutoFilter", "A6:Z30");
        AssertRejected(source, "setAutoFilter", "A1:B5");
        using var disjoint = Edit(source, "setAutoFilter", "B6:Z30");
        AssertFilter(disjoint, "B6:Z30", DataPrefix + "$B$6:$Z$30", new(6, 2, 30, 26));
    }

    [Theory]
    [InlineData("global")]
    [InlineData("duplicate")]
    [InlineData("wrong sheet")]
    [InlineData("visible")]
    [InlineData("invalid scope")]
    [InlineData("union")]
    public void RejectsAnAmbiguousOrUnsupportedFilterDatabaseName(string shape)
    {
        using var source = CreateWorkbook((book, sheet) =>
        {
            sheet.AddChild(new AutoFilter { Reference = "A6:Z30" });
            var name = Database(DataPrefix + "$A$6:$Z$30", 2U);
            var names = new DefinedNames(name);
            book.Workbook!.AddChild(names);
            switch (shape)
            {
                case "global":
                    name.LocalSheetId = null;
                    break;
                case "duplicate":
                    var duplicate = Database(name.Text, 2U);
                    duplicate.Name = DatabaseName.ToUpperInvariant();
                    names.Append(duplicate);
                    break;
                case "wrong sheet":
                    name.Text = "Summary!$A$6:$Z$30";
                    break;
                case "visible":
                    name.Hidden = false;
                    break;
                case "invalid scope":
                    name.LocalSheetId = 5U;
                    break;
                case "union":
                    name.Text += ",$A$31:$Z$40";
                    break;
            }
        });

        Assert.False(Layout(source).CanEditAutoFilter);
        AssertRejected(source, "setAutoFilter", "A6:Z29");
        AssertRejected(source, "removeAutoFilter", "A6:Z30");
    }

    private static void AssertFilter(Stream stream, string reference, string databaseReference, BrowserReadOnlyRange range)
    {
        var layout = Layout(stream);
        Assert.Equal(range, layout.AutoFilter);
        Assert.True(layout.CanEditAutoFilter);
        var json = JsonSerializer.Serialize(layout, JsonSerializerOptions.Web);
        Assert.Contains("\"autoFilter\":{", json);
        Assert.Contains("\"canEditAutoFilter\":true", json);
        using var document = Open(stream);
        var book = document.WorkbookPart!;
        var filter = Assert.Single(Worksheet(book, DataSheet).Worksheet!.Elements<AutoFilter>());
        Assert.Equal(reference, filter.Reference!.Value);
        Assert.False(filter.HasChildren);
        var name = Assert.Single(book.Workbook!.DefinedNames!.Elements<DefinedName>(), name => name.LocalSheetId?.Value == 2U &&
            string.Equals(name.Name?.Value, DatabaseName, StringComparison.OrdinalIgnoreCase));
        Assert.Equal(DatabaseName, name.Name!.Value);
        Assert.Equal(databaseReference, name.Text);
        Assert.True(name.Hidden!.Value);
    }

    private static string[] OtherNames(WorkbookPart book) =>
        book.Workbook!.DefinedNames!.Elements<DefinedName>().Where(name =>
            name.Name?.Value != DatabaseName || name.LocalSheetId?.Value != 2U).Select(name => name.OuterXml).ToArray();

    private static string ReadPart(OpenXmlPart part)
    {
        using var reader = new StreamReader(part.GetStream(FileMode.Open, FileAccess.Read));
        return reader.ReadToEnd();
    }

    private static BrowserSheetLayout Layout(Stream stream)
    {
        stream.Position = 0;
        return BrowserWorkbook.Read(stream).Single(sheet => sheet.Name == DataSheet).Layout;
    }

    private static void AssertSavedCriteria(Stream stream, uint[] hidden, params BrowserAutoFilterCriterion[] criteria)
    {
        var layout = Layout(stream);
        Assert.Equal(new BrowserReadOnlyRange(6, 2, 11, 3), layout.AutoFilter);
        Assert.True(layout.CanEditAutoFilterCriteria);
        Assert.Equal(criteria.Length == 0, layout.CanEditAutoFilter);
        var json = JsonSerializer.Serialize(layout, JsonSerializerOptions.Web);
        Assert.Contains("\"canEditAutoFilterCriteria\":true", json);
        if (criteria.Length == 0)
        {
            Assert.Null(layout.AutoFilterCriteria);
            Assert.DoesNotContain("\"autoFilterCriteria\"", json);
        }
        else
            Assert.Equal(JsonSerializer.Serialize(criteria), JsonSerializer.Serialize(layout.AutoFilterCriteria));
        using var document = Open(stream);
        var workbook = document.WorkbookPart!;
        var sheet = Worksheet(workbook, DataSheet).Worksheet!;
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document)
            .Select(error => $"{error.Path?.XPath}: {error.Description}"));
        var database = Assert.Single(workbook.Workbook!.DefinedNames!.Elements<DefinedName>());
        Assert.Equal(DataPrefix + "$B$6:$C$11", database.Text);
        Assert.Equal(criteria.Length > 0, sheet.GetFirstChild<SheetProperties>()!.FilterMode?.Value == true);
        Assert.Equal("FF1A2B3C", sheet.GetFirstChild<SheetProperties>()!.GetFirstChild<TabColor>()!.Rgb!.Value);
        var filter = Assert.Single(sheet.Elements<AutoFilter>());
        Assert.Equal("B6:C11", filter.Reference!.Value);
        Assert.Collection(filter.Elements<FilterColumn>(), criteria.Select(criterion => (Action<FilterColumn>)(column =>
        {
            Assert.Equal((uint)(criterion.Column - 2), column.ColumnId!.Value);
            var values = Assert.Single(column.Elements<Filters>());
            Assert.Equal(criterion.IncludeBlanks, values.Blank?.Value == true);
            Assert.Equal(criterion.Values, values.Elements<Filter>().Select(value => value.Val!.Value));
        })).ToArray());
        Assert.Equal(hidden, sheet.Descendants<Row>().Where(row => row.Hidden?.Value == true)
            .Select(row => row.RowIndex!.Value));
    }

    private static MemoryStream Edit(Stream stream, string kind, string range, BrowserAutoFilterCriterion? filter = null,
        string? type = null)
    {
        stream.Position = 0;
        return BrowserWorkbook.Author(stream, new(kind, DataSheet, range, Type: type, Filter: filter));
    }

    private static void AssertRejected(MemoryStream source, string kind, string range, BrowserAutoFilterCriterion? filter = null,
        string? type = null)
    {
        var before = source.ToArray();
        Assert.Throws<InvalidDataException>(() => Edit(source, kind, range, filter, type));
        Assert.Equal(before, source.ToArray());
    }

    private static SpreadsheetDocument Open(Stream stream)
    {
        stream.Position = 0;
        return SpreadsheetDocument.Open(stream, false);
    }

    private static DefinedName Database(string reference, uint index) =>
        new(reference) { Name = DatabaseName, LocalSheetId = index, Hidden = true };

    private static WorksheetPart Worksheet(WorkbookPart book, string name) =>
        (WorksheetPart)book.GetPartById(book.Workbook!.Sheets!.Elements<Sheet>()
            .Single(sheet => sheet.Name?.Value == name).Id!.Value!);

    private static MemoryStream CreateFilterData(Action<Worksheet>? configure = null) =>
        CreateWorkbook((_, sheet) =>
        {
            sheet.AddChild(new SheetProperties(new TabColor { Rgb = "FF1A2B3C" }));
            var data = sheet.GetFirstChild<SheetData>()!;
            data.RemoveAllChildren<Row>();
            data.Append(
                new Row(TextCell("B6", "Status"), TextCell("C6", "Count")) { RowIndex = 6U },
                new Row(TextCell("B7", "Open"), NumberCell("C7", "4")) { RowIndex = 7U, Height = 24, CustomHeight = true },
                new Row(TextCell("B8", "Closed"), NumberCell("C8", "4")) { RowIndex = 8U },
                new Row(TextCell("B9", "Open"), NumberCell("C9", "2")) { RowIndex = 9U },
                new Row(TextCell("A10", "Blank status"), NumberCell("C10", "4")) { RowIndex = 10U },
                new Row(TextCell("A12", "Hidden outside range")) { RowIndex = 12U, Hidden = true });
            configure?.Invoke(sheet);
        });

    private static MemoryStream CreateWorkbook(Action<WorkbookPart, Worksheet>? configure = null)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            book.Workbook = new Workbook(new Sheets());
            AddSheet(book, "Summary", 4U).Worksheet!.AddChild(new AutoFilter { Reference = "A1:B3" });
            AddSheet(book, "Hidden", 9U, SheetStateValues.Hidden);
            var sheet = AddSheet(book, DataSheet, 12U).Worksheet!;
            sheet.GetFirstChild<SheetData>()!.Append(
                new Row(TextCell("A6", "Status"), TextCell("B6", "Count")) { RowIndex = 6U },
                new Row(TextCell("A7", "Open"), new Cell(new CellValue("4")) { CellReference = "B7" }) { RowIndex = 7U },
                new Row(TextCell("A8", "Closed"), new Cell(new CellFormula("B7*2"), new CellValue("8")) { CellReference = "B8" })
                    { RowIndex = 8U });
            sheet.AddChild(new DataValidations(new DataValidation(new Formula1("\"Open,Closed\""))
            {
                Type = DataValidationValues.List, SequenceOfReferences = new() { InnerText = "A7:A8" }, AllowBlank = true
            }) { Count = 1U });
            configure?.Invoke(book, sheet);
        }
        stream.Position = 0;
        return stream;
    }

    private static WorksheetPart AddSheet(WorkbookPart book, string name, uint id, SheetStateValues? visibility = null)
    {
        var part = book.AddNewPart<WorksheetPart>();
        part.Worksheet = new Worksheet(new SheetData());
        var sheet = new Sheet { Name = name, SheetId = id, Id = book.GetIdOfPart(part) };
        if (visibility is { } state)
            sheet.State = state;
        book.Workbook!.Sheets!.Append(sheet);
        return part;
    }

    private static Cell TextCell(string reference, string text) =>
        new(new InlineString(new Text(text))) { CellReference = reference, DataType = CellValues.InlineString };

    private static Cell NumberCell(string reference, string value) =>
        new(new CellValue(value)) { CellReference = reference };
}
