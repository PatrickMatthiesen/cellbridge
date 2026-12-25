using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookStructureTests
{
    [Fact]
    public void InsertAndDeleteMoveCellsStylesAndFormulaReferencesAcrossSheets()
    {
        using var source = CreateWorkbook((book, sheet) =>
        {
            var data = sheet.GetFirstChild<SheetData>()!;
            data.Append(RowAt(1, Number("A1", "4")),
                RowAt(2, Number("B2", "3", 1), Formula("D2", "$B$2+SUM(A1:B2)")),
                RowAt(3, Number("A3", "2")),
                RowAt(4, TextAt("E4", "Label")),
                RowAt(20_000, Number("B20000", "10")));
            data.Elements<Row>().ElementAt(1).Height = 32D;
            data.Elements<Row>().ElementAt(1).CustomHeight = true;
            sheet.AddChild(new Columns(new Column { Min = 2U, Max = 4U, Width = 22D, CustomWidth = true }));
            sheet.AddChild(new MergeCells(new MergeCell { Reference = "E4:F4" }));
            book.Workbook!.AddChild(new DefinedNames(new DefinedName("'Input data'!$B$2") { Name = "Amount" }));
            WorksheetAt(book, 1).GetFirstChild<SheetData>()!.Append(
                RowAt(1, Formula("A1", "'Input data'!$B$2*2")),
                RowAt(2, Formula("A2", "IF(\"B2\"=\"B2\",'Input data'!D2,LOG10(100))")));
        });

        using var rows = Author(source, "insertRow", "A2:B3");
        using var columns = Author(rows, "insertColumn", "B1");
        var projected = BrowserWorkbook.Read(columns);
        Assert.Equal("3", GridCell(projected[0], "C3").Value);
        Assert.True(GridCell(projected[0], "C3").Format?.Bold);
        Assert.Equal("=$C$3+SUM(A1:C3)", GridCell(projected[0], "E3").Formula);
        Assert.Equal("10", GridCell(projected[0], "E3").Value);
        Assert.Equal("='Input data'!$C$3*2", GridCell(projected[1], "A1").Formula);
        Assert.Equal("6", GridCell(projected[1], "A1").Value);
        Assert.Equal(32, projected[0].Layout.RowHeights[3]);
        Assert.Equal(22, projected[0].Layout.ColumnWidths[3]);
        Assert.False(projected[0].Layout.ColumnWidths.ContainsKey(2));
        Assert.Equal(new BrowserReadOnlyRange(5, 6, 5, 7), Assert.Single(projected[0].Layout.Merges));
        using (var document = Open(columns))
        {
            AssertValid(document);
            var book = document.WorkbookPart!;
            Assert.Equal("'Input data'!$C$3", book.Workbook!.DefinedNames!.GetFirstChild<DefinedName>()!.Text);
            Assert.Equal("10", CellAt(WorksheetAt(book, 0), "C20001").CellValue!.Text);
            Assert.Equal("IF(\"B2\"=\"B2\",'Input data'!E3,LOG10(100))",
                CellAt(WorksheetAt(book, 1), "A2").CellFormula!.Text);
        }

        using var deletedRow = Author(columns, "deleteRow", "AZ2");
        using var deletedColumn = Author(deletedRow, "deleteColumn", "C500");
        using var reopened = Open(deletedColumn);
        AssertValid(reopened);
        var savedBook = reopened.WorkbookPart!;
        Assert.Equal("#REF!+SUM(A1:B2)", CellAt(WorksheetAt(savedBook, 0), "D2").CellFormula!.Text);
        Assert.Equal("#REF!*2", CellAt(WorksheetAt(savedBook, 1), "A1").CellFormula!.Text);
        Assert.Equal("#REF!", savedBook.Workbook!.DefinedNames!.GetFirstChild<DefinedName>()!.Text);
        Assert.True(savedBook.Workbook.CalculationProperties!.FullCalculationOnLoad!.Value);
    }

    [Fact]
    public void ResizeSplitsColumnDefinitionsAndMergeRoundTripsWithoutDroppingCells()
    {
        using var source = CreateWorkbook((_, sheet) =>
        {
            sheet.GetFirstChild<SheetData>()!.Append(RowAt(1, TextAt("B1", "Label")));
            sheet.AddChild(new Columns(new Column { Min = 1U, Max = 4U, Width = 18D, CustomWidth = true, Style = 1U }));
        });
        using var rows = Author(source, "rowHeight", "A2:C3", 27.5);
        using var columns = Author(rows, "columnWidth", "B1:C1", 31.25);
        using var merged = Author(columns, "merge", "B1:C2");
        var sheet = BrowserWorkbook.Read(merged)[0];
        Assert.Equal(27.5, sheet.Layout.RowHeights[2]);
        Assert.Equal(27.5, sheet.Layout.RowHeights[3]);
        Assert.Equal(18, sheet.Layout.ColumnWidths[1]);
        Assert.Equal(31.25, sheet.Layout.ColumnWidths[2]);
        Assert.Equal(31.25, sheet.Layout.ColumnWidths[3]);
        Assert.Equal(18, sheet.Layout.ColumnWidths[4]);
        Assert.True(sheet.ColumnFormats[4].Bold);
        Assert.Equal(new BrowserReadOnlyRange(1, 2, 2, 3), Assert.Single(sheet.Layout.Merges));
        Assert.Equal("Label", GridCell(sheet, "B1").Value);
        using (var document = Open(merged))
            AssertValid(document);

        using var split = Author(merged, "split", "C2");
        Assert.Empty(BrowserWorkbook.Read(split)[0].Layout.Merges);
        using var reopened = Open(split);
        AssertValid(reopened);
        Assert.Equal("Label", CellAt(WorksheetAt(reopened.WorkbookPart!, 0), "B1").InlineString!.InnerText);
    }

    [Fact]
    public void DimensionBatchPreservesStylesCellsAndCalculationCaches()
    {
        using var source = CreateWorkbook((book, sheet) =>
        {
            sheet.AddChild(new SheetFormatProperties { DefaultRowHeight = 16, DefaultColumnWidth = 12 });
            var first = RowAt(1, Number("A1", "3"), Formula("B1", "A1*2"));
            first.Height = 30;
            first.CustomHeight = true;
            first.StyleIndex = 1U;
            first.CustomFormat = true;
            first.Elements<Cell>().Last().CellValue!.Text = "6";
            var fourth = RowAt(4, TextAt("A4", "Keep"));
            fourth.Height = 25.5;
            fourth.CustomHeight = true;
            sheet.GetFirstChild<SheetData>()!.Append(first, fourth);
            sheet.AddChild(new Columns(new Column
                { Min = 2U, Max = 6U, Width = 20, CustomWidth = true, Style = 1U }));
            book.Workbook!.AddChild(new CalculationProperties { FullCalculationOnLoad = false });
        });

        using var sized = BrowserWorkbook.Apply(source, null,
        [
            new("Input data", false, 5, 35.25),
            new("Input data", false, 3, 31.5),
            new("Input data", false, 1, 21),
            new("Input data", false, 8, 24),
            new("Input data", true, 3, 42),
            new("Input data", true, 1, 32),
            new("Summary", true, 1, 23),
        ]);
        var sheets = BrowserWorkbook.Read(sized);
        Assert.Equal(21, sheets[0].Layout.ColumnWidths[1]);
        Assert.Equal(20, sheets[0].Layout.ColumnWidths[2]);
        Assert.Equal(31.5, sheets[0].Layout.ColumnWidths[3]);
        Assert.Equal(20, sheets[0].Layout.ColumnWidths[4]);
        Assert.Equal(35.25, sheets[0].Layout.ColumnWidths[5]);
        Assert.Equal(20, sheets[0].Layout.ColumnWidths[6]);
        Assert.Equal(24, sheets[0].Layout.ColumnWidths[8]);
        Assert.Equal(32, sheets[0].Layout.RowHeights[1]);
        Assert.Equal(42, sheets[0].Layout.RowHeights[3]);
        Assert.Equal(25.5, sheets[0].Layout.RowHeights[4]);
        Assert.Equal(23, sheets[1].Layout.RowHeights[1]);

        sized.Position = 0;
        using var reset = BrowserWorkbook.Apply(sized, [],
        [
            new("Input data", false, 3, null),
            new("Input data", false, 8, null),
            new("Input data", true, 1, null),
            new("Input data", true, 2, null),
        ]);
        var restored = BrowserWorkbook.Read(reset)[0];
        Assert.Equal(16, restored.Layout.DefaultRowHeight);
        Assert.Equal(12, restored.Layout.DefaultColumnWidth);
        Assert.False(restored.Layout.RowHeights.ContainsKey(1));
        Assert.False(restored.Layout.ColumnWidths.ContainsKey(3));
        Assert.False(restored.Layout.ColumnWidths.ContainsKey(8));

        using var document = Open(reset);
        AssertValid(document);
        var book = document.WorkbookPart!;
        var sheet = WorksheetAt(book, 0);
        var rows = sheet.Descendants<Row>().ToArray();
        Assert.Equal(new[] { 1U, 3U, 4U }, rows.Select(row => row.RowIndex!.Value));
        Assert.Null(rows[0].Height);
        Assert.Null(rows[0].CustomHeight);
        Assert.Equal(1U, rows[0].StyleIndex!.Value);
        Assert.True(rows[0].CustomFormat?.Value);
        Assert.True(rows[2].CustomHeight?.Value);
        Assert.Equal(25.5, rows[2].Height!.Value);
        Assert.Equal("Keep", CellAt(sheet, "A4").InlineString!.InnerText);
        Assert.Equal("6", CellAt(sheet, "B1").CellValue!.Text);
        Assert.False(book.Workbook!.CalculationProperties!.FullCalculationOnLoad!.Value);
        var column = Assert.Single(sheet.Descendants<Column>(), column => column.Min!.Value == 3U);
        Assert.Equal(3U, column.Max!.Value);
        Assert.Equal(1U, column.Style!.Value);
        Assert.Null(column.Width);
        Assert.Null(column.CustomWidth);
    }

    [Fact]
    public void DimensionBatchRejectsHiddenAxesAndProtectedSheets()
    {
        using var source = CreateWorkbook((book, sheet) =>
        {
            sheet.GetFirstChild<SheetData>()!.Append(new Row { RowIndex = 2U, Hidden = true, Height = 25 });
            sheet.AddChild(new Columns(new Column { Min = 4U, Max = 6U, Hidden = true, Width = 30 }));
            WorksheetAt(book, 1).AddChild(new SheetProtection { Sheet = true });
        });
        foreach (var (edit, error) in new (BrowserWorkbookDimension, string)[]
        {
            (new("Input data", true, 2, 20), "Unhide the row"),
            (new("Input data", false, 5, null), "Unhide the column"),
            (new("Summary", true, 1, 20), "protected worksheet"),
        })
        {
            source.Position = 0;
            var rejected = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(source, null, [edit]));
            Assert.Contains(error, rejected.Message);
        }
    }

    [Fact]
    public void HideAndUnhideRowsPreserveCustomHeightFormattingAndOtherRows()
    {
        using var source = CreateWorkbook((_, sheet) =>
        {
            var custom = RowAt(2, TextAt("C2", "Keep"));
            custom.Height = 27.5;
            custom.CustomHeight = true;
            custom.StyleIndex = 1U;
            custom.CustomFormat = true;
            sheet.GetFirstChild<SheetData>()!.Append(custom, new Row
            {
                RowIndex = 4U, Height = 32D, CustomHeight = true, Hidden = true
            });
        });

        using var hidden = Author(source, "rowHeight", "B2:C3", type: "hide");
        using (var document = Open(hidden))
        {
            AssertValid(document);
            var rows = WorksheetAt(document.WorkbookPart!, 0).Descendants<Row>().ToArray();
            Assert.Equal(new[] { 2U, 3U, 4U }, rows.Select(row => row.RowIndex!.Value));
            Assert.All(rows, row => Assert.True(row.Hidden?.Value));
            Assert.Equal(27.5, rows[0].Height!.Value);
            Assert.Null(rows[1].Height);
        }

        using var shown = Author(hidden, "rowHeight", "B2:C3", type: "unhide");
        using var reopened = Open(shown);
        AssertValid(reopened);
        var saved = WorksheetAt(reopened.WorkbookPart!, 0);
        var restored = saved.Descendants<Row>().ToArray();
        Assert.Null(restored[0].Hidden);
        Assert.Equal(27.5, restored[0].Height!.Value);
        Assert.True(restored[0].CustomHeight?.Value);
        Assert.Equal(1U, restored[0].StyleIndex!.Value);
        Assert.True(restored[0].CustomFormat?.Value);
        Assert.Equal("Keep", CellAt(saved, "C2").InlineString!.InnerText);
        Assert.Null(restored[1].Hidden);
        Assert.Null(restored[1].Height);
        Assert.True(restored[2].Hidden?.Value);
        Assert.Equal(32D, restored[2].Height!.Value);
    }

    [Fact]
    public void HideAndUnhideColumnsSplitBandsAndPreserveWidthsAndFormatting()
    {
        using var source = CreateWorkbook((_, sheet) => sheet.AddChild(new Columns(
            new Column { Min = 1U, Max = 4U, Width = 22D, CustomWidth = true, Style = 1U },
            new Column { Min = 6U, Max = 7U, Width = 25D, BestFit = true },
            new Column { Min = 9U, Max = 10U, Width = 35D, Hidden = true })));

        using var hidden = Author(source, "columnWidth", "C1:F2", type: "hide");
        using (var document = Open(hidden))
        {
            AssertValid(document);
            var columns = WorksheetAt(document.WorkbookPart!, 0).Descendants<Column>().ToArray();
            Assert.Equal(new[] { (1U, 2U), (3U, 4U), (5U, 5U), (6U, 6U), (7U, 7U), (9U, 10U) },
                columns.Select(column => (column.Min!.Value, column.Max!.Value)));
            Assert.Equal(new[] { false, true, true, true, false, true },
                columns.Select(column => column.Hidden?.Value ?? false));
            Assert.Equal(22D, columns[1].Width!.Value);
            Assert.Null(columns[2].Width);
            Assert.Equal(25D, columns[3].Width!.Value);
        }

        using var shown = Author(hidden, "columnWidth", "C1:F2", type: "unhide");
        using var reopened = Open(shown);
        AssertValid(reopened);
        var restored = WorksheetAt(reopened.WorkbookPart!, 0).Descendants<Column>().ToArray();
        Assert.All(restored[..5], column => Assert.Null(column.Hidden));
        Assert.Equal(22D, restored[1].Width!.Value);
        Assert.True(restored[1].CustomWidth?.Value);
        Assert.Equal(1U, restored[1].Style!.Value);
        Assert.Null(restored[2].Width);
        Assert.Equal(25D, restored[3].Width!.Value);
        Assert.True(restored[3].BestFit?.Value);
        Assert.True(restored[5].Hidden?.Value);
        Assert.Equal(35D, restored[5].Width!.Value);
    }

    [Fact]
    public void UnhideRestoresDefaultDimensionsForImportedAndExplicitZeros()
    {
        using var source = CreateWorkbook((_, sheet) =>
        {
            sheet.AddChild(new SheetFormatProperties { DefaultRowHeight = 19D, DefaultColumnWidth = 12.5 });
            sheet.AddChild(new Columns(new Column
                { Min = 3U, Max = 3U, Width = 0D, Hidden = true, CustomWidth = true, Style = 1U }));
            sheet.GetFirstChild<SheetData>()!.Append(new Row
                { RowIndex = 3U, Height = 0D, Hidden = true, CustomHeight = true, StyleIndex = 1U, CustomFormat = true });
        });
        using var zeroRow = Author(source, "rowHeight", "A2", 0);
        using var zeroColumn = Author(zeroRow, "columnWidth", "B1", 0);
        using (var document = Open(zeroColumn))
        {
            AssertValid(document);
            var sheet = WorksheetAt(document.WorkbookPart!, 0);
            Assert.All(sheet.Descendants<Row>(), row =>
            {
                Assert.Equal(0D, row.Height!.Value);
                Assert.True(row.Hidden?.Value);
            });
            Assert.All(sheet.Descendants<Column>(), column =>
            {
                Assert.Equal(0D, column.Width!.Value);
                Assert.True(column.Hidden?.Value);
            });
        }

        using var shownRows = Author(zeroColumn, "rowHeight", "A2:A3", type: "unhide");
        using var shown = Author(shownRows, "columnWidth", "B1:C1", type: "unhide");
        var layout = BrowserWorkbook.Read(shown)[0].Layout;
        Assert.Equal(19D, layout.DefaultRowHeight);
        Assert.Equal(12.5, layout.DefaultColumnWidth);
        Assert.Empty(layout.RowHeights);
        Assert.Empty(layout.ColumnWidths);
        using var reopened = Open(shown);
        AssertValid(reopened);
        var saved = WorksheetAt(reopened.WorkbookPart!, 0);
        Assert.All(saved.Descendants<Row>(), row =>
        {
            Assert.Null(row.Hidden);
            Assert.Null(row.CustomHeight);
        });
        Assert.All(saved.Descendants<Column>(), column =>
        {
            Assert.Null(column.Hidden);
            Assert.Null(column.CustomWidth);
        });
        Assert.Equal(1U, saved.Descendants<Row>().Last().StyleIndex!.Value);
        Assert.True(saved.Descendants<Row>().Last().CustomFormat?.Value);
        Assert.Equal(1U, saved.Descendants<Column>().Last().Style!.Value);
    }

    [Fact]
    public void UnhideVisibleDimensionsDoesNotSplitBandsOrMaterializeDefaults()
    {
        using var source = CreateWorkbook((_, sheet) =>
        {
            sheet.AddChild(new Columns(new Column { Min = 100U, Max = 150U, Width = 18D, Hidden = false }));
            sheet.GetFirstChild<SheetData>()!.Append(RowAt(2, Number("A2", "4")));
        });
        using var rows = Author(source, "rowHeight", "A1:A10000", type: "unhide");
        using var columns = Author(rows, "columnWidth", "A1:DX1", type: "unhide");
        using var initial = Open(source);
        using var reopened = Open(columns);
        AssertValid(reopened);
        Assert.Equal(WorksheetAt(initial.WorkbookPart!, 0).OuterXml, WorksheetAt(reopened.WorkbookPart!, 0).OuterXml);
    }

    [Theory]
    [InlineData("rowHeight", "A1", "hide", 12D)]
    [InlineData("columnWidth", "A1", "unhide", 0D)]
    [InlineData("rowHeight", "A1", "show", null)]
    [InlineData("columnWidth", "A1", "invalid", 12D)]
    [InlineData("rowHeight", "A1", null, null)]
    [InlineData("columnWidth", "A:XFD", "hide", null)]
    [InlineData("rowHeight", "A10001", "unhide", null)]
    public void InvalidVisibilityEditsAreRejected(string kind, string range, string? type, double? size)
    {
        using var source = CreateWorkbook((_, _) => { });
        Assert.Throws<InvalidDataException>(() => Author(source, kind, range, size, type));
    }

    [Fact]
    public void TableAndInactiveFilterShiftAndKeepSurvivingColumnIds()
    {
        using var source = CreateWorkbook((book, sheet) =>
        {
            var part = (WorksheetPart)book.GetPartById(book.Workbook!.Sheets!.GetFirstChild<Sheet>()!.Id!.Value!);
            var tablePart = part.AddNewPart<TableDefinitionPart>();
            tablePart.Table = new Table(new AutoFilter { Reference = "B2:C4" },
                new TableColumns(
                    new TableColumn { Id = 1U, Name = "Column1" },
                    new TableColumn { Id = 2U, Name = "Count" }) { Count = 2U })
            {
                Id = 1U, Name = "Inventory", DisplayName = "Inventory", Reference = "B2:C4"
            };
            sheet.AddChild(new TableParts(new TablePart { Id = part.GetIdOfPart(tablePart) }) { Count = 1U });
            sheet.GetFirstChild<SheetData>()!.Append(RowAt(2, TextAt("B2", "Column1"), TextAt("C2", "Count")),
                RowAt(3, TextAt("B3", "First"), Number("C3", "8")),
                RowAt(4, TextAt("B4", "Second"), Number("C4", "9")),
                RowAt(6, Formula("E6", "SUM(Inventory[[#Data],[Count]])")));
        });

        using var rows = Author(source, "insertRow", "A4");
        using var columns = Author(rows, "insertColumn", "B1");
        using var saved = Author(columns, "deleteRow", "A3");
        using (var document = Open(saved))
        {
            AssertValid(document);
            var table = document.WorkbookPart!.WorksheetParts.SelectMany(part => part.TableDefinitionParts).Single().Table!;
            Assert.Equal("C2:D4", table.Reference!.Value);
            Assert.Equal("C2:D4", table.AutoFilter!.Reference!.Value);
            var sheet = WorksheetAt(document.WorkbookPart, 0);
            Assert.Equal("SUM(Inventory[[#Data],[Count]])", CellAt(sheet, "F6").CellFormula!.Text);
            Assert.Equal("9", CellAt(sheet, "D4").CellValue!.Text);
        }
        Assert.Throws<InvalidDataException>(() => Author(saved, "deleteRow", "A2"));
        using var inserted = Author(saved, "insertColumn", "D1");
        using (var document = Open(inserted))
        {
            AssertValid(document);
            var book = document.WorkbookPart!;
            var table = TableAt(book, 0);
            Assert.Equal("C2:E4", table.Reference!.Value);
            Assert.Equal("C2:E4", table.AutoFilter!.Reference!.Value);
            Assert.Equal(3U, table.TableColumns!.Count!.Value);
            Assert.Equal(new uint[] { 1, 3, 2 }, table.TableColumns.Elements<TableColumn>().Select(column => column.Id!.Value));
            var sheet = WorksheetAt(book, 0);
            Assert.Equal("Column2", CellAt(sheet, "D2").InlineString!.InnerText);
            Assert.Equal("Count", CellAt(sheet, "E2").InlineString!.InnerText);
            Assert.Equal("9", CellAt(sheet, "E4").CellValue!.Text);
            Assert.Equal("SUM(Inventory[[#Data],[Count]])", CellAt(sheet, "G6").CellFormula!.Text);
        }

        using var removed = Author(inserted, "deleteColumn", "C1");
        using var reopened = Open(removed);
        AssertValid(reopened);
        var savedTable = TableAt(reopened.WorkbookPart!, 0);
        Assert.Equal("C2:D4", savedTable.Reference!.Value);
        Assert.Equal(2U, savedTable.TableColumns!.Count!.Value);
        Assert.Equal(new uint[] { 3, 2 }, savedTable.TableColumns.Elements<TableColumn>().Select(column => column.Id!.Value));
        Assert.Equal("Column2", CellAt(WorksheetAt(reopened.WorkbookPart!, 0), "C2").InlineString!.InnerText);
    }

    [Fact]
    public void InsertAndDeleteDataRowsPreserveCalculatedColumnsAndTotalsInSavedPackage()
    {
        const string structured = "[[#This Row],[Count]]*3";
        const string total = "SUM(Inventory[[#Data],[Count]])+SUM($C$3:$C$4)";
        using var source = CreateWorkbook((book, sheet) =>
        {
            AddTable(book, 0, "Inventory", "B2:E5", "B2:E4", totals: 1,
                new TableColumn { Id = 1U, Name = "Item", TotalsRowLabel = "Total" },
                new TableColumn(new TotalsRowFormula(total))
                    { Id = 2U, Name = "Count", TotalsRowFunction = TotalsRowFunctionValues.Custom },
                new TableColumn(new CalculatedColumnFormula("C3*2"))
                    { Id = 3U, Name = "Amount", TotalsRowFunction = TotalsRowFunctionValues.Sum },
                new TableColumn(new CalculatedColumnFormula(structured)) { Id = 4U, Name = "Adjusted" });
            sheet.GetFirstChild<SheetData>()!.Append(
                RowAt(2, TextAt("B2", "Item"), TextAt("C2", "Count"), TextAt("D2", "Amount"), TextAt("E2", "Adjusted")),
                RowAt(3, TextAt("B3", "First"), Number("C3", "8"), Formula("D3", "C3*2"), Formula("E3", structured)),
                RowAt(4, TextAt("B4", "Second"), Number("C4", "9"), Formula("D4", "C4*2+10"), Formula("E4", structured)),
                RowAt(5, TextAt("B5", "Total"), Formula("C5", total), Formula("D5", "SUBTOTAL(109,[Amount])")));
            AddTable(book, 1, "Report", "A1:B2", "A1:B2", totals: 0,
                new TableColumn { Id = 1U, Name = "Label" },
                new TableColumn(new CalculatedColumnFormula("'Input data'!$C$3+SUM(Inventory[Count])"))
                    { Id = 2U, Name = "Result" });
            WorksheetAt(book, 1).GetFirstChild<SheetData>()!.Append(
                RowAt(1, TextAt("A1", "Label"), TextAt("B1", "Result")),
                RowAt(2, TextAt("A2", "Total"), Formula("B2", "'Input data'!$C$3+SUM(Inventory[Count])")));
        });

        using var first = Author(source, "insertRow", "A3");
        using var beforeTotals = Author(first, "insertRow", "A6");
        using (var document = Open(beforeTotals))
        {
            AssertValid(document);
            var book = document.WorkbookPart!;
            var table = TableAt(book, 0);
            Assert.Equal("B2:E7", table.Reference!.Value);
            Assert.Equal("B2:E6", table.AutoFilter!.Reference!.Value);
            Assert.Equal(1U, table.TotalsRowCount!.Value);
            var columns = table.TableColumns!.Elements<TableColumn>().ToArray();
            Assert.Equal("C3*2", columns[2].CalculatedColumnFormula!.Text);
            Assert.Equal(structured, columns[3].CalculatedColumnFormula!.Text);
            var sheet = WorksheetAt(book, 0);
            Assert.Equal("C3*2", CellAt(sheet, "D3").CellFormula!.Text);
            Assert.Equal("C4*2", CellAt(sheet, "D4").CellFormula!.Text);
            Assert.Equal("C5*2+10", CellAt(sheet, "D5").CellFormula!.Text);
            Assert.Equal("C6*2", CellAt(sheet, "D6").CellFormula!.Text);
            Assert.Equal(structured, CellAt(sheet, "E6").CellFormula!.Text);
            Assert.Equal("Total", CellAt(sheet, "B7").InlineString!.InnerText);
            Assert.Equal(total.Replace("$C$3:$C$4", "$C$4:$C$5", StringComparison.Ordinal), columns[1].TotalsRowFormula!.Text);
            Assert.Equal(columns[1].TotalsRowFormula!.Text, CellAt(sheet, "C7").CellFormula!.Text);
            Assert.Equal(TotalsRowFunctionValues.Sum, columns[2].TotalsRowFunction!.Value);
            Assert.Equal("SUBTOTAL(109,[Amount])", CellAt(sheet, "D7").CellFormula!.Text);
            Assert.Null(CellAt(sheet, "C7").CellValue);
            var report = TableAt(book, 1).TableColumns!.Elements<TableColumn>().Last();
            Assert.Equal("'Input data'!$C$4+SUM(Inventory[Count])", report.CalculatedColumnFormula!.Text);
            Assert.Equal(report.CalculatedColumnFormula.Text, CellAt(WorksheetAt(book, 1), "B2").CellFormula!.Text);
        }
        Assert.Throws<InvalidDataException>(() => Author(beforeTotals, "deleteRow", "A7"));

        using var deleted = Author(beforeTotals, "deleteRow", "A3");
        using var reopened = Open(deleted);
        AssertValid(reopened);
        var reopenedBook = reopened.WorkbookPart!;
        var reopenedTable = TableAt(reopenedBook, 0);
        Assert.Equal("B2:E6", reopenedTable.Reference!.Value);
        Assert.Equal("B2:E5", reopenedTable.AutoFilter!.Reference!.Value);
        Assert.Equal("C3*2", reopenedTable.TableColumns!.Elements<TableColumn>().ElementAt(2).CalculatedColumnFormula!.Text);
        Assert.Equal("8", CellAt(WorksheetAt(reopenedBook, 0), "C3").CellValue!.Text);
    }

    [Theory]
    [InlineData("worksheet")]
    [InlineData("same table")]
    [InlineData("defined name")]
    [InlineData("calculated column")]
    public void DeleteColumnRejectsEscapedStructuredReferencesThatWouldBecomeStale(string location)
    {
        const string reference = "SUM(Inventory[[#Data],[Qty '[ea']]])";
        using var source = CreateWorkbook((book, sheet) =>
        {
            AddTable(book, 0, "Inventory", "A1:C2", "A1:C2", totals: 0,
                new TableColumn { Id = 1U, Name = "Item" },
                new TableColumn { Id = 2U, Name = "Qty [ea]" },
                new TableColumn { Id = 3U, Name = "Count" });
            var count = location == "same table" ? Formula("C2", "[@Qty '[ea']]") : Number("C2", "9");
            sheet.GetFirstChild<SheetData>()!.Append(RowAt(1, TextAt("A1", "Item"), TextAt("B1", "Qty [ea]"), TextAt("C1", "Count")),
                RowAt(2, TextAt("A2", "First"), Number("B2", "8"), count));
            var summary = WorksheetAt(book, 1).GetFirstChild<SheetData>()!;
            if (location == "worksheet")
                summary.Append(RowAt(1, Formula("A1", reference)));
            else if (location == "defined name")
                book.Workbook!.AddChild(new DefinedNames(new DefinedName(reference) { Name = "TotalQuantity" }));
            else if (location == "calculated column")
            {
                AddTable(book, 1, "Report", "A1:A2", "A1:A2", totals: 0,
                    new TableColumn(new CalculatedColumnFormula(reference)) { Id = 1U, Name = "Quantity" });
                summary.Append(RowAt(1, TextAt("A1", "Quantity")), RowAt(2, Formula("A2", reference)));
            }
        });

        var original = source.ToArray();
        var error = Assert.Throws<InvalidDataException>(() => Author(source, "deleteColumn", "B1"));
        Assert.Contains("Qty [ea]", error.Message);
        Assert.Equal(original, source.ToArray());
        using var document = Open(source);
        AssertValid(document);
        Assert.Equal("A1:C2", TableAt(document.WorkbookPart!, 0).Reference!.Value);
        Assert.Equal("8", CellAt(WorksheetAt(document.WorkbookPart!, 0), "B2").CellValue!.Text);
    }

    [Fact]
    public void InsertRowCopiesTheRewrittenAdjacentCalculatedFormula()
    {
        const string template = "SUM(A3 : A$4,Summary!a3,Inventory[Item],#REF!,LEN(\"A1\"))";
        using var source = CreateWorkbook((book, sheet) =>
        {
            AddTable(book, 0, "Inventory", "B2:C4", "B2:C4", totals: 0,
                new TableColumn { Id = 1U, Name = "Item" },
                new TableColumn(new CalculatedColumnFormula(template)) { Id = 2U, Name = "Amount" });
            sheet.GetFirstChild<SheetData>()!.Append(
                RowAt(2, TextAt("B2", "Item"), TextAt("C2", "Amount")),
                RowAt(3, Number("B3", "5"), Formula("C3", template)),
                RowAt(4, Number("B4", "7")));
        });

        using var saved = Author(source, "insertRow", "A4");
        using var document = Open(saved);
        AssertValid(document);
        var book = document.WorkbookPart!;
        Assert.Equal("SUM(A4 : A$5,Summary!a3,Inventory[Item],#REF!,LEN(\"A1\"))",
            CellAt(WorksheetAt(book, 0), "C4").CellFormula!.Text);
        Assert.Equal("SUM(A3 : A$5,Summary!a3,Inventory[Item],#REF!,LEN(\"A1\"))",
            TableAt(book, 0).TableColumns!.Elements<TableColumn>().Last().CalculatedColumnFormula!.Text);
    }

    [Fact]
    public void InsertRowRejectsACalculatedFormulaThatGrowsBeyondTheLengthLimit()
    {
        const string prefix = "Summary!A9+LEN(\"";
        const string suffix = "\")";
        var template = prefix + new string('a', 8192 - prefix.Length - suffix.Length) + suffix;
        using var source = CreateWorkbook((book, sheet) =>
        {
            AddTable(book, 0, "Inventory", "B2:B4", "B2:B3", totals: 1,
                new TableColumn(new CalculatedColumnFormula(template)) { Id = 1U, Name = "Amount" });
            sheet.GetFirstChild<SheetData>()!.Append(
                RowAt(2, TextAt("B2", "Amount")), RowAt(3, Formula("B3", template)));
        });

        var error = Assert.Throws<InvalidDataException>(() => Author(source, "insertRow", "A4"));
        Assert.Contains("calculated formulas longer than Excel's formula limit", error.Message);
    }

    [Fact]
    public void InsertRowRejectsCalculatedFormulaCopyOutsideWorksheet()
    {
        using var source = CreateWorkbook((book, sheet) =>
        {
            AddTable(book, 0, "Inventory", "B2:B4", "B2:B4", totals: 0,
                new TableColumn(new CalculatedColumnFormula("Summary!A1")) { Id = 1U, Name = "Amount" });
            sheet.GetFirstChild<SheetData>()!.Append(RowAt(2, TextAt("B2", "Amount")),
                RowAt(3, Formula("B3", "Summary!A1")), RowAt(4, Formula("B4", "Summary!A2")));
        });

        var original = source.ToArray();
        var error = Assert.Throws<InvalidDataException>(() => Author(source, "insertRow", "A3"));
        Assert.Contains("beyond the worksheet", error.Message);
        Assert.Equal(original, source.ToArray());
    }

    [Fact]
    public void StructureEditsInvalidateMergeScopeForBlankCellsAndContentEditsPreserveIt()
    {
        using var source = CreateWorkbook((_, _) => { });
        var resource = new DocumentPackage(Guid.NewGuid(), 1, 1, 1, null!, 0, "");
        var original = Scope(source);
        using var inserted = Author(source, "insertRow", "A2");
        var changed = Scope(inserted);
        Assert.NotEqual(original, changed);
        inserted.Position = 0;
        Assert.Empty(BrowserWorkbook.Read(inserted)[0].Cells);

        inserted.Position = 0;
        using var edited = BrowserWorkbook.Apply(inserted, [new("Input data", "A5", "hello")]);
        Assert.Equal(changed, Scope(edited));
        using var deleted = Author(edited, "deleteColumn", "B1");
        Assert.NotEqual(changed, Scope(deleted));

        string Scope(Stream input)
        {
            input.Position = 0;
            using var scope = new BrowserMergeScope(resource, ".xlsx");
            BrowserWorkbook.Read(input, scope);
            return scope.Finish();
        }
    }

    [Theory]
    [InlineData("HYPERLINK(\"#'Input data'!A2\",\"Open\")")]
    [InlineData("IF(1,_xlfn.Hyperlink(B2,\"Jump\"),0)")]
    public void ShiftsNeverLeaveUnverifiedFormulaLinksPointingAtAnotherCell(string formula)
    {
        using var source = CreateWorkbook((book, sheet) =>
        {
            sheet.GetFirstChild<SheetData>()!.Append(RowAt(2, TextAt("A2", "Destination")));
            WorksheetAt(book, 1).GetFirstChild<SheetData>()!.Append(RowAt(1, Formula("A1", formula)));
        });
        var error = Assert.Throws<InvalidDataException>(() => Author(source, "insertRow", "A2"));
        Assert.Contains("HYPERLINK", error.Message);
    }

    [Fact]
    public void ShiftsKeepWebAddressesAndUpdateFormulaLinkLabels()
    {
        using var source = CreateWorkbook((_, sheet) =>
            sheet.GetFirstChild<SheetData>()!.Append(RowAt(1, Formula("A1", "HYPERLINK( \"https://example.test/A2\",A2)")),
                RowAt(2, TextAt("A2", "Link label"))));
        using var shifted = Author(source, "insertRow", "A2");
        using var reopened = Open(shifted);
        Assert.Equal("HYPERLINK( \"https://example.test/A2\",A3)",
            CellAt(WorksheetAt(reopened.WorkbookPart!, 0), "A1").CellFormula!.Text);
    }

    [Fact]
    public void UnsafeDependenciesInvalidSizesAndRangesAreRejected()
    {
        using var source = CreateWorkbook((_, sheet) =>
            sheet.GetFirstChild<SheetData>()!.Append(RowAt(1, Number("A1", "4"), Formula("B1", "INDIRECT(\"A1\")"))));
        Assert.Throws<InvalidDataException>(() => Author(source, "insertColumn", "A1"));
        Assert.Throws<InvalidDataException>(() => Author(source, "merge", "A1:B1"));
        Assert.Throws<InvalidDataException>(() => Author(source, "rowHeight", "A1", double.NaN));
        Assert.Throws<InvalidDataException>(() => Author(source, "columnWidth", "XFD1", 20));
        Assert.Throws<InvalidDataException>(() => Author(source, "insertRow", "A1048576"));
        using var reopened = Open(source);
        Assert.Equal("INDIRECT(\"A1\")", CellAt(WorksheetAt(reopened.WorkbookPart!, 0), "B1").CellFormula!.Text);
    }

    private static BrowserCell GridCell(BrowserSheet sheet, string reference) =>
        Assert.Single(sheet.Cells, cell => cell.Address == reference);

    private static Cell CellAt(Worksheet sheet, string reference) =>
        sheet.Descendants<Cell>().Single(cell => cell.CellReference?.Value == reference);

    private static Worksheet WorksheetAt(WorkbookPart book, int index) =>
        PartAt(book, index).Worksheet!;

    private static WorksheetPart PartAt(WorkbookPart book, int index) =>
        (WorksheetPart)book.GetPartById(book.Workbook!.Sheets!.Elements<Sheet>().ElementAt(index).Id!.Value!);

    private static Table TableAt(WorkbookPart book, int index) =>
        Assert.Single(PartAt(book, index).TableDefinitionParts).Table!;

    private static void AddTable(WorkbookPart book, int sheetIndex, string name, string range, string filterRange,
        uint totals, params TableColumn[] columns)
    {
        var part = PartAt(book, sheetIndex);
        var table = part.AddNewPart<TableDefinitionPart>();
        table.Table = new Table(new AutoFilter { Reference = filterRange }, new TableColumns(columns) { Count = (uint)columns.Length })
        {
            Id = (uint)sheetIndex + 1U, Name = name, DisplayName = name, Reference = range, TotalsRowCount = totals
        };
        part.Worksheet!.AddChild(new TableParts(new TablePart { Id = part.GetIdOfPart(table) }) { Count = 1U });
    }

    private static MemoryStream Author(Stream input, string kind, string range, double? size = null, string? type = null)
    {
        input.Position = 0;
        return BrowserWorkbook.Author(input, new BrowserWorkbookEdit(kind, "Input data", range, size, Type: type));
    }

    private static SpreadsheetDocument Open(Stream stream)
    {
        stream.Position = 0;
        return SpreadsheetDocument.Open(stream, false);
    }

    private static void AssertValid(SpreadsheetDocument document) =>
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document)
            .Select(error => $"{error.Part?.Uri} {error.Path?.XPath} {error.Description}"));

    private static MemoryStream CreateWorkbook(Action<WorkbookPart, Worksheet> configure)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            book.Workbook = new Workbook(new Sheets());
            foreach (var name in new[] { "Input data", "Summary" })
            {
                var part = book.AddNewPart<WorksheetPart>();
                part.Worksheet = new Worksheet(new SheetData());
                var sheets = book.Workbook.Sheets!;
                sheets.Append(new Sheet { Id = book.GetIdOfPart(part), SheetId = (uint)sheets.ChildElements.Count + 1U, Name = name });
            }
            book.AddNewPart<WorkbookStylesPart>().Stylesheet = new Stylesheet(
                new Fonts(new Font(), new Font(new Bold())) { Count = 2U },
                new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }),
                    new Fill(new PatternFill { PatternType = PatternValues.Gray125 })) { Count = 2U },
                new Borders(new Border()) { Count = 1U },
                new CellStyleFormats(new CellFormat()) { Count = 1U },
                new CellFormats(new CellFormat(), new CellFormat { FontId = 1U, ApplyFont = true }) { Count = 2U });
            configure(book, WorksheetAt(book, 0));
        }
        stream.Position = 0;
        return stream;
    }

    private static Row RowAt(uint index, params Cell[] cells) => new(cells) { RowIndex = index };
    private static Cell Number(string reference, string value, uint? style = null) =>
        new() { CellReference = reference, CellValue = new CellValue(value), StyleIndex = style is { } index ? index : null };
    private static Cell Formula(string reference, string formula) => new()
    {
        CellReference = reference, CellFormula = new CellFormula(formula), CellValue = new CellValue("0")
    };
    private static Cell TextAt(string reference, string text) => new()
    {
        CellReference = reference, DataType = CellValues.InlineString, InlineString = new InlineString(new Text(text))
    };
}
