using System.Globalization;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserSharedFormulaTests
{
    [Fact]
    public void CalculatesSharedCellsAndTheirDependentsInPreviewAndAfterSave()
    {
        using var workbook = CreateWorkbook(
            [Cell("A1", "1"), Cell("B1", "2"), Cell("C1", "999", "D4+1"), Cell("D1", "999", "SUM(C3:D4)"),
             Cell("A2", "3"), Cell("B2", "4"),
             Cell("C3", "999", "A1+$A1+A$1+$A$1", "C3:D4", "1"), Cell("D3", "999", shared: "1"),
             Cell("C4", "999", shared: "1"), Cell("D4", "999", shared: "1")]);

        var original = Read(workbook);
        AssertCalculated(original, "C3", "=A1+$A1+A$1+$A$1", "4");
        AssertCalculated(original, "D3", "=B1+$A1+B$1+$A$1", "6");
        AssertCalculated(original, "C4", "=A2+$A2+A$1+$A$1", "8");
        AssertCalculated(original, "D4", "=B2+$A2+B$1+$A$1", "10");
        AssertCalculated(original, "C1", "=D4+1", "11", readOnly: false);
        AssertCalculated(original, "D1", "=SUM(C3:D4)", "28", readOnly: false);

        var originalMarkup = SharedMarkup(workbook, out var originalCacheCount);
        Assert.Equal(4, originalCacheCount);
        BrowserChange[] changes = [new("Sheet1", "A2", "10")];
        workbook.Position = 0;
        var preview = BrowserWorkbook.Preview(workbook, changes).Single().Cells.ToDictionary(cell => cell.Address);
        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        var reopened = Read(saved);
        AssertCalculated(reopened, "C4", "=A2+$A2+A$1+$A$1", "22");
        AssertCalculated(reopened, "D4", "=B2+$A2+B$1+$A$1", "17");
        AssertCalculated(reopened, "C1", "=D4+1", "18", readOnly: false);
        AssertCalculated(reopened, "D1", "=SUM(C3:D4)", "49", readOnly: false);
        foreach (var address in new[] { "C1", "D1", "C3", "D3", "C4", "D4" })
            Assert.Equal(preview[address], reopened[address]);
        Assert.Equal(originalMarkup, SharedMarkup(saved, out var savedCacheCount));
        Assert.Equal(0, savedCacheCount);
    }

    [Fact]
    public void TranslatesQuotedSheetRangesAcrossAnOrdinaryFormulaOverride()
    {
        using var workbook = CreateWorkbook(
            [Cell("A1", "1"), Cell("B1", "99", "SUM('Sheet1'!A1 : $A1)&\"[A1]\"", "B1:B3", "1"),
             Cell("A2", "2"), Cell("B2", "99", "A2+3"), Cell("A3", "3"), Cell("B3", "99", shared: "01")]);

        var cells = Read(workbook);
        AssertCalculated(cells, "B1", "=SUM('Sheet1'!A1 : $A1)&\"[A1]\"", "1[A1]", readOnly: true);
        AssertCalculated(cells, "B2", "=A2+3", "5", readOnly: true);
        AssertCalculated(cells, "B3", "=SUM('Sheet1'!A3 : $A3)&\"[A1]\"", "3[A1]", readOnly: true);
    }

    [Theory]
    [InlineData("B1", false)]
    [InlineData("B1", true)]
    [InlineData("B2", false)]
    [InlineData("B2", true)]
    public void EditsMasterOrFollowerAndNormalizesOnlyItsGroup(string address, bool formula)
    {
        using var workbook = CreateWorkbook(
            [Cell("A1", "5"), Cell("B1", "77", "A1+$A$1", "B1:B2", "1"), Cell("C1", "77", "A1*2", "C1:C2", "2"),
             Cell("A2", "3"), Cell("B2", "88", shared: "01"), Cell("C2", "88", shared: "2"),
             Cell("D2", "99", "SUM(B1:B2)")]);
        var original = Assert.Single(BrowserWorkbook.Read(workbook));
        Assert.Empty(original.ReadOnlyRanges);
        Assert.All(original.Cells, cell => Assert.False(cell.ReadOnly));
        var otherGroup = SharedMarkup(workbook, out _).Where(markup => markup.StartsWith('C')).ToArray();
        var originalBytes = workbook.ToArray();

        BrowserChange[] changes = [new("Sheet1", address, formula ? "=A1+4" : "9", Formula: formula)];
        workbook.Position = 0;
        var preview = BrowserWorkbook.Preview(workbook, changes).Single().Cells.ToDictionary(cell => cell.Address);
        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        var reopened = Read(saved);
        foreach (var target in new[] { "B1", "B2", "C1", "C2", "D2" })
            Assert.Equal(preview[target], reopened[target]);

        var sibling = address == "B1" ? "B2" : "B1";
        Assert.Equal(formula ? "=A1+4" : null, reopened[address].Formula);
        Assert.Equal("9", reopened[address].Value);
        Assert.Equal(formula, reopened[address].Calculated);
        AssertCalculated(reopened, sibling, sibling == "B1" ? "=A1+$A$1" : "=A2+$A$1", sibling == "B1" ? "10" : "8");
        AssertCalculated(reopened, "D2", "=SUM(B1:B2)", sibling == "B1" ? "19" : "17");
        Assert.Equal(otherGroup, SharedMarkup(saved, out _));
        Assert.Equal(originalBytes, workbook.ToArray());

        // Cell history sends the displayed old formula through the same save path.
        saved.Position = 0;
        var originalCell = Assert.Single(original.Cells, cell => cell.Address == address);
        using var restored = BrowserWorkbook.Apply(saved, [new("Sheet1", address, originalCell.Formula!, Formula: true)]);
        Assert.Equal(originalCell, Read(restored)[address]);
        Assert.Equal(otherGroup, SharedMarkup(restored, out _));
    }

    [Fact]
    public void AppliesMultipleValueEditsAndSiblingFormattingInOneGroup()
    {
        using var workbook = CreateWorkbook(
            [Cell("A1", "5"), Cell("B1", "77", "A1+1", "B1:B3", "1"), Cell("B2", "88", shared: "1"),
             Cell("A3", "7"), Cell("B3", "99", shared: "1")]);

        using var saved = BrowserWorkbook.Apply(workbook,
            [new("Sheet1", "B2", "=2+2", Formula: true), new("Sheet1", "B1", ""),
             new("Sheet1", "B3", "", Format: new(Bold: true), FormatOnly: true)]);
        var cells = Read(saved);
        Assert.False(cells.ContainsKey("B1"));
        AssertCalculated(cells, "B2", "=2+2", "4");
        AssertCalculated(cells, "B3", "=A3+1", "8");
        Assert.True(cells["B3"].Format?.Bold);
        Assert.Empty(SharedMarkup(saved, out _));
    }

    [Fact]
    public void PreservesNativeGroupForFormattingAndAnUnchangedFormula()
    {
        using var workbook = CreateWorkbook(
            [Cell("B1", "7", "7", "B1:B2", "1"), Cell("B2", "7", shared: "1")]);
        var markup = SharedMarkup(workbook, out var caches);
        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook,
            [new("Sheet1", "B1", "=7", Formula: true), new("Sheet1", "B2", "", Format: new(Bold: true), FormatOnly: true)]);
        var cells = Read(saved);
        AssertCalculated(cells, "B2", "=7", "7");
        Assert.True(cells["B2"].Format?.Bold);
        Assert.Equal(markup, SharedMarkup(saved, out var savedCaches));
        Assert.Equal(caches, savedCaches);
    }

    [Fact]
    public void NonBrowserWritesStillRejectSharedCells()
    {
        using var workbook = CreateWorkbook(
            [Cell("B1", "7", "7", "B1:B2", "1"), Cell("B2", "7", shared: "1")]);
        var bytes = workbook.ToArray();
        var error = Assert.Throws<InvalidOperationException>(() => ExcelWorkbook.MergeCells(bytes, bytes, 1,
            [new("B2", ExcelCellValue.String("replacement"))]));
        Assert.Contains("belongs to a shared formula", error.Message);
    }

    [Theory]
    [InlineData("gap")]
    [InlineData("override")]
    [InlineData("merge")]
    [InlineData("link")]
    [InlineData("validation")]
    [InlineData("protection")]
    [InlineData("unsafe translation")]
    public void KeepsTheEntireGroupReadOnlyWhenAnyMemberIsIneligible(string reason)
    {
        var master = Cell("B1", "77", reason == "unsafe translation" ? "A10000+1" : "A1+1", "B1:B2", "1");
        Cell[] cells = reason switch
        {
            "gap" => [master],
            "override" => [master, Cell("B2", "88", "42")],
            _ => [master, Cell("B2", "88", shared: "1")]
        };
        using var workbook = CreateWorkbook(cells, sheet =>
        {
            switch (reason)
            {
                case "merge":
                    sheet.AddChild(new MergeCells(new MergeCell { Reference = "B2:C2" }));
                    break;
                case "link":
                    sheet.AddChild(new Hyperlinks(new Hyperlink { Reference = "B2", Location = "Sheet1!A1" }));
                    break;
                case "validation":
                    sheet.AddChild(new DataValidations(new DataValidation(new Formula1("\"Yes,No\""))
                        { Type = DataValidationValues.List, SequenceOfReferences = new ListValue<StringValue> { InnerText = "B2" } }));
                    break;
                case "protection":
                    sheet.AddChild(new SheetProtection { Sheet = true });
                    break;
            }
        });
        Assert.All(Read(workbook).Values, cell => Assert.True(cell.ReadOnly));
        AssertRejectsEditing(workbook, "B1");
        AssertRejectsEditing(workbook, "B2");
    }

    [Fact]
    public void KeepsAnOversizedCompleteGroupReadOnly()
    {
        var cells = Enumerable.Range(1, 1_001).Select(row => row == 1
            ? Cell("B1", "0", "A1+1", "B1:B1001", "1")
            : Cell($"B{row}", "0", shared: "1")).ToArray();
        using var workbook = CreateWorkbook(cells);
        var original = Read(workbook);
        Assert.True(original["B1"].ReadOnly);
        Assert.True(original["B1001"].ReadOnly);
        AssertRejectsEditing(workbook, "B1");
    }

    [Theory]
    [InlineData("B1", "1", null, null)] // Follower outside the range.
    [InlineData("B1:B2", "bad", null, null)]
    [InlineData("B2:B3", "1", null, null)] // Master outside the range.
    [InlineData("B1:B2", "1", "99", null)] // Follower with its own formula text.
    [InlineData("B1:B2", "1", null, "metadata")]
    [InlineData("B1:B2", "1", null, "array")]
    [InlineData("B1:B2", "1", null, "dataTable")]
    [InlineData("B1:B2", "1", null, "overlap")]
    public void ExcludesMalformedOrUnsupportedGroups(string range, string group, string? follower, string? extra)
    {
        var member = Cell("B2", "88", follower, shared: group);
        if (extra == "metadata")
            member.CellMetaIndex = 1U;
        var partner = Cell("C2", "1");
        if (extra == "overlap")
            partner.CellFormula = new CellFormula("1") { FormulaType = CellFormulaValues.Shared, SharedIndex = 2, Reference = "B2:C2" };
        if (extra is "array" or "dataTable")
            partner.CellFormula = new CellFormula("1")
                { FormulaType = extra == "array" ? CellFormulaValues.Array : CellFormulaValues.DataTable, Reference = "B2:C2" };
        using var workbook = CreateWorkbook(
            [Cell("A1", "1"), Cell("B1", "77", "A1+1", range, group), Cell("C1", "86", "B1+1"),
             Cell("A2", "2"), member, partner, Cell("D2", "89", "IFERROR(B2,-1)")]);

        var original = Read(workbook);
        Assert.True(original["B1"].ReadOnly);
        Assert.True(original["B2"].ReadOnly);
        AssertRejectsEditing(workbook, "B1");
        Assert.Equal("77", original["B1"].Value);
        Assert.Equal("88", original["B2"].Value);
        workbook.Position = 0;
        var preview = BrowserWorkbook.Preview(workbook, [new("Sheet1", "A1", "10")]).Single().Cells
            .ToDictionary(cell => cell.Address);
        foreach (var address in new[] { "B1", "B2", "C1", "D2" })
        {
            Assert.False(original[address].Calculated);
            Assert.False(preview[address].Calculated);
            Assert.Empty(preview[address].Value);
        }
        Assert.Empty(original["C1"].Value);
        Assert.Empty(original["D2"].Value);
    }

    [Fact]
    public void SeparatesFormulaErrorsFromUnsupportedDependencies()
    {
        using var workbook = CreateWorkbook(
            [Cell("A1", "5"), Cell("B1", "1", "10/A1", "B1:B2", "1"), Cell("C1", "99", "IFERROR(B2,42)"),
             Cell("D1", "16", "INDIRECT(\"A1\")", "D1:D2", "2"), Cell("E1", "99", "IFERROR(D2,42)"),
             Cell("A2", "0"), Cell("B2", "2", shared: "1"), Cell("D2", "17", shared: "2"),
             Cell("F2", "18", shared: "3"), Cell("G2", "99", "IFERROR(F2,42)")]);
        var cells = Read(workbook);
        AssertCalculated(cells, "B2", "=10/A2", "#DIV/0!");
        Assert.Equal("error", cells["B2"].ResultType);
        AssertCalculated(cells, "C1", "=IFERROR(B2,42)", "42", readOnly: false);
        foreach (var address in new[] { "D1", "D2", "E1", "F2", "G2" })
            Assert.False(cells[address].Calculated);
        Assert.Equal("17", cells["D2"].Value);
        Assert.Equal("18", cells["F2"].Value);
        Assert.Empty(cells["E1"].Value);
        Assert.Empty(cells["G2"].Value);
    }

    [Theory]
    [InlineData("B1::B2", null)]
    [InlineData("B1:B2", "B2")]
    public void RejectsUnreadableSharedMasterDefinitions(string firstRange, string? secondRange)
    {
        using var workbook = CreateWorkbook(
            [Cell("B1", "77", "1", firstRange, "1"), Cell("B2", "88", "2", secondRange, "1")]);
        Assert.Throws<InvalidDataException>(() => Read(workbook));
    }

    private static void AssertCalculated(Dictionary<string, BrowserCell> cells, string address, string formula,
        string value, bool readOnly = false)
    {
        var cell = cells[address];
        Assert.True(cell.Calculated);
        Assert.Equal(formula, cell.Formula);
        Assert.Equal(value, cell.Value);
        Assert.Equal(readOnly, cell.ReadOnly);
    }

    private static Dictionary<string, BrowserCell> Read(Stream workbook)
    {
        workbook.Position = 0;
        return BrowserWorkbook.Read(workbook).Single().Cells.ToDictionary(cell => cell.Address);
    }

    private static void AssertRejectsEditing(Stream workbook, string address)
    {
        BrowserChange[] changes = [new("Sheet1", address, "9")];
        workbook.Position = 0;
        var preview = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(workbook, changes));
        workbook.Position = 0;
        var save = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, changes));
        Assert.Contains($"Cell {address} requires Excel.", save.Message);
        Assert.Equal(save.Message, preview.Message);
    }

    private static string[] SharedMarkup(Stream workbook, out int cacheCount)
    {
        workbook.Position = 0;
        using var document = SpreadsheetDocument.Open(workbook, false);
        using var sheet = document.WorkbookPart!.WorksheetParts.Single().GetStream();
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var formulas = XDocument.Load(sheet).Descendants(ns + "f")
            .Where(formula => (string?)formula.Attribute("t") == "shared").ToArray();
        cacheCount = formulas.Count(formula => formula.Parent!.Element(ns + "v") is not null);
        return formulas.Select(formula => $"{(string?)formula.Parent!.Attribute("r")} {formula}").ToArray();
    }

    private static Cell Cell(string address, string cache, string? text = null, string? range = null, string? shared = null)
    {
        var cell = new Cell { CellReference = address, CellValue = new CellValue(cache) };
        if (text is not null || shared is not null)
        {
            var formula = text is null ? new CellFormula() : new CellFormula(text);
            if (shared is not null)
            {
                formula.FormulaType = CellFormulaValues.Shared;
                formula.SharedIndex = new UInt32Value { InnerText = shared };
            }
            if (range is not null)
                formula.Reference = range;
            cell.CellFormula = formula;
        }
        return cell;
    }

    private static MemoryStream CreateWorkbook(Cell[] cells, Action<Worksheet>? configure = null)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            var worksheet = workbook.AddNewPart<WorksheetPart>();
            var rows = cells.GroupBy(cell => uint.Parse(
                string.Concat(cell.CellReference!.Value!.SkipWhile(char.IsAsciiLetter)), CultureInfo.InvariantCulture));
            worksheet.Worksheet = new Worksheet(new SheetData(rows.Select(row => new Row(row) { RowIndex = row.Key })));
            configure?.Invoke(worksheet.Worksheet);
            workbook.Workbook = new Workbook(new Sheets(new Sheet
                { Id = workbook.GetIdOfPart(worksheet), SheetId = 1U, Name = "Sheet1" }));
        }
        stream.Position = 0;
        return stream;
    }
}
