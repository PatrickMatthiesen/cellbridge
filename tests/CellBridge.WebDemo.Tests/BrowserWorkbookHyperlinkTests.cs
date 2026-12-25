using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookHyperlinkTests
{
    [Fact]
    public void ReadsOnlySingleCellLinksToVisibleWorksheetsWithinTheBrowserGrid()
    {
        using var workbook = CreateWorkbook();
        var sheets = BrowserWorkbook.Read(workbook);
        Assert.Equal(["Atlas", "Field log's!"], sheets.Select(sheet => sheet.Name));
        var source = sheets[0];
        Assert.Equal([
            new BrowserInternalLink("A1", "Field log's!", "DX10000"),
            new BrowserInternalLink("C1", "Atlas", "B2"),
        ], Assert.IsType<BrowserInternalLink[]>(source.Layout.InternalLinks));
        Assert.True(Assert.Single(source.Cells, cell => cell.Address == "A1").ReadOnly);
        Assert.Contains(new BrowserReadOnlyRange(1, 3, 1, 3), source.ReadOnlyRanges);
        Assert.Contains(new BrowserReadOnlyRange(1, 4, 1, 4), source.ReadOnlyRanges);
        var json = JsonSerializer.Serialize(sheets, JsonSerializerOptions.Web);
        Assert.DoesNotContain("untrusted.example", json);
        Assert.DoesNotContain("Hidden source", json);
        Assert.DoesNotContain("Very hidden source", json);
    }

    [Theory]
    [InlineData("A1")]
    [InlineData("C1")]
    [InlineData("D1")]
    public void ProtectsSupportedAndUnsupportedHyperlinkCells(string address)
    {
        using var workbook = CreateWorkbook();
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, [new("Atlas", address, "edit")]));
    }

    private static MemoryStream CreateWorkbook()
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            workbook.Workbook = new Workbook(new Sheets());
            var source = AddSheet(workbook, 1, "Atlas");
            AddSheet(workbook, 2, "Field log's!");
            AddSheet(workbook, 3, "Hidden source", SheetStateValues.Hidden);
            AddSheet(workbook, 4, "Very hidden source", SheetStateValues.VeryHidden);
            source.Worksheet!.GetFirstChild<SheetData>()!.Append(new Row(new Cell
            {
                CellReference = "A1", DataType = CellValues.InlineString, InlineString = new InlineString(new Text("Field log"))
            }) { RowIndex = 1U });
            source.Worksheet.Append(new MergeCells(new MergeCell { Reference = "A1:B1" }));
            var external = source.AddHyperlinkRelationship(new Uri("https://untrusted.example"), true);
            source.Worksheet.Append(new Hyperlinks(
                Link("A1", "'field log''s!'!$dx$10000"),
                Link("B1", "Atlas!A2"),
                Link("C1", "atlas!b2"),
                new Hyperlink { Reference = "D1", Location = "Atlas!A1", Id = external.Id },
                Link("E1", "'Hidden source'!A1"),
                Link("F1", "'Very hidden source'!A1"),
                Link("G1", "'[Other.xlsx]Atlas'!A1"),
                Link("H1", "https://untrusted.example!A1"),
                Link("I1", "Atlas!A10001"),
                Link("J1", "Atlas!DY1"),
                Link("K1", "Atlas!A1:B2"),
                Link("L1", "NamedRange"),
                Link("M1:N1", "Atlas!A2"),
                Link("O1", "Atlas!A2"),
                Link("O1", "Atlas!A3"),
                Link("A10001", "Atlas!A1"),
                Link("P1", "'Field log's!'!A1")));
        }
        stream.Position = 0;
        return stream;
    }

    private static Hyperlink Link(string reference, string location) => new() { Reference = reference, Location = location };

    private static WorksheetPart AddSheet(WorkbookPart workbook, uint id, string name, SheetStateValues? state = null)
    {
        var part = workbook.AddNewPart<WorksheetPart>();
        part.Worksheet = new Worksheet(new SheetData());
        var sheet = new Sheet { Name = name, SheetId = id, Id = workbook.GetIdOfPart(part) };
        if (state.HasValue)
            sheet.State = state.Value;
        workbook.Workbook!.Sheets!.Append(sheet);
        return part;
    }
}
