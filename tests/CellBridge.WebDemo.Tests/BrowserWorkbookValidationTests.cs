using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookValidationTests
{
    [Fact]
    public void ReadsAndPersistsValidatedMergeAnchorsWithTheirOriginalRules()
    {
        using var workbook = CreateWorkbook();
        var original = BrowserWorkbook.Read(workbook)[0];
        Assert.False(original.ReadOnly);
        Assert.True(original.Layout.ValidatedInputsOnly);
        Assert.Collection(original.Layout.Validations!,
            list =>
            {
                Assert.Equal(["All sites", "North", "123"], Assert.IsType<string[]>(list.Choices));
                Assert.Equal(new BrowserReadOnlyRange(10, 2, 10, 2), Assert.Single(list.Ranges));
            },
            whole =>
            {
                Assert.Equal(0, whole.Minimum);
                Assert.Equal(30, whole.Maximum);
                Assert.Equal("Minimum contrast", whole.Prompt);
            });
        Assert.All(original.Cells.Where(cell => cell.Address is "B10" or "F10"), cell => Assert.False(cell.ReadOnly));
        Assert.All(original.Cells.Where(cell => cell.Address is "A10" or "C10"), cell => Assert.True(cell.ReadOnly));
        Assert.DoesNotContain(original.ReadOnlyRanges, range => range.StartColumn <= 2 && range.EndColumn >= 2 &&
            range.StartRow <= 10 && range.EndRow >= 10);
        Assert.Contains(new BrowserReadOnlyRange(10, 3, 10, 4), original.ReadOnlyRanges);

        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, [new("Atlas", "B10", "123"), new("Atlas", "F10", "30")]);
        var reopened = BrowserWorkbook.Read(saved)[0];
        Assert.Equal("123", Assert.Single(reopened.Cells, cell => cell.Address == "B10").Value);
        Assert.Equal("30", Assert.Single(reopened.Cells, cell => cell.Address == "F10").Value);
        Assert.Equal(original.Layout.Merges, reopened.Layout.Merges);

        workbook.Position = saved.Position = 0;
        using var before = SpreadsheetDocument.Open(workbook, false);
        using var after = SpreadsheetDocument.Open(saved, false);
        Assert.Equal(before.WorkbookPart!.Workbook!.DefinedNames!.OuterXml, after.WorkbookPart!.Workbook!.DefinedNames!.OuterXml);
        var beforeSheet = before.WorkbookPart.WorksheetParts.First().Worksheet!;
        var afterSheet = after.WorkbookPart.WorksheetParts.First().Worksheet!;
        Assert.Equal(beforeSheet.GetFirstChild<DataValidations>()!.OuterXml, afterSheet.GetFirstChild<DataValidations>()!.OuterXml);
        Assert.Equal(CellValues.InlineString, afterSheet.Descendants<Cell>().Single(cell => cell.CellReference == "B10").DataType!.Value);
    }

    [Theory]
    [InlineData("B10", "Unknown", false)]
    [InlineData("B10", "", false)]
    [InlineData("F10", "", false)]
    [InlineData("F10", "1.5", false)]
    [InlineData("F10", "-1", false)]
    [InlineData("F10", "31", false)]
    [InlineData("B10", "=\"North\"", true)]
    [InlineData("F10", "=1+2", true)]
    [InlineData("J1", "=SUM('Site choices'!A1:A3)", true)]
    [InlineData("C10", "North", false)]
    [InlineData("B11", "North", false)]
    [InlineData("A10", "Other content", false)]
    [InlineData("A11", "Other content", false)]
    public void RejectsInvalidAndProtectedEdits(string address, string value, bool formula)
    {
        using var workbook = CreateWorkbook();
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, [new("Atlas", address, value, formula)]));
    }

    [Theory]
    [InlineData("OFFSET('Site choices'!$A$1,0,0,3,1)")]
    [InlineData("'[Other.xlsx]Site choices'!$A$1:$A$3")]
    [InlineData("'Site choices'!A1:A3")]
    public void UnsupportedNamedSourcesLeaveTheSheetReadOnly(string source)
    {
        using var workbook = CreateWorkbook(source);
        Assert.True(BrowserWorkbook.Read(workbook)[0].ReadOnly);
        workbook.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, [new("Atlas", "F10", "20")]));
    }

    [Fact]
    public void ApplyAndPreviewRejectChangesToTheSourceAndItsInputTogether()
    {
        using var workbook = CreateWorkbook();
        BrowserChange[] changes = [new("Atlas", "B10", "North"), new("Site choices", "A2", "West")];
        var apply = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, changes));
        workbook.Position = 0;
        var preview = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(workbook, changes));
        Assert.Equal(apply.Message, preview.Message);
    }

    [Fact]
    public void ValidatesAndSavesTheFarCorner()
    {
        using var workbook = CreateWorkbook();
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            var worksheet = document.WorkbookPart!.WorksheetParts.First().Worksheet!;
            var rule = worksheet.GetFirstChild<DataValidations>()!.Elements<DataValidation>().Last();
            rule.SequenceOfReferences = new ListValue<StringValue> { InnerText = "DX10000:DY10001" };
        }

        workbook.Position = 0;
        var layout = BrowserWorkbook.Read(workbook)[0].Layout;
        Assert.Equal(new BrowserReadOnlyRange(10000, 128, 10000, 128), Assert.Single(layout.Validations![1].Ranges));
        workbook.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, [new("Atlas", "DX10000", "31")]));
        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, [new("Atlas", "DX10000", "30")]);
        Assert.Equal("30", Assert.Single(BrowserWorkbook.Read(saved)[0].Cells, cell => cell.Address == "DX10000").Value);
    }

    [Fact]
    public void RejectsFormattingAndKeepsProtectedInputsReadOnly()
    {
        using var workbook = CreateWorkbook();
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook,
            [new("Atlas", "B10", "", Format: new(Bold: true), FormatOnly: true)]));
        using var protectedWorkbook = CreateWorkbook(protectedSheet: true);
        Assert.True(BrowserWorkbook.Read(protectedWorkbook)[0].ReadOnly);
        protectedWorkbook.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(protectedWorkbook, [new("Atlas", "B10", "North")]));
    }

    private static MemoryStream CreateWorkbook(string source = "'Site choices'!$A$1:$A$3", bool protectedSheet = false)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            workbook.Workbook = new Workbook(new Sheets(), new DefinedNames(new DefinedName(source) { Name = "SiteChoices" }));
            var atlas = AddSheet(workbook, 1, "Atlas", new Row(
                TextCell("A10", "Label"), TextCell("B10", "All sites"), new Cell { CellReference = "C10" },
                new Cell { CellReference = "F10", CellValue = new CellValue("10") }) { RowIndex = 10U });
            if (protectedSheet)
                atlas.Append(new SheetProtection { Sheet = true });
            atlas.Append(new MergeCells(new MergeCell { Reference = "B10:D11" }, new MergeCell { Reference = "F10:H11" }));
            atlas.Append(new DataValidations(
                new DataValidation(new Formula1("SiteChoices"))
                {
                    Type = DataValidationValues.List,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "B10" }
                },
                new DataValidation(new Formula1("0"), new Formula2("30"))
                {
                    Type = DataValidationValues.Whole,
                    ShowInputMessage = true,
                    Prompt = "Minimum contrast",
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "F10" }
                }) { Count = 2 });
            AddSheet(workbook, 2, "Site choices", new Row(TextCell("A1", "All sites")) { RowIndex = 1U },
                new Row(TextCell("A2", "North")) { RowIndex = 2U }, new Row(TextCell("A3", "123")) { RowIndex = 3U });
        }
        stream.Position = 0;
        return stream;
    }

    private static Worksheet AddSheet(WorkbookPart workbook, uint id, string name, params Row[] rows)
    {
        var part = workbook.AddNewPart<WorksheetPart>();
        part.Worksheet = new Worksheet(new SheetData(rows));
        workbook.Workbook!.Sheets!.Append(new Sheet { Id = workbook.GetIdOfPart(part), SheetId = id, Name = name });
        return part.Worksheet;
    }

    private static Cell TextCell(string address, string value) =>
        new() { CellReference = address, DataType = CellValues.InlineString, InlineString = new InlineString(new Text(value)) };
}
