using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookDropdownTests
{
    [Fact]
    public void AuthorsEditsAndRemovesDropdownWithRegularSavesAfterReload()
    {
        using var workbook = CreateWorkbook();
        using var authored = Edit(workbook, "setDropdown", "B2:C3", "Open\r\nDone\r\nChoice \"A\"\r\n001");

        var view = Assert.Single(BrowserWorkbook.Read(authored));
        Assert.False(view.ReadOnly);
        Assert.True(view.Layout.CanEditDropdowns);
        var input = Assert.Single(view.Layout.Validations!);
        Assert.True(input.AllowBlank);
        Assert.Equal(["Open", "Done", "Choice \"A\"", "001"], Assert.IsType<string[]>(input.Choices));
        Assert.Equal(new BrowserReadOnlyRange(2, 2, 3, 3), Assert.Single(input.Ranges));

        workbook.Position = authored.Position = 0;
        using (var original = SpreadsheetDocument.Open(workbook, false))
        using (var native = SpreadsheetDocument.Open(authored, false))
        {
            Assert.Empty(new OpenXmlValidator().Validate(native));
            Assert.Equal(Worksheet(original).GetFirstChild<SheetData>()!.OuterXml,
                Worksheet(native).GetFirstChild<SheetData>()!.OuterXml);
            Assert.Equal(original.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.OuterXml,
                native.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.OuterXml);
            var validation = Assert.Single(Validations(native).Elements<DataValidation>());
            Assert.Equal(1U, Validations(native).Count!.Value);
            Assert.Equal(DataValidationValues.List, validation.Type!.Value);
            Assert.Equal("\"Open,Done,Choice \"\"A\"\",001\"", validation.Formula1!.Text);
            Assert.True(validation.AllowBlank!.Value);
            Assert.False(validation.ShowDropDown!.Value);
            Assert.True(validation.ShowErrorMessage!.Value);
            Assert.Equal(DataValidationErrorStyleValues.Stop, validation.ErrorStyle!.Value);
        }

        Assert.Throws<InvalidDataException>(() => Save(authored, new("Inputs", "B2", "Invalid")));
        Assert.Throws<InvalidDataException>(() => Save(authored, new("Inputs", "B2", "=\"Open\"", Formula: true)));
        using var saved = Save(authored, new("Inputs", "B2", "Choice \"A\""), new("Inputs", "C3", "001"),
            new("Inputs", "A2", "Unrestricted"));
        var cells = Assert.Single(BrowserWorkbook.Read(saved)).Cells;
        Assert.Equal("Choice \"A\"", Assert.Single(cells, cell => cell.Address == "B2").Value);
        Assert.Equal("Unrestricted", Assert.Single(cells, cell => cell.Address == "A2").Value);
        Assert.Equal("string", Assert.Single(cells, cell => cell.Address == "C3").RawType);
        using var cleared = Save(saved, new("Inputs", "C3", ""));

        var invalidReplacement = Assert.Throws<InvalidDataException>(() => Edit(cleared, "setDropdown", "B2:C3", "Open\nDone"));
        Assert.Contains("B2", invalidReplacement.Message);
        using var updated = Edit(cleared, "setDropdown", "B2:C3", "Choice \"A\"\nClosed");
        var updatedInput = Assert.Single(Assert.Single(BrowserWorkbook.Read(updated)).Layout.Validations!);
        Assert.Equal(["Choice \"A\"", "Closed"], Assert.IsType<string[]>(updatedInput.Choices));
        Assert.Throws<InvalidDataException>(() => Save(updated, new("Inputs", "B2", "Done")));

        using var removed = Edit(updated, "removeDropdown", "B2:C3");
        Assert.Null(Assert.Single(BrowserWorkbook.Read(removed)).Layout.Validations);
        using var unrestricted = Save(removed, new("Inputs", "B2", "Custom"));
        using var reopened = SpreadsheetDocument.Open(unrestricted, false);
        Assert.Null(Worksheet(reopened).GetFirstChild<DataValidations>());
        Assert.Empty(new OpenXmlValidator().Validate(reopened));
    }

    [Fact]
    public void PreservesImportedPromptsAndUnrelatedRulesWhenChangingExistingLiteralOptions()
    {
        using var workbook = CreateWorkbook(sheet => sheet.AddChild(new DataValidations(new DataValidation(new Formula1("\"Open,Done\""))
        {
            Type = DataValidationValues.List,
            SequenceOfReferences = new ListValue<StringValue> { InnerText = "B2:B3" },
            ShowInputMessage = true,
            PromptTitle = "Status",
            Prompt = "Choose a status.",
            ErrorTitle = "Status required",
            Error = "Choose an available status.",
            ErrorStyle = DataValidationErrorStyleValues.Warning
        }, NumberRule("E2:E3")) { Count = 2, XWindow = 3 }));
        using var edited = Edit(workbook, "setDropdown", "B2:B3", "Open\nClosed");

        workbook.Position = 0;
        using (var original = SpreadsheetDocument.Open(workbook, false))
        using (var changed = SpreadsheetDocument.Open(edited, false))
        {
            Assert.Empty(new OpenXmlValidator().Validate(changed));
            var validations = Validations(changed);
            Assert.Equal(2U, validations.Count!.Value);
            Assert.Equal(3U, validations.XWindow!.Value);
            var rule = validations.Elements<DataValidation>().First();
            Assert.True(rule.ShowInputMessage!.Value);
            Assert.Equal("Status", rule.PromptTitle!.Value);
            Assert.Equal("Choose a status.", rule.Prompt!.Value);
            Assert.Equal("Status required", rule.ErrorTitle!.Value);
            Assert.Equal("Choose an available status.", rule.Error!.Value);
            Assert.Equal(DataValidationErrorStyleValues.Stop, rule.ErrorStyle!.Value);
            Assert.Equal(Validations(original).Elements<DataValidation>().Last().OuterXml,
                validations.Elements<DataValidation>().Last().OuterXml);
        }

        using var removed = Edit(edited, "removeDropdown", "B2:B3");
        using var native = SpreadsheetDocument.Open(removed, false);
        Assert.Equal(1U, Validations(native).Count!.Value);
        Assert.Equal(DataValidationValues.Whole, Assert.Single(Validations(native).Elements<DataValidation>()).Type!.Value);
        Assert.Empty(new OpenXmlValidator().Validate(native));
    }

    [Theory]
    [InlineData("B2", "B2:B3")]
    [InlineData("B2:C3", "B2:B3")]
    [InlineData("B3:C4", "B2:B3")]
    [InlineData("B2:B3", "B2:B3 D2:D3")]
    public void RejectsPartialOrMultirangeReplacementAndRemoval(string selected, string references)
    {
        using var workbook = CreateWorkbook(sheet => sheet.AddChild(new DataValidations(ListRule(references))));
        Assert.Contains("overlaps", Assert.Throws<InvalidDataException>(() => Edit(workbook, "setDropdown", selected, "Open")).Message);
        Assert.Contains("overlaps", Assert.Throws<InvalidDataException>(() => Edit(workbook, "removeDropdown", selected)).Message);
    }

    [Fact]
    public void AddsDisjointRuleAndRejectsReplacingNumericAndNamedRules()
    {
        using var workbook = CreateWorkbook(
            sheet => sheet.AddChild(new DataValidations(NumberRule("E2"), ListRule("F2", "Statuses"))),
            new DefinedName("Inputs!$B$2") { Name = "Statuses" });
        foreach (var range in new[] { "E2", "F2" })
        {
            Assert.Contains("overlaps", Assert.Throws<InvalidDataException>(() => Edit(workbook, "setDropdown", range, "Open")).Message);
            Assert.Contains("overlaps", Assert.Throws<InvalidDataException>(() => Edit(workbook, "removeDropdown", range)).Message);
        }

        using var authored = Edit(workbook, "setDropdown", "B2:B3", "Open\nClosed");
        workbook.Position = 0;
        using var original = SpreadsheetDocument.Open(workbook, false);
        using var changed = SpreadsheetDocument.Open(authored, false);
        Assert.Equal(3U, Validations(changed).Count!.Value);
        Assert.Equal(Validations(original).Elements<DataValidation>().Select(rule => rule.OuterXml),
            Validations(changed).Elements<DataValidation>().Take(2).Select(rule => rule.OuterXml));
        Assert.Empty(new OpenXmlValidator().Validate(changed));
    }

    [Fact]
    public void RejectsDropdownAuthoringOnUneditableRangesAndComplexSheets()
    {
        using var simple = CreateWorkbook();
        Assert.Contains("D2", Assert.Throws<InvalidDataException>(() => Edit(simple, "setDropdown", "D2", "2")).Message);
        Assert.Contains("rectangular", Assert.Throws<InvalidDataException>(() => Edit(simple, "setDropdown", "A1 C1", "Open")).Message);
        Assert.Contains("rectangular", Assert.Throws<InvalidDataException>(() => Edit(simple, "setDropdown", "A10001", "Open")).Message);
        Assert.Contains("10000", Assert.Throws<InvalidDataException>(() => Edit(simple, "setDropdown", "A1:B10000", "Open")).Message);

        using var merged = CreateWorkbook(sheet => sheet.AddChild(new MergeCells(new MergeCell { Reference = "F2:G2" })));
        var mergedView = Assert.Single(BrowserWorkbook.Read(merged));
        Assert.False(mergedView.ReadOnly);
        Assert.False(mergedView.Layout.CanEditDropdowns);
        Assert.Throws<InvalidDataException>(() => Edit(merged, "setDropdown", "B2", "Open"));

        using var array = CreateWorkbook(sheet =>
        {
            var formula = Assert.Single(sheet.Descendants<CellFormula>());
            formula.FormulaType = CellFormulaValues.Array;
            formula.Reference = "D2:D3";
        });
        Assert.False(Assert.Single(BrowserWorkbook.Read(array)).ReadOnly);
        Assert.Throws<InvalidDataException>(() => Edit(array, "setDropdown", "B2", "Open"));

        using var unsupported = CreateWorkbook(sheet => sheet.AddChild(new DataValidations(ListRule("F2", "A2:A3"))));
        Assert.True(Assert.Single(BrowserWorkbook.Read(unsupported)).ReadOnly);
        Assert.Throws<InvalidDataException>(() => Edit(unsupported, "setDropdown", "B2", "Open"));

        using var locked = CreateWorkbook(sheet => sheet.AddChild(new SheetProtection { Sheet = true }));
        Assert.Throws<InvalidDataException>(() => Edit(locked, "setDropdown", "B2", "Open"));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("Open,Closed")]
    [InlineData("Open\n\nClosed")]
    [InlineData("Open\tClosed")]
    public void RejectsInvalidOptionText(string? options)
    {
        using var workbook = CreateWorkbook();
        Assert.Contains("option", Assert.Throws<InvalidDataException>(() => Edit(workbook, "setDropdown", "C2", options)).Message);
    }

    [Fact]
    public void EnforcesSerializedLengthAndValidationCountLimits()
    {
        using var workbook = CreateWorkbook();
        var fullLength = new string('X', 253) + "\"";
        using var authored = Edit(workbook, "setDropdown", "C2", fullLength);
        var rule = Assert.Single(Assert.Single(BrowserWorkbook.Read(authored)).Layout.Validations!);
        Assert.Equal(fullLength, Assert.Single(rule.Choices!));
        Assert.Contains("255", Assert.Throws<InvalidDataException>(() =>
            Edit(workbook, "setDropdown", "C2", fullLength + "X")).Message);

        using var full = CreateWorkbook(sheet =>
        {
            var rules = Enumerable.Range(1, 64).Select(row => ListRule($"F{row}")).ToArray();
            sheet.AddChild(new DataValidations(rules) { Count = 64 });
        });
        Assert.Contains("limit", Assert.Throws<InvalidDataException>(() => Edit(full, "setDropdown", "C2", "Open")).Message);
        using var updated = Edit(full, "setDropdown", "F1", "Closed");
        Assert.False(Assert.Single(BrowserWorkbook.Read(updated)).ReadOnly);
    }

    private static MemoryStream CreateWorkbook(Action<Worksheet>? configure = null, DefinedName? name = null)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            var styles = book.AddNewPart<WorkbookStylesPart>();
            styles.Stylesheet = BrowserWorkbook.CreateDefaultStylesheet();
            styles.Stylesheet.CellFormats!.Append(new CellFormat { FormatId = 0U, NumberFormatId = 0U, ApplyAlignment = true,
                Alignment = new Alignment { Horizontal = HorizontalAlignmentValues.Right } });
            styles.Stylesheet.CellFormats.Count = 2;
            var part = book.AddNewPart<WorksheetPart>();
            part.Worksheet = new Worksheet(new SheetData(new Row(
                new Cell { CellReference = "A2", DataType = CellValues.InlineString, InlineString = new InlineString(new Text("Label")) },
                new Cell { CellReference = "B2", DataType = CellValues.InlineString, InlineString = new InlineString(new Text("Open")), StyleIndex = 1U },
                new Cell { CellReference = "D2", CellFormula = new CellFormula("1+1"), CellValue = new CellValue("2") })
            { RowIndex = 2U }));
            book.Workbook = new Workbook(new Sheets(new Sheet { Id = book.GetIdOfPart(part), SheetId = 1U, Name = "Inputs" }));
            if (name is not null)
                book.Workbook.AddChild(new DefinedNames(name));
            configure?.Invoke(part.Worksheet);
        }
        stream.Position = 0;
        return stream;
    }

    private static DataValidation ListRule(string range, string formula = "\"Open,Done\"") => new(new Formula1(formula))
    {
        Type = DataValidationValues.List,
        SequenceOfReferences = new ListValue<StringValue> { InnerText = range }
    };

    private static DataValidation NumberRule(string range) => new(new Formula1("1"), new Formula2("9"))
    {
        Type = DataValidationValues.Whole,
        SequenceOfReferences = new ListValue<StringValue> { InnerText = range }
    };

    private static MemoryStream Edit(Stream input, string kind, string range, string? options = null)
    {
        input.Position = 0;
        return BrowserWorkbook.Author(input, new(kind, "Inputs", range, Name: options));
    }

    private static MemoryStream Save(Stream input, BrowserChange change, params BrowserChange[] additional)
    {
        input.Position = 0;
        return BrowserWorkbook.Apply(input, [change, .. additional]);
    }

    private static Worksheet Worksheet(SpreadsheetDocument document) => document.WorkbookPart!.WorksheetParts.Single().Worksheet!;

    private static DataValidations Validations(SpreadsheetDocument document) => Worksheet(document).GetFirstChild<DataValidations>()!;
}
