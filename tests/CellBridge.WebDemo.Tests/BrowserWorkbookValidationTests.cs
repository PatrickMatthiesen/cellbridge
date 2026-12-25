using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookValidationTests
{
    [Fact]
    public void UpdatesAndRemovesAnExactMergedAnchorRuleWithItsMessages()
    {
        using var workbook = CreateWorkbook();
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            var sheet = document.WorkbookPart!.WorksheetParts.First().Worksheet!;
            var rule = sheet.GetFirstChild<DataValidations>()!.Elements<DataValidation>().Last();
            rule.PromptTitle = "Contrast";
            rule.ErrorTitle = "Check contrast";
            rule.Error = "Enter the required contrast.";
            rule.ErrorStyle = DataValidationErrorStyleValues.Warning;
            rule.ShowErrorMessage = true;
        }
        var edit = JsonSerializer.Deserialize<BrowserWorkbookEdit>("""
            {"kind":"setValidation","sheet":"Atlas","range":"F10",
             "validation":{"type":"decimal","allowBlank":true,"operator":"greaterThan","formula1":"9.5"}}
            """, JsonSerializerOptions.Web);
        Assert.NotNull(edit);
        workbook.Position = 0;
        using var updated = BrowserWorkbook.Author(workbook, edit);
        var layout = BrowserWorkbook.Read(updated)[0].Layout;
        Assert.True(layout.CanEditValidations);
        Assert.False(layout.CanEditDropdowns);
        var validation = layout.Validations![1];
        Assert.True(validation.Editable);
        Assert.True(validation.AllowBlank);
        Assert.Equal("decimal", validation.Type);
        Assert.Equal("greaterThan", validation.Operator);
        Assert.Equal("9.5", validation.Formula1);
        Assert.Null(validation.Formula2);
        Assert.Equal(new BrowserReadOnlyRange(10, 6, 10, 6), Assert.Single(validation.Ranges));
        Assert.Equal("Minimum contrast", validation.Prompt);
        Assert.Equal("Enter the required contrast.", validation.Error);

        workbook.Position = updated.Position = 0;
        using (var original = SpreadsheetDocument.Open(workbook, false))
        using (var changed = SpreadsheetDocument.Open(updated, false))
        {
            Assert.Empty(new OpenXmlValidator().Validate(changed));
            var before = original.WorkbookPart!.WorksheetParts.First().Worksheet!;
            var after = changed.WorkbookPart!.WorksheetParts.First().Worksheet!;
            Assert.Equal(before.GetFirstChild<SheetData>()!.OuterXml, after.GetFirstChild<SheetData>()!.OuterXml);
            Assert.Equal(before.GetFirstChild<MergeCells>()!.OuterXml, after.GetFirstChild<MergeCells>()!.OuterXml);
            var rules = after.GetFirstChild<DataValidations>()!.Elements<DataValidation>().ToArray();
            Assert.Equal(before.GetFirstChild<DataValidations>()!.Elements<DataValidation>().First().OuterXml, rules[0].OuterXml);
            Assert.Equal("Contrast", rules[1].PromptTitle!.Value);
            Assert.Equal("Check contrast", rules[1].ErrorTitle!.Value);
            Assert.Equal(DataValidationErrorStyleValues.Warning, rules[1].ErrorStyle!.Value);
            Assert.True(rules[1].ShowErrorMessage!.Value);
        }

        updated.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(updated, [new("Atlas", "F10", "9.5")]));
        updated.Position = 0;
        using var cleared = BrowserWorkbook.Apply(updated, [new("Atlas", "F10", "")]);
        using var removed = EditValidation(cleared, "F10");
        var remaining = Assert.Single(BrowserWorkbook.Read(removed)[0].Layout.Validations!);
        Assert.Equal("SiteChoices", remaining.SourceName);
        removed.Position = 0;
        using var unrestricted = BrowserWorkbook.Apply(removed, [new("Atlas", "F10", "Text")]);
        Assert.Equal("Text", Assert.Single(BrowserWorkbook.Read(unrestricted)[0].Cells, cell => cell.Address == "F10").Value);
    }

    [Theory]
    [InlineData("between", "2", "1", "3")]
    [InlineData("notBetween", "2", "0", "2")]
    [InlineData("equal", null, "1", "2")]
    [InlineData("notEqual", null, "0", "1")]
    [InlineData("lessThan", null, "0", "1")]
    [InlineData("lessThanOrEqual", null, "1", "2")]
    [InlineData("greaterThan", null, "2", "1")]
    [InlineData("greaterThanOrEqual", null, "1", "0")]
    public void AuthorsWholeNumberOperatorsAndEnforcesThemAfterReload(string comparison, string? second,
        string valid, string invalid)
    {
        using var workbook = CreateWorkbook();
        using var authored = EditValidation(workbook, "C8", new("whole", true, comparison, "1", second));
        var rule = BrowserWorkbook.Read(authored)[0].Layout.Validations![2];
        Assert.Equal("whole", rule.Type);
        Assert.Equal(comparison, rule.Operator);
        Assert.Equal(second, rule.Formula2);

        authored.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(authored, [new("Atlas", "C8", invalid)]));
        authored.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(authored, [new("Atlas", "C8", "1.5")]));
        authored.Position = 0;
        using var saved = BrowserWorkbook.Apply(authored, [new("Atlas", "C8", valid)]);
        Assert.Equal(valid, Assert.Single(BrowserWorkbook.Read(saved)[0].Cells, cell => cell.Address == "C8").Value);
    }

    [Fact]
    public void ChangesListChoicesAndReusesAnExistingNamedSource()
    {
        using var workbook = CreateWorkbook();
        using var literal = EditValidation(workbook, "B10", new("list", false, Choices: ["All sites", "New \"site\""]));
        var list = BrowserWorkbook.Read(literal)[0].Layout.Validations![0];
        Assert.True(list.LiteralList);
        Assert.Equal(["All sites", "New \"site\""], list.Choices!);
        literal.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(literal, [new("Atlas", "B10", "")]));
        literal.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(literal, [new("Atlas", "B10", "North")]));

        using var named = EditValidation(literal, "B10", new("list", true, SourceName: "SiteChoices"));
        list = BrowserWorkbook.Read(named)[0].Layout.Validations![0];
        Assert.False(list.LiteralList);
        Assert.Equal("SiteChoices", list.SourceName);
        Assert.Equal(["All sites", "North", "123"], list.Choices!);
        named.Position = 0;
        using var saved = BrowserWorkbook.Apply(named, [new("Atlas", "B10", "123")]);
        var cell = Assert.Single(BrowserWorkbook.Read(saved)[0].Cells, cell => cell.Address == "B10");
        Assert.Equal("string", cell.RawType);
        Assert.Equal("123", cell.Value);
    }

    [Fact]
    public void RejectsProtectedAndAmbiguousValidationChanges()
    {
        using var protectedWorkbook = CreateWorkbook(protectedSheet: true, mergeInputs: false);
        Assert.False(BrowserWorkbook.Read(protectedWorkbook)[0].Layout.CanEditValidations);
        var clearableNumber = new BrowserValidationEdit("whole", true, "between", "0", "30");
        Assert.Throws<InvalidDataException>(() => EditValidation(protectedWorkbook, "F10", clearableNumber));
        Assert.Throws<InvalidDataException>(() => EditValidation(protectedWorkbook, "F10"));

        using var lockedWorkbook = CreateWorkbook();
        using (var document = SpreadsheetDocument.Open(lockedWorkbook, true))
            document.WorkbookPart!.Workbook!.AddChild(new WorkbookProtection { LockStructure = true });
        Assert.Throws<InvalidDataException>(() => EditValidation(lockedWorkbook, "F10", clearableNumber));

        using var workbook = CreateMixedWorkbook();
        foreach (var address in new[] { "E7", "G7", "H7", "J7", "K8", "L7" })
            Assert.Contains(address, Assert.Throws<InvalidDataException>(() => EditValidation(workbook, address, clearableNumber)).Message);
        Assert.Contains("overlaps", Assert.Throws<InvalidDataException>(() =>
            EditValidation(workbook, "F10:H11", clearableNumber)).Message);
        Assert.Contains("overlaps", Assert.Throws<InvalidDataException>(() => EditValidation(workbook, "F10:H11")).Message);
        Assert.Contains("F10", Assert.Throws<InvalidDataException>(() =>
            EditValidation(workbook, "F10", clearableNumber with { Formula2 = "9" })).Message);
        Assert.Contains("C8", Assert.Throws<InvalidDataException>(() =>
            EditValidation(workbook, "C8", clearableNumber with { AllowBlank = false })).Message);
        Assert.Throws<InvalidDataException>(() => EditValidation(workbook, "F10", clearableNumber with { Formula1 = "SUM(A1:A5)" }));
        Assert.Throws<InvalidDataException>(() => EditValidation(workbook, "C8", new("list", true, SourceName: "Missing")));
        Assert.Throws<InvalidDataException>(() => EditValidation(workbook, "C8", new("list", true, Choices: ["A,B"])));

        workbook.Position = 0;
        using (var document = SpreadsheetDocument.Open(workbook, true))
            document.WorkbookPart!.WorksheetParts.First().Worksheet!.GetFirstChild<DataValidations>()!
                .Elements<DataValidation>().Last().SequenceOfReferences = new ListValue<StringValue> { InnerText = "F10 C8" };
        workbook.Position = 0;
        Assert.False(BrowserWorkbook.Read(workbook)[0].Layout.Validations![1].Editable);
        Assert.Contains("overlaps", Assert.Throws<InvalidDataException>(() => EditValidation(workbook, "F10")).Message);
    }

    private static MemoryStream EditValidation(Stream input, string range, BrowserValidationEdit? validation = null)
    {
        input.Position = 0;
        return BrowserWorkbook.Author(input, new(validation is null ? "removeValidation" : "setValidation",
            "Atlas", range, Validation: validation));
    }

    [Theory]
    [InlineData("B10", "123", "string", true)]
    [InlineData("B10", "124", "string", false)]
    [InlineData("B10", "123", "number", false)]
    [InlineData("B10", "", "string", false)]
    [InlineData("B10", "", null, true)]
    [InlineData("F10", "3", "string", false)]
    [InlineData("F10", "3.0000000000000000", "number", true)]
    [InlineData("F10", "31.000000000000000", "number", false)]
    public void ValidatesLiteralTypesAndOnlyTreatsClearedCellsAsBlank(string address, string value, string? literalType, bool valid)
    {
        using var workbook = CreateWorkbook();
        if (value.Length == 0)
        {
            using (var document = SpreadsheetDocument.Open(workbook, true))
                document.WorkbookPart!.WorksheetParts.First().Worksheet!.GetFirstChild<DataValidations>()!
                    .Elements<DataValidation>().First().AllowBlank = true;
            workbook.Position = 0;
        }
        BrowserChange[] changes = [new("Atlas", address, value, LiteralType: literalType)];
        if (!valid)
        {
            Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, changes));
            return;
        }

        using var saved = BrowserWorkbook.Apply(workbook, changes);
        var cells = BrowserWorkbook.Read(saved)[0].Cells;
        if (literalType is null)
            Assert.DoesNotContain(cells, cell => cell.Address == address && cell.RawType != "blank");
        else
        {
            var cell = Assert.Single(cells, cell => cell.Address == address);
            Assert.Equal(literalType, cell.RawType);
            Assert.Equal(value, cell.Value);
        }
    }

    [Fact]
    public void ReadsAndPersistsValidatedMergeAnchorsWithTheirOriginalRules()
    {
        using var workbook = CreateWorkbook();
        var original = BrowserWorkbook.Read(workbook)[0];
        Assert.False(original.ReadOnly);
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
        Assert.All(original.Cells.Where(cell => cell.Address is "A10" or "B10" or "F10"), cell => Assert.False(cell.ReadOnly));
        Assert.True(Assert.Single(original.Cells, cell => cell.Address == "C10").ReadOnly);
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

    [Fact]
    public void EditsOrdinaryCellsAndMergeAnchorsBesideValidatedAndNativeCells()
    {
        using var workbook = CreateMixedWorkbook();
        var original = BrowserWorkbook.Read(workbook)[0];
        Assert.False(original.ReadOnly);
        foreach (var address in new[] { "D7", "G7", "A10", "F10" })
            Assert.False(Assert.Single(original.Cells, cell => cell.Address == address).ReadOnly);
        foreach (var address in new[] { "H7", "J7", "K7", "K9", "L7" })
            Assert.True(Assert.Single(original.Cells, cell => cell.Address == address).ReadOnly);
        Assert.Contains(new BrowserReadOnlyRange(7, 5, 7, 6), original.ReadOnlyRanges);
        Assert.Contains(new BrowserReadOnlyRange(7, 11, 9, 11), original.ReadOnlyRanges);
        Assert.Equal(new BrowserInternalLink("H7", "Atlas", "A10", Editable: true), Assert.Single(original.Layout.InternalLinks!));

        BrowserChange[] changes =
        [
            new("Atlas", "D7", "Updated label", Format: new(Bold: true)),
            new("Atlas", "A10", "North"),
            new("Atlas", "G7", "=MATCH(A10,'Site choices'!A1:A3,0)", Formula: true),
            new("Atlas", "F10", "12.5"),
            new("Atlas", "J8", "", Format: new(Italic: true), FormatOnly: true)
        ];
        workbook.Position = 0;
        var preview = BrowserWorkbook.Preview(workbook, changes)[0];
        Assert.Equal("2", Assert.Single(preview.Cells, cell => cell.Address == "G7").Value);

        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        var reopened = BrowserWorkbook.Read(saved)[0];
        var label = Assert.Single(reopened.Cells, cell => cell.Address == "D7");
        Assert.Equal("Updated label", label.Value);
        Assert.True(label.Format?.Bold);
        Assert.True(Assert.Single(reopened.Cells, cell => cell.Address == "J8").Format?.Italic);
        Assert.Equal("2", Assert.Single(reopened.Cells, cell => cell.Address == "G7").Value);
        Assert.Equal("12.5", Assert.Single(reopened.Cells, cell => cell.Address == "F10").Value);

        workbook.Position = saved.Position = 0;
        using var before = SpreadsheetDocument.Open(workbook, false);
        using var after = SpreadsheetDocument.Open(saved, false);
        var beforeSheet = before.WorkbookPart!.WorksheetParts.First().Worksheet!;
        var afterSheet = after.WorkbookPart!.WorksheetParts.First().Worksheet!;
        Assert.Equal(ValidationXml(beforeSheet), ValidationXml(afterSheet));
        Assert.Equal(beforeSheet.GetFirstChild<MergeCells>()!.OuterXml, afterSheet.GetFirstChild<MergeCells>()!.OuterXml);
        Assert.Equal(beforeSheet.GetFirstChild<Hyperlinks>()!.OuterXml, afterSheet.GetFirstChild<Hyperlinks>()!.OuterXml);
        Assert.Equal(CellAt(beforeSheet, "J7").OuterXml, CellAt(afterSheet, "J7").OuterXml);
        foreach (var address in new[] { "K7", "K9", "L7" })
            Assert.Equal(CellAt(beforeSheet, address).CellFormula!.OuterXml, CellAt(afterSheet, address).CellFormula!.OuterXml);

        static Cell CellAt(Worksheet sheet, string address) =>
            Assert.Single(sheet.Descendants<Cell>(), cell => cell.CellReference == address);
    }

    [Theory]
    [InlineData("E7")]
    [InlineData("H7")]
    [InlineData("J7")]
    [InlineData("K7")]
    [InlineData("K8")]
    [InlineData("K9")]
    [InlineData("L7")]
    public void MixedSheetStillRejectsValueAndFormatEditsToRestrictedCells(string address)
    {
        using var workbook = CreateMixedWorkbook();
        var originalBytes = workbook.ToArray();
        foreach (var restricted in new BrowserChange[]
        {
            new("Atlas", address, "Edit"),
            new("Atlas", address, "", Format: new(Bold: true), FormatOnly: true)
        })
        {
            BrowserChange[] changes = [new("Atlas", "D7", "Discard this edit"), restricted];
            workbook.Position = 0;
            var apply = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, changes));
            workbook.Position = 0;
            var preview = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(workbook, changes));
            Assert.Equal(apply.Message, preview.Message);
        }
        Assert.Equal(originalBytes, workbook.ToArray());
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
    [InlineData("J1", "=INDIRECT(\"A10\")", true)]
    [InlineData("C10", "North", false)]
    [InlineData("B11", "North", false)]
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
        using var workbook = CreateWorkbook(mergeInputs: false);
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
        Assert.False(layout.Validations[1].Editable);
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
        using var protectedWorkbook = CreateWorkbook(protectedSheet: true, mergeInputs: false);
        Assert.True(BrowserWorkbook.Read(protectedWorkbook)[0].ReadOnly);
        protectedWorkbook.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(protectedWorkbook, [new("Atlas", "B10", "North")]));
    }

    [Fact]
    public void SavesLiteralChoicesAndDecimalBoundsWithTheirOriginalTypesAndRules()
    {
        using var workbook = CreateLiteralListWorkbook();
        var original = Assert.Single(BrowserWorkbook.Read(workbook));
        Assert.False(original.ReadOnly);
        Assert.False(Assert.Single(original.Cells, cell => cell.Address == "A8").ReadOnly);
        Assert.Collection(original.Layout.Validations!,
            list =>
            {
                Assert.True(list.LiteralList);
                Assert.Equal(["0", "10", "14"], Assert.IsType<string[]>(list.Choices));
            },
            list => Assert.Equal(["NONE", "001", "Choice \"A\""], Assert.IsType<string[]>(list.Choices)),
            rule =>
            {
                Assert.True(rule.Decimal);
                Assert.Equal(-0.25, rule.Minimum);
                Assert.Equal(0.99, rule.Maximum);
            });

        BrowserChange[] changes =
        [
            new("Inputs", "B2", "14.0"), new("Inputs", "B3", ""), new("Inputs", "D8", "001"),
            new("Inputs", "E8", "-.25"), new("Inputs", "F8", "9.9e-1"),
            new("Inputs", "A8", "Edited label"), new("Inputs", "A9", "=B2+E8", Formula: true),
            new("Inputs", "C8", "", Format: new(Bold: true), FormatOnly: true)
        ];
        workbook.Position = 0;
        var preview = Assert.Single(BrowserWorkbook.Preview(workbook, changes));
        Assert.Equal("13.75", Assert.Single(preview.Cells, cell => cell.Address == "A9").Value);

        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        var sheet = Assert.Single(BrowserWorkbook.Read(saved));
        Assert.Equal(("14", "number"), ReadValue("B2"));
        Assert.DoesNotContain(sheet.Cells, cell => cell.Address == "B3" && cell.RawType != "blank");
        Assert.Equal(("001", "string"), ReadValue("D8"));
        Assert.Equal(("-0.25", "number"), ReadValue("E8"));
        Assert.Equal(("0.99", "number"), ReadValue("F8"));
        Assert.Equal(("Edited label", "string"), ReadValue("A8"));
        var formula = Assert.Single(sheet.Cells, cell => cell.Address == "A9");
        Assert.Equal("=B2+E8", formula.Formula);
        Assert.Equal("13.75", formula.Value);
        Assert.False(formula.ReadOnly);
        Assert.True(Assert.Single(sheet.Cells, cell => cell.Address == "C8").Format?.Bold);

        saved.Position = 0;
        var savedBytes = saved.ToArray();
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(saved,
            [new("Inputs", "A8", "Discard this edit"), new("Inputs", "B2", "15")]));
        saved.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(saved,
            [new("Inputs", "B2", "", Format: new(Bold: true), FormatOnly: true)]));
        Assert.Equal(savedBytes, saved.ToArray());

        workbook.Position = saved.Position = 0;
        using var before = SpreadsheetDocument.Open(workbook, false);
        using var after = SpreadsheetDocument.Open(saved, false);
        Assert.Equal(ValidationXml(SingleWorksheet(before)), ValidationXml(SingleWorksheet(after)));
        Assert.Equal("B2+E8", Assert.Single(SingleWorksheet(after).Descendants<Cell>(),
            cell => cell.CellReference == "A9").CellFormula!.Text);

        (string, string?) ReadValue(string address)
        {
            var cell = Assert.Single(sheet.Cells, item => item.Address == address);
            return (cell.Value, cell.RawType);
        }
    }

    [Fact]
    public void OffGridValidationsShiftWithinExcelBoundsAndSurviveAValueSave()
    {
        using var workbook = CreateLiteralListWorkbook();
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            var rules = SingleWorksheet(document).GetFirstChild<DataValidations>()!.Elements<DataValidation>().ToArray();
            for (var index = 0; index < rules.Length; index++)
                rules[index].SequenceOfReferences = new ListValue<StringValue> { InnerText = $"DY{index + 1}" };
        }

        workbook.Position = 0;
        var sheet = Assert.Single(BrowserWorkbook.Read(workbook));
        var layout = JsonSerializer.SerializeToElement(sheet.Layout, JsonSerializerOptions.Web);
        Assert.False(layout.TryGetProperty("validatedInputsOnly", out _));
        Assert.Equal(0, layout.GetProperty("validations").GetArrayLength());

        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, [new("Inputs", "A8", "Edited")]);
        Assert.Equal("Edited", Assert.Single(Assert.Single(BrowserWorkbook.Read(saved)).Cells,
            cell => cell.Address == "A8").Value);
        saved.Position = 0;
        using var shifted = BrowserWorkbook.Author(saved, new("insertColumn", "Inputs", "A8"));
        shifted.Position = 0;
        using (var document = SpreadsheetDocument.Open(shifted, false))
        {
            var rules = SingleWorksheet(document).GetFirstChild<DataValidations>()!.Elements<DataValidation>();
            Assert.Equal(["DZ1", "DZ2", "DZ3"], rules.Select(rule => rule.SequenceOfReferences!.InnerText));
        }
        saved.Position = 0;
        using var merged = BrowserWorkbook.Author(saved, new("merge", "Inputs", "A8:B8"));
        Assert.Equal(new BrowserReadOnlyRange(8, 1, 8, 2), Assert.Single(Assert.Single(BrowserWorkbook.Read(merged)).Layout.Merges));
        saved.Position = 0;
        using var frozen = BrowserWorkbook.Author(saved, new("freezePanes", "Inputs", "B2"));
        Assert.Equal(1, Assert.Single(BrowserWorkbook.Read(frozen)).Layout.FrozenRows);

        workbook.Position = frozen.Position = 0;
        using var before = SpreadsheetDocument.Open(workbook, false);
        using var after = SpreadsheetDocument.Open(frozen, false);
        Assert.Equal(ValidationXml(SingleWorksheet(before)), ValidationXml(SingleWorksheet(after)));
    }

    [Fact]
    public void ArrayFormulaBlocksEditsToItsValidatedResultCell()
    {
        using var workbook = CreateLiteralListWorkbook();
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            var worksheet = SingleWorksheet(document);
            worksheet.GetFirstChild<SheetData>()!.Append(new Row(
                new Cell(new CellFormula("{0.1,0.2}") { FormulaType = CellFormulaValues.Array, Reference = "G9:H9" },
                    new CellValue("0.1")) { CellReference = "G9" },
                new Cell(new CellValue("0.2")) { CellReference = "H9" }) { RowIndex = 9U });
            worksheet.GetFirstChild<DataValidations>()!.Elements<DataValidation>().Last().SequenceOfReferences =
                new ListValue<StringValue> { InnerText = "E8:F8 H9" };
        }

        workbook.Position = 0;
        var sheet = Assert.Single(BrowserWorkbook.Read(workbook));
        Assert.False(sheet.ReadOnly);
        Assert.False(Assert.Single(sheet.Cells, cell => cell.Address == "A8").ReadOnly);
        Assert.Contains(new BrowserReadOnlyRange(9, 7, 9, 8), sheet.ReadOnlyRanges);
        foreach (var address in new[] { "G9", "H9" })
        {
            workbook.Position = 0;
            Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, [new("Inputs", address, "0.5")]));
            workbook.Position = 0;
            Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(workbook, [new("Inputs", address, "0.5")]));
        }

        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, [new("Inputs", "A8", "Edited"), new("Inputs", "E8", "0.25")]);
        Assert.Equal("Edited", Assert.Single(Assert.Single(BrowserWorkbook.Read(saved)).Cells, cell => cell.Address == "A8").Value);
        workbook.Position = saved.Position = 0;
        using var before = SpreadsheetDocument.Open(workbook, false);
        using var after = SpreadsheetDocument.Open(saved, false);
        Assert.Equal(ValidationXml(SingleWorksheet(before)), ValidationXml(SingleWorksheet(after)));
        Assert.Equal(Assert.Single(SingleWorksheet(before).Descendants<CellFormula>()).OuterXml,
            Assert.Single(SingleWorksheet(after).Descendants<CellFormula>()).OuterXml);
    }

    [Theory]
    [InlineData("merge", "B2:C2")]
    [InlineData("createTable", "A1:B3")]
    [InlineData("border", "A1:B2")]
    public void RejectsAuthoringThatIntersectsValidatedCells(string kind, string range)
    {
        using var workbook = CreateLiteralListWorkbook();
        Assert.Contains("data validation", Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Author(workbook,
            new(kind, "Inputs", range, Color: "#FFFFFF"))).Message);
    }

    [Fact]
    public void SavesMergeSplitBorderAndTableOutsideValidationAndPreservesNativeRules()
    {
        using var workbook = CreateLiteralListWorkbook();
        using var merged = BrowserWorkbook.Author(workbook, new("merge", "Inputs", "A8:C8"));
        Assert.Equal(new BrowserReadOnlyRange(8, 1, 8, 3), Assert.Single(Assert.Single(BrowserWorkbook.Read(merged)).Layout.Merges));
        merged.Position = 0;
        using var split = BrowserWorkbook.Author(merged, new("split", "Inputs", "C8"));
        using var bordered = BrowserWorkbook.Author(split, new("border", "Inputs", "A8", Color: "#123456"));
        using var saved = BrowserWorkbook.Author(bordered, new("createTable", "Inputs", "A9:B10", Name: "Inventory"));

        var reopened = Assert.Single(BrowserWorkbook.Read(saved));
        Assert.Empty(reopened.Layout.Merges);
        Assert.Equal("Inventory", Assert.Single(reopened.Layout.Tables!).Name);
        var label = Assert.Single(reopened.Cells, cell => cell.Address == "A8");
        Assert.Equal("1px solid #123456", reopened.Layout.Appearances[label.AppearanceId!.Value].Top);
        saved.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(saved, [new("Inputs", "B2", "15")]));

        workbook.Position = saved.Position = 0;
        using var before = SpreadsheetDocument.Open(workbook, false);
        using var after = SpreadsheetDocument.Open(saved, false);
        Assert.Equal(ValidationXml(SingleWorksheet(before)), ValidationXml(SingleWorksheet(after)));
        Assert.Empty(new OpenXmlValidator().Validate(after));
    }

    [Theory]
    [InlineData("split", "Atlas", "D11")]
    [InlineData("merge", "Site choices", "A2:B2")]
    [InlineData("createTable", "Site choices", "A1:B3")]
    public void ProtectsValidatedMergeAnchorsAndCrossSheetDropdownSources(string kind, string sheet, string range)
    {
        using var workbook = CreateWorkbook();
        Assert.Contains("data validation", Assert.Throws<InvalidDataException>(() =>
            BrowserWorkbook.Author(workbook, new(kind, sheet, range))).Message);
    }

    [Theory]
    [InlineData("B2", "15", false)]
    [InlineData("B2", "=10", true)]
    [InlineData("D8", "1", false)]
    [InlineData("D8", "", false)]
    [InlineData("E8", "-0.251", false)]
    [InlineData("E8", "0.991", false)]
    [InlineData("E8", "1e-400", false)]
    [InlineData("E8", "NaN", false)]
    [InlineData("E8", "50%", false)]
    [InlineData("E8", "=0.5", true)]
    public void RejectsValuesOutsideLiteralAndDecimalRules(string address, string value, bool formula)
    {
        using var workbook = CreateLiteralListWorkbook();
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, [new("Inputs", address, value, formula)]));
        workbook.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(workbook, [new("Inputs", address, value, formula)]));
    }

    [Theory]
    [InlineData("A1:A3", "0.99", false)]
    [InlineData("\"NONE,,ARTISAN\"", "0.99", false)]
    [InlineData("\"NONE\"&\"ARTISAN\"", "0.99", false)]
    [InlineData("\"NONE,ARTISAN\"", "SUM(A1:A3)", false)]
    [InlineData("\"NONE,ARTISAN\"", "NaN", false)]
    [InlineData("\"NONE,ARTISAN\"", "-1", false)]
    [InlineData("\"NONE,ARTISAN\"", "0.99", true)]
    public void UnsupportedLiteralOrDecimalRulesKeepTheSheetReadOnly(string list, string maximum, bool greaterThan)
    {
        using var workbook = CreateLiteralListWorkbook(list, maximum, greaterThan);
        var sheet = Assert.Single(BrowserWorkbook.Read(workbook));
        Assert.True(sheet.ReadOnly);
        Assert.Null(sheet.Layout.Validations);
        workbook.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, [new("Inputs", "B2", "14")]));
        workbook.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Author(workbook, new("merge", "Inputs", "A8:B8")));
    }

    private static MemoryStream CreateLiteralListWorkbook(string list = "=\"NONE,001,Choice \"\"A\"\"\"",
        string maximum = "0.99", bool greaterThan = false)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            workbook.Workbook = new Workbook(new Sheets());
            var sheet = AddSheet(workbook, 1, "Inputs",
                new Row(new Cell { CellReference = "B2", CellValue = new CellValue("10.0") }) { RowIndex = 2U },
                new Row(new Cell { CellReference = "B3", CellValue = new CellValue("10.0") }) { RowIndex = 3U },
                new Row(TextCell("A8", "Label"), TextCell("D8", "NONE"),
                    new Cell { CellReference = "E8", CellValue = new CellValue("0.5") }) { RowIndex = 8U });
            sheet.Append(new DataValidations(
                new DataValidation(new Formula1("\"0,10,14\""))
                {
                    Type = DataValidationValues.List,
                    AllowBlank = true,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "B2:B3" }
                },
                new DataValidation(new Formula1(list))
                {
                    Type = DataValidationValues.List,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "D8" }
                },
                new DataValidation(new Formula1("-.25"), new Formula2(maximum))
                {
                    Type = DataValidationValues.Decimal,
                    Operator = greaterThan ? DataValidationOperatorValues.GreaterThan : DataValidationOperatorValues.Between,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "E8:F8" }
                }) { Count = 3 });
        }
        stream.Position = 0;
        return stream;
    }

    private static MemoryStream CreateWorkbook(string source = "'Site choices'!$A$1:$A$3", bool protectedSheet = false,
        bool mergeInputs = true)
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
            if (mergeInputs)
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

    private static MemoryStream CreateMixedWorkbook()
    {
        var workbook = CreateWorkbook();
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            var worksheet = document.WorkbookPart!.WorksheetParts.First().Worksheet!;
            var data = worksheet.GetFirstChild<SheetData>()!;
            var row = data.PrependChild(new Row(
                TextCell("D7", "Merged label"),
                new Cell(new CellFormula("INDEX('Site choices'!A1:A3,MATCH(A10,'Site choices'!A1:A3,0))"),
                    new CellValue("All sites")) { CellReference = "G7", DataType = CellValues.String },
                TextCell("H7", "Jump to label"),
                new Cell(new InlineString(new Run(new RunProperties(new Bold()), new Text("Rich text"))))
                    { CellReference = "J7", DataType = CellValues.InlineString },
                new Cell(new CellFormula("A7+1") { FormulaType = CellFormulaValues.Shared, Reference = "K7:K9", SharedIndex = 0U })
                    { CellReference = "K7" },
                new Cell(new CellFormula("INDIRECT(\"A10\")")) { CellReference = "L7" }) { RowIndex = 7U });
            data.InsertAfter(new Row(new Cell(new CellFormula { FormulaType = CellFormulaValues.Shared, SharedIndex = 0U })
                { CellReference = "K9" }) { RowIndex = 9U }, row);
            worksheet.GetFirstChild<MergeCells>()!.Append(new MergeCell { Reference = "D7:F7" },
                new MergeCell { Reference = "H7:I7" });
            worksheet.AddChild(new Hyperlinks(new Hyperlink { Reference = "H7", Location = "Atlas!A10" }));
            worksheet.GetFirstChild<DataValidations>()!.Elements<DataValidation>().Last().Type = DataValidationValues.Decimal;
        }
        workbook.Position = 0;
        return workbook;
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

    private static Worksheet SingleWorksheet(SpreadsheetDocument document) =>
        document.WorkbookPart!.WorksheetParts.Single().Worksheet!;

    private static string ValidationXml(Worksheet worksheet) => worksheet.GetFirstChild<DataValidations>()!.OuterXml;
}
