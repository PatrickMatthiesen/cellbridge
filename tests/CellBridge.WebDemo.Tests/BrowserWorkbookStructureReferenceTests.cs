using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookStructureReferenceTests
{
    private const string Input = "Input O'Brien";
    private const string InputLocation = "'Input O''Brien'!";

    [Fact]
    public void ReopensShiftedRulesAndLinksWithNativeMetadata()
    {
        using var source = CreateWorkbook();
        using var row = Shift(source, "insertRow", "A2");
        using var column = Shift(row, "insertColumn", "B1");
        using var saved = Shift(column, "deleteRow", "A5");
        using (var document = SpreadsheetDocument.Open(saved, false))
        {
            AssertValid(document);
            var input = WorksheetAt(document, Input);
            var summary = WorksheetAt(document, "Summary");
            var validations = input.GetFirstChild<DataValidations>()!;
            var rules = validations.Elements<DataValidation>().ToArray();
            Assert.Equal(2U, validations.Count!.Value);
            Assert.Equal(["$D$3:D$4 F4 $I$8", "$C$5:$C$6"], rules.Select(Reference));
            Assert.Equal("0", rules[0].GetFirstChild<Formula1>()!.Text);
            Assert.Equal("10", rules[0].GetFirstChild<Formula2>()!.Text);
            Assert.Equal(DataValidationErrorStyleValues.Warning, rules[0].ErrorStyle!.Value);
            Assert.Equal("Quantity", rules[0].Prompt!.Value);
            Assert.True(rules[0].AllowBlank!.Value);
            Assert.Equal("\"Buy,Sell\"", rules[1].GetFirstChild<Formula1>()!.Text);
            Assert.Equal("Select a side", rules[1].Error!.Value);
            Assert.Equal("D2:D4", Reference(Assert.Single(summary.Descendants<DataValidation>())));

            var outgoing = Assert.Single(input.Descendants<Hyperlink>());
            Assert.Equal("$C4", outgoing.Reference!.Value);
            Assert.Equal("Summary!$A$2", outgoing.Location!.Value);
            Assert.Equal("Open summary", outgoing.Display!.Value);
            Assert.Equal("Jump to summary", outgoing.Tooltip!.Value);
            Assert.Equal("Open summary", Assert.Single(input.Descendants<Cell>(), cell => cell.CellReference == "C4").InlineString!.InnerText);
            var incoming = Assert.Single(summary.Descendants<Hyperlink>());
            Assert.Equal("A2", incoming.Reference!.Value);
            Assert.Equal(InputLocation + "$D$3", incoming.Location!.Value);
        }

        saved.Position = 0;
        var reopened = BrowserWorkbook.Read(saved);
        Assert.Equal("D3", Assert.Single(reopened[1].Layout.InternalLinks!).TargetAddress);
        Assert.Equal("C4", Assert.Single(reopened[0].Layout.InternalLinks!).Address);
    }

    [Fact]
    public void DropsContainersWhenTheirLastSourceOrRuleIsDeleted()
    {
        using var source = CreateWorkbook((_, input, summary) =>
        {
            input.GetFirstChild<Hyperlinks>()!.LastChild!.Remove();
            var rules = input.GetFirstChild<DataValidations>()!;
            rules.RemoveAllChildren();
            rules.Append(Rule(DataValidationValues.List, "B3", "\"Buy,Sell\""));
            rules.Count = 1U;
            summary.GetFirstChild<Hyperlinks>()!.Remove();
        });
        using var saved = Shift(source, "deleteRow", "A3");
        using var native = SpreadsheetDocument.Open(saved, false);
        var input = WorksheetAt(native, Input);
        Assert.Null(input.GetFirstChild<Hyperlinks>());
        Assert.Null(input.GetFirstChild<DataValidations>());
        AssertValid(native);
    }

    [Theory]
    [InlineData("Choices")]
    [InlineData("Summary!A1:A2")]
    [InlineData("INDIRECT(\"Summary!A1\")")]
    public void RejectsValidationSourcesThatCouldDependOnTheShift(string formula)
    {
        using var source = CreateWorkbook((_, _, summary) =>
        {
            var validations = summary.GetFirstChild<DataValidations>()!;
            validations.RemoveAllChildren();
            validations.Append(Rule(DataValidationValues.List, "D2:D4", formula));
        });
        AssertRejected(source, "insertRow", "A2", "validation");
    }

    [Theory]
    [InlineData("A1", "\"Red,Blue\"", "insertColumn", "A1")]
    [InlineData("XFD1", "\"Red,Blue\"", "insertColumn", "B1")]
    [InlineData("A1048576", "\"Red,Blue\"", "insertRow", "A2")]
    public void RejectsOverlappingValidationTargetsAndGridOverflow(string reference, string formula, string kind, string range)
    {
        using var source = CreateWorkbook((_, input, _) =>
        {
            var validations = input.GetFirstChild<DataValidations>()!;
            validations.Append(Rule(DataValidationValues.List, reference, formula));
            if (reference == "A1")
                validations.Append(Rule(DataValidationValues.List, "A1:B1", formula));
            validations.Count = (uint)validations.ChildElements.Count;
        });
        AssertRejected(source, kind, range, reference == "A1" ? "validation" : "end of the worksheet");
    }

    [Theory]
    [InlineData("C2", "deleteRow", "A2")]
    [InlineData("B1", "insertRow", "A2")]
    [InlineData("$B$10000", "insertRow", "A2")]
    [InlineData("C2:C4", "insertRow", "A2")]
    [InlineData("A0", "insertColumn", "A1")]
    public void RejectsDeletedAmbiguousOrOutOfGridLinkTargets(string target, string kind, string range)
    {
        using var source = CreateWorkbook((_, _, summary) =>
            Assert.Single(summary.Descendants<Hyperlink>()).Location = InputLocation + target);
        AssertRejected(source, kind, range, "hyperlink destination");
    }

    [Theory]
    [InlineData("hidden")]
    [InlineData("duplicate")]
    [InlineData("bookmark")]
    [InlineData("external location")]
    public void RejectsAmbiguousOrHiddenLinksAcrossWorksheets(string state)
    {
        using var source = CreateWorkbook((book, _, summary) =>
        {
            var link = Assert.Single(summary.Descendants<Hyperlink>());
            switch (state)
            {
                case "hidden":
                    book.Workbook!.Sheets!.Elements<Sheet>().Last().State = SheetStateValues.Hidden;
                    break;
                case "duplicate":
                    summary.GetFirstChild<Hyperlinks>()!.Append(link.CloneNode(true));
                    break;
                case "bookmark":
                    link.Location = "Bookmark";
                    break;
                case "external location":
                    var relationship = ((WorksheetPart)summary.OpenXmlPart!).AddHyperlinkRelationship(new Uri("https://example.test/"), true);
                    link.Id = relationship.Id;
                    break;
            }
        });
        AssertRejected(source, "insertRow", "A2", state == "hidden" ? "dependencies" : "hyperlink");
    }

    [Fact]
    public void CrossSheetConstantFormattingAndUnmovedNativeChartSurvive()
    {
        using var source = CreateWorkbook();
        using var chart = Author(source, new("addChart", "Summary", "A1:B2", Type: "column", Name: "Other sheet"));
        using (var native = SpreadsheetDocument.Open(chart, true))
        {
            var summary = WorksheetAt(native, "Summary");
            summary.AddChild(Comparison("\"Buy\""));
            var drawing = ((WorksheetPart)summary.OpenXmlPart!).DrawingsPart!.WorksheetDrawing!;
            drawing.Descendants<Xdr.ColumnOffset>().Last().Text = "600";
        }
        var (chartBefore, drawingBefore) = VisualParts(chart);
        using var saved = Shift(chart, "insertRow", "A2");
        var (chartAfter, drawingAfter) = VisualParts(saved);
        Assert.Equal(chartBefore, chartAfter);
        Assert.Equal(drawingBefore, drawingAfter);
        saved.Position = 0;
        using var document = SpreadsheetDocument.Open(saved, false);
        Assert.Equal("\"Buy\"", Assert.Single(WorksheetAt(document, "Summary").Descendants<Formula>()).Text);
        AssertValid(document);
    }

    [Fact]
    public void CrossSheetConditionalFormattingFormulaStillBlocksShift()
    {
        using var source = CreateWorkbook((_, _, summary) => summary.AddChild(Comparison(InputLocation + "C2")));
        AssertRejected(source, "insertRow", "A2", "conditional formatting");
    }

    [Fact]
    public void RejectsUnverifiedChartSourcesOnAnotherSheet()
    {
        using var source = CreateWorkbook();
        using var chart = Author(source, new("addChart", "Summary", "A1:B2", Type: "column", Name: "Other sheet"));
        using (var native = SpreadsheetDocument.Open(chart, true))
        {
            var summary = WorksheetAt(native, "Summary");
            var part = Assert.Single(((WorksheetPart)summary.OpenXmlPart!).DrawingsPart!.ChartParts);
            part.ChartSpace!.Descendants<C.Formula>().Last().Text = "NamedChartSource";
        }
        AssertRejected(chart, "insertRow", "A2", "source");
    }

    [Fact]
    public async Task SavesShiftedNativeRulesAndLinksAndRestoresExactWorkbookVersions()
    {
        const string ownerName = "structure-reference-owner";
        var actor = new CellBridgeActor(new(ownerName, ownerName, ownerName), CanCreate: true);
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(ownerName);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Shifted references.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var locks = new SharedDocumentLocks(fixture.Service);
        var key = Guid.NewGuid().ToString("N");
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, key, actor)).Success);
        try
        {
            using var source = CreateWorkbook();
            await fixture.Service.SaveWholeFileAsync(id, source, key, actor, key);
        }
        finally
        {
            Assert.True((await locks.ApplyAsync(id, HostLockOperation.Release, key, actor)).Success);
        }

        var original = await owner.GetByteArrayAsync(download);
        var before = await owner.GetFromJsonAsync<JsonElement>(path);
        var shifted = await Post(before, new { version = Field(before, "version"), edit = new { kind = "insertRow", sheet = Input, range = "A2" } });
        var shiftedBytes = await owner.GetByteArrayAsync(download);
        using (var document = SpreadsheetDocument.Open(new MemoryStream(shiftedBytes), false))
        {
            AssertValid(document);
            Assert.Equal("$C$3:C$5 E4 $H$9", Reference(WorksheetAt(document, Input).Descendants<DataValidation>().First()));
            Assert.Equal(InputLocation + "$C$3", Assert.Single(WorksheetAt(document, "Summary").Descendants<Hyperlink>()).Location!.Value);
        }
        var reopened = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.Equal(Field(shifted, "version"), Field(reopened, "version"));
        var undone = await Restore(shifted);
        Assert.Equal(original, await owner.GetByteArrayAsync(download));
        Assert.NotEqual(Field(shifted, "version"), Field(undone, "version"));
        await Restore(undone);
        Assert.Equal(shiftedBytes, await owner.GetByteArrayAsync(download));

        async Task<JsonElement> Post(JsonElement view, object command)
        {
            using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(command) };
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, Field(view, "csrfToken"));
            using var response = await owner.SendAsync(request);
            var body = await response.Content.ReadFromJsonAsync<JsonElement>();
            Assert.True(response.StatusCode == HttpStatusCode.OK, body.GetRawText());
            return body;
        }

        Task<JsonElement> Restore(JsonElement current) =>
            Post(current, new { version = Field(current, "version"), history = Field(current, "history"), restore = Field(current, "history") });
    }

    private static void AssertRejected(MemoryStream source, string kind, string range, string message)
    {
        var before = source.ToArray();
        var error = Assert.Throws<InvalidDataException>(() => Shift(source, kind, range));
        Assert.Contains(message, error.Message);
        Assert.Equal(before, source.ToArray());
    }

    private static MemoryStream Shift(MemoryStream source, string kind, string range) =>
        Author(source, new(kind, Input, range));

    private static MemoryStream Author(MemoryStream source, BrowserWorkbookEdit edit)
    {
        source.Position = 0;
        return BrowserWorkbook.Author(source, edit);
    }

    private static MemoryStream CreateWorkbook(Action<WorkbookPart, Worksheet, Worksheet>? configure = null)
    {
        var output = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(output, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            book.Workbook = new Workbook(new Sheets());
            var input = AddSheet(book, Input, 1, new SheetData(
                new Row(TextAt("A1", "Inputs")) { RowIndex = 1 },
                new Row(NumberAt("C2", 4)) { RowIndex = 2 },
                new Row(TextAt("B3", "Open summary")) { RowIndex = 3 },
                new Row(TextAt("D4", "Back to top")) { RowIndex = 4 }));
            input.AddChild(new MergeCells(new MergeCell { Reference = "A1:B1" }) { Count = 1U });
            var quantity = Rule(DataValidationValues.Whole, "$C$2:C$4 E3 $H$8", "0", "10");
            quantity.Prompt = "Quantity";
            quantity.ShowInputMessage = true;
            quantity.ErrorStyle = DataValidationErrorStyleValues.Warning;
            var side = Rule(DataValidationValues.List, "$B$4:$B$6", "\"Buy,Sell\"");
            side.Error = "Select a side";
            side.ShowErrorMessage = true;
            input.AddChild(new DataValidations(quantity, side, Rule(DataValidationValues.Decimal, "F4", "0", "10")) { Count = 3U });
            input.AddChild(new Hyperlinks(
                new Hyperlink { Reference = "$B3", Location = "Summary!$A$2", Display = "Open summary", Tooltip = "Jump to summary" },
                new Hyperlink { Reference = "D4", Location = InputLocation + "$A$1" }));

            var summary = AddSheet(book, "Summary", 2, new SheetData(
                new Row(TextAt("A1", "Month"), TextAt("B1", "Amount")) { RowIndex = 1 },
                new Row(TextAt("A2", "Go to inputs"), NumberAt("B2", 5)) { RowIndex = 2 }));
            summary.AddChild(new DataValidations(Rule(DataValidationValues.Whole, "D2:D4", "0", "10")) { Count = 1U });
            summary.AddChild(new Hyperlinks(new Hyperlink { Reference = "A2", Location = InputLocation + "$C$2" }));
            configure?.Invoke(book, input, summary);
        }
        output.Position = 0;
        return output;
    }

    private static Worksheet AddSheet(WorkbookPart book, string name, uint id, SheetData data)
    {
        var part = book.AddNewPart<WorksheetPart>();
        part.Worksheet = new Worksheet(data);
        book.Workbook!.Sheets!.Append(new Sheet { Name = name, SheetId = id, Id = book.GetIdOfPart(part) });
        return part.Worksheet;
    }

    private static DataValidation Rule(DataValidationValues type, string reference, string first, string? second = null)
    {
        var rule = new DataValidation(new Formula1(first))
        {
            SequenceOfReferences = new ListValue<StringValue> { InnerText = reference }, Type = type, AllowBlank = true
        };
        if (second is not null)
            rule.Append(new Formula2(second));
        return rule;
    }

    private static ConditionalFormatting Comparison(string formula) =>
        new(new ConditionalFormattingRule(new Formula(formula))
        {
            Type = ConditionalFormatValues.CellIs, Operator = ConditionalFormattingOperatorValues.Equal, Priority = 1
        })
        { SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2" } };

    private static (byte[] Chart, byte[] Drawing) VisualParts(MemoryStream stream)
    {
        stream.Position = 0;
        using var document = SpreadsheetDocument.Open(stream, false);
        var drawing = ((WorksheetPart)WorksheetAt(document, "Summary").OpenXmlPart!).DrawingsPart!;
        return (Bytes(Assert.Single(drawing.ChartParts)), Bytes(drawing));

        static byte[] Bytes(OpenXmlPart part)
        {
            using var source = part.GetStream(FileMode.Open, FileAccess.Read);
            using var bytes = new MemoryStream();
            source.CopyTo(bytes);
            return bytes.ToArray();
        }
    }

    private static Worksheet WorksheetAt(SpreadsheetDocument document, string name)
    {
        var book = document.WorkbookPart!;
        var sheet = Assert.Single(book.Workbook!.Sheets!.Elements<Sheet>(), entry => entry.Name == name);
        return ((WorksheetPart)book.GetPartById(sheet.Id!)).Worksheet!;
    }

    private static Cell TextAt(string address, string value) =>
        new(new InlineString(new Text(value))) { CellReference = address, DataType = CellValues.InlineString };
    private static Cell NumberAt(string address, int value) =>
        new(new CellValue(value)) { CellReference = address };
    private static string Reference(DataValidation rule) => Assert.IsType<string>(rule.SequenceOfReferences?.InnerText);
    private static string Field(JsonElement view, string property) => view.GetProperty(property).GetString()!;
    private static void AssertValid(SpreadsheetDocument document) =>
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document)
            .Select(error => $"{error.Part?.Uri} {error.Path?.XPath} {error.Description}"));
}
