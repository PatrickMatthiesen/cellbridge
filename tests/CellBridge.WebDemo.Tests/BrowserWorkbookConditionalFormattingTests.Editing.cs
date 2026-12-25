using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed partial class BrowserWorkbookConditionalFormattingTests
{
    [Fact]
    public void EditsEachOfTheElevenSaltwakeRuleShapesAndPreservesSharedStyles()
    {
        using var source = CreateImportedWorkbook(
            ("Overview", [
                Group("L14", ImportedComparison("1", "lessThan", "0")),
                Group("D14", ImportedComparison("2", "lessThan", "0")),
                Group("H19", ImportedComparison("3", "greaterThan", "0")),
                Group("H20", ImportedComparison("4", "greaterThan", "0")),
                Group("H21", ImportedComparison("5", "greaterThan", "0")),
                Group("H22", ImportedComparison("6", "greaterThan", "0")),
                Group("H23", ImportedComparison("7", "equal", "\"Resolve gaps\""))]),
            ("Orders", [
                Group("I7:I30", ImportedComparison("1", "greaterThan", "0")),
                Group("U7:U30", ImportedComparison("2", "lessThan", "0", "1"))]),
            ("Materials", [Group("L7:L30", ImportedComparison("1", "greaterThan", "0"))]),
            ("Stations", [Group("L7:L10", ImportedComparison("1", "greaterThan", "0"))]));
        var sheets = BrowserWorkbook.Read(source);
        Assert.Equal(11, sheets.Sum(sheet => sheet.Layout.ConditionalFormats!.Length));
        var original = NativeRules(source);
        foreach (var sheet in sheets)
        foreach (var current in sheet.Layout.ConditionalFormats!)
        {
            Assert.True(current.Editable);
            Assert.Contains("\"editable\":true", JsonSerializer.Serialize(current, JsonSerializerOptions.Web));
            var edit = current.Text is null
                ? new BrowserConditionalEdit(current.Priority, StopIfTrue: true, Comparison: new("notBetween", -1.5, 8),
                    Color: "#2468AC", Fill: "#ABCDEF", Bold: false, Italic: true)
                : new BrowserConditionalEdit(current.Priority, StopIfTrue: true, Text: "Check \"gaps\" < 3",
                    Color: "#2468AC", Fill: "#ABCDEF", Bold: false, Italic: true);
            using var saved = AuthorRule(source, "editRule", sheet.Name, "C4:D5", edit);
            var updatedSheet = Assert.Single(BrowserWorkbook.Read(saved), candidate => candidate.Name == sheet.Name);
            var updated = Assert.Single(updatedSheet.Layout.ConditionalFormats!, rule => rule.Priority == current.Priority);
            Assert.True(updated.Editable);
            Assert.Equal(new BrowserReadOnlyRange(4, 3, 5, 4), updated.Range);
            Assert.True(updated.StopIfTrue);
            Assert.Equal(edit.Comparison, updated.Comparison);
            Assert.Equal(edit.Text, updated.Text);
            Assert.Equal(edit.Color, updated.Color);
            Assert.Equal(edit.Fill, updated.Fill);
            Assert.Equal(edit.Bold, updated.Bold);
            Assert.Equal(edit.Italic, updated.Italic);

            var native = NativeRules(saved);
            Assert.Equal(original.Styles, native.Styles[..2]);
            Assert.Equal(3, native.Styles.Length);
            Assert.Equal(original.Rules.Count, native.Rules.Count);
            foreach (var pair in original.Rules.Where(pair => pair.Key != (sheet.Name, (int)current.Priority)))
                Assert.Equal(pair.Value, native.Rules[pair.Key]);
        }
    }

    [Fact]
    public void SplitsAnUpdatedRuleFromItsGroupAndDeletesOnlyThatRule()
    {
        using var source = CreateImportedWorkbook(("Sheet", [
            Group("A1:A2", TextRule("expression", "1", "0", "$A1=\"Old\""), ImportedComparison("2", "greaterThan", "0"),
                TextRule("expression", "3", "0", "MOD(A1,2)=0"))]));
        var original = NativeRules(source);
        using var moved = AuthorRule(source, "editRule", "Sheet", "B4:C6", new(1, Text: "New \"value\""));
        var movedRules = NativeRules(moved);
        Assert.Equal("B4=\"New \"\"value\"\"\"", XElement.Parse(movedRules.Rules[("Sheet", 1)].Xml).Value);
        Assert.Equal("B4:C6", movedRules.Rules[("Sheet", 1)].Range);
        Assert.Equal(original.Rules[("Sheet", 2)], movedRules.Rules[("Sheet", 2)]);
        Assert.Equal(original.Rules[("Sheet", 3)], movedRules.Rules[("Sheet", 3)]);
        Assert.Equal(original.Styles, movedRules.Styles);

        using var removedFromGroup = AuthorRule(moved, "removeRule", "Sheet", "", new(2));
        using var removedSplitGroup = AuthorRule(removedFromGroup, "removeRule", "Sheet", "", new(1));
        var native = NativeRules(removedSplitGroup);
        Assert.Equal(original.Rules[("Sheet", 3)], Assert.Single(native.Rules).Value);
        Assert.Equal(original.Styles, native.Styles);
    }

    [Fact]
    public void MovesPriorityInBothDirectionsAndPreservesNonparticipatingRules()
    {
        using var source = CreateImportedWorkbook(("Sheet", [
            Group("A1", Comparison("1", "lessThan", ["5"]), ImportedComparison("2", "greaterThan", "2")),
            Group("B1", ImportedComparison("3", "equal", "3"), TextRule("expression", "4", "0", "MOD(B1,2)=0"))]));
        using var moved = AuthorRule(source, "editRule", "Sheet", "", new(1, Priority: 3, StopIfTrue: false));
        var rules = BrowserWorkbook.Read(moved)[0].Layout.ConditionalFormats!;
        Assert.Equal(new double[] { 2, 3, 5 }, rules.Select(rule => rule.Comparison!.First));
        Assert.Equal(new uint[] { 1, 2, 3 }, rules.Select(rule => rule.Priority));
        Assert.False(rules[2].StopIfTrue);
        using var restored = AuthorRule(moved, "editRule", "Sheet", "", new(3, Priority: 1, StopIfTrue: true));
        var original = NativeRules(source);
        var native = NativeRules(restored);
        Assert.Equal(original.Rules[("Sheet", 4)], native.Rules[("Sheet", 4)]);
        restored.Position = 0;
        Assert.Equal(new double[] { 5, 2, 3 },
            BrowserWorkbook.Read(restored)[0].Layout.ConditionalFormats!.Select(rule => rule.Comparison!.First));
    }

    [Fact]
    public void EditsScaleStopsAndBarDimensionsAndKeepsUnchangedNativeColors()
    {
        using var source = CreateImportedWorkbook(("Sheet", [
            Group("A1:A3", Scale("1", """<cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/>""", midpoint: true)),
            Group("B1:B3", Bar("2", color: "indexed=\"3\""))]));
        BrowserConditionalColorScale scale = new(new("num", "#000000", -10), new("max", "#576543"),
            new("num", "#00FF00", 30));
        using var editedScale = AuthorRule(source, "editRule", "Sheet", "A2:A6", new(1, ColorScale: scale));
        using var editedBar = AuthorRule(editedScale, "editRule", "Sheet", "B2:B6", new(2, DataBar: new("#00FF00", 0, 100)));
        var rules = BrowserWorkbook.Read(editedBar)[0].Layout.ConditionalFormats!;
        Assert.Equal(scale, rules[0].ColorScale);
        Assert.Equal(new BrowserConditionalDataBar("#00FF00", 0, 100), rules[1].DataBar);
        Assert.All(rules, rule => Assert.True(rule.Editable));
        Assert.All(NativeRules(editedBar).Rules.Values, rule => Assert.Contains("indexed=\"3\"", rule.Xml));

        var twoStops = scale with { Midpoint = null };
        using var reduced = AuthorRule(editedBar, "editRule", "Sheet", "", new(1, ColorScale: twoStops));
        Assert.Equal(twoStops, BrowserWorkbook.Read(reduced)[0].Layout.ConditionalFormats![0].ColorScale);
        Assert.DoesNotContain("indexed=", NativeRules(reduced).Rules[("Sheet", 1)].Xml);
    }

    [Fact]
    public void RejectsUnsupportedTargetsAndPriorityMovesAcrossAnUnsupportedRule()
    {
        using var source = CreateImportedWorkbook(("Sheet", [
            Group("A1", ImportedComparison("1", "greaterThan", "0")),
            Group("A1", TextRule("expression", "2", "0", "MOD(A1,2)=0")),
            Group("B1 B3", ImportedComparison("3", "greaterThan", "0")),
            Group("C1:C10001", ImportedComparison("4", "greaterThan", "0")),
            Group("D1", ImportedComparison("5", "greaterThan", "0", "9")),
            Group("E1", ImportedComparison("6", "greaterThan", "0"), ImportedComparison("+6", "lessThan", "0")),
            new ConditionalFormatting(new ConditionalFormattingRule
            {
                Type = ConditionalFormatValues.Expression, FormatId = 0, Priority = 7,
                InnerXml = $"<formula xmlns=\"{Namespace}\">F1=\"Native\"</formula><extLst xmlns=\"{Namespace}\"/>"
            }) { SequenceOfReferences = new ListValue<StringValue> { InnerText = "F1" } }]));
        Assert.Equal(1u, Assert.Single(BrowserWorkbook.Read(source)[0].Layout.ConditionalFormats!, rule => rule.Editable).Priority);
        var original = source.ToArray();
        foreach (uint priority in new uint[] { 0, 2, 3, 4, 5, 6, 7, 42 })
        {
            Assert.Throws<InvalidDataException>(() => AuthorRule(source, "removeRule", "Sheet", "", new(priority)));
            Assert.Throws<InvalidDataException>(() => AuthorRule(source, "editRule", "Sheet", "B2", new(priority)));
        }
        Assert.Throws<InvalidDataException>(() => AuthorRule(source, "editRule", "Sheet", "", new(1, Priority: 2)));
        Assert.Equal(original, source.ToArray());
    }

    [Fact]
    public void RejectsInvalidRuleSettings()
    {
        using var source = CreateImportedWorkbook(("Sheet", [
            Group("A1", ImportedComparison("1", "greaterThan", "0")),
            Group("A2", ImportedComparison("2", "equal", "\"Text\"")),
            Group("B1:B3", Scale("3", """<cfvo type="min"/><cfvo type="max"/>""")),
            Group("C1:C3", Bar("4"))]));
        var original = NativeRules(source);
        BrowserConditionalEdit[] edits = [
            new(1, Comparison: new("between", 1)),
            new(1, Comparison: new("lessThan", 1, 2)),
            new(1, Comparison: new("unsupported", 1)),
            new(1, Comparison: new("greaterThan", double.PositiveInfinity)),
            new(1, Color: "#XYZXYZ"),
            new(1, Priority: int.MaxValue),
            new(1, Text: "Unexpected"),
            new(2, Text: ""),
            new(2, Text: "Invalid\0text"),
            new(2, Text: new string('"', 256)),
            new(3, Bold: true),
            new(3, ColorScale: new(new("min", "#000000"), new("max", "#FFFFFF"), new("percentile", "#00FF00", 101))),
            new(4, DataBar: new("#ABCDEF", 80, 10))];
        foreach (var edit in edits)
            Assert.Throws<InvalidDataException>(() => AuthorRule(source, "editRule", "Sheet", "", edit));
        Assert.Throws<InvalidDataException>(() => AuthorRule(source, "editRule", "Sheet", "A1 A3", new(1)));
        Assert.Throws<InvalidDataException>(() => AuthorRule(source, "editRule", "Sheet", "A1:A10001", new(1)));
        Assert.Throws<InvalidDataException>(() => AuthorRule(source, "editRule", "Sheet", "A1:A4097", new(3)));
        Assert.Throws<InvalidDataException>(() => AuthorRule(source, "removeRule", "Sheet", "", new(1, Bold: true)));
        var native = NativeRules(source);
        Assert.Equal(original.Rules.ToArray(), native.Rules.ToArray());
        Assert.Equal(original.Styles, native.Styles);
    }

    [Theory]
    [InlineData("""{"id":1,"comparison":{"operator":"equal"}}""")]
    [InlineData("""{"id":1,"dataBar":{"color":"#000000","maxLength":90}}""")]
    [InlineData("""{"id":1,"dataBar":{"color":"#000000","minLength":10}}""")]
    [InlineData("""{"id":1,"type":"unsupported"}""")]
    public void RejectsIncompleteOrUnknownRuleSettingsInJson(string json) =>
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserConditionalEdit>(json, JsonSerializerOptions.Web));

    private static MemoryStream AuthorRule(MemoryStream source, string kind, string sheet, string range,
        BrowserConditionalEdit rule)
    {
        source.Position = 0;
        return BrowserWorkbook.Author(source, new(kind, sheet, range, Rule: rule));
    }

    private static (Dictionary<(string Sheet, int Priority), (string Range, string Xml)> Rules, string[] Styles)
        NativeRules(MemoryStream source)
    {
        source.Position = 0;
        using var document = SpreadsheetDocument.Open(source, false);
        Assert.Empty(new OpenXmlValidator().Validate(document).Select(error => $"{error.Path?.XPath}: {error.Description}"));
        var book = document.WorkbookPart!;
        var rules = new Dictionary<(string, int), (string, string)>();
        foreach (var sheet in book.Workbook!.Sheets!.Elements<Sheet>())
        {
            var worksheet = (WorksheetPart)book.GetPartById(sheet.Id!);
            foreach (var group in worksheet.Worksheet!.Elements<ConditionalFormatting>())
            foreach (var rule in group.Elements<ConditionalFormattingRule>())
                rules.Add((sheet.Name!.Value!, rule.Priority!.Value), (group.SequenceOfReferences!.InnerText!, rule.OuterXml));
        }
        return (rules, book.WorkbookStylesPart!.Stylesheet!.DifferentialFormats!.ChildElements.Select(style => style.OuterXml).ToArray());
    }

    private static string ImportedComparison(string priority, string operation, string formula, string style = "0") =>
        TextRule("cellIs", priority, style, formula, $"operator=\"{operation}\"");

    private static MemoryStream CreateImportedWorkbook(params (string Name, ConditionalFormatting[] Rules)[] sheets)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            book.Workbook = new Workbook(new Sheets());
            foreach (var (name, rules) in sheets)
            {
                var part = book.AddNewPart<WorksheetPart>();
                part.Worksheet = new Worksheet(new SheetData());
                part.Worksheet.Append(rules);
                book.Workbook.Sheets!.Append(new Sheet
                {
                    Name = name, SheetId = (uint)book.Workbook.Sheets.ChildElements.Count + 1, Id = book.GetIdOfPart(part)
                });
            }
            var styles = book.AddNewPart<WorkbookStylesPart>();
            styles.Stylesheet = BrowserWorkbook.CreateDefaultStylesheet();
            styles.Stylesheet.AddChild(new DifferentialFormats(
                new DifferentialFormat($"<dxf xmlns=\"{Namespace}\"><font><b/><color rgb=\"FF8B4800\"/></font><fill><patternFill><bgColor rgb=\"FFFFF0D7\"/></patternFill></fill></dxf>"),
                new DifferentialFormat($"<dxf xmlns=\"{Namespace}\"><font><color rgb=\"FF9C2834\"/></font><fill><patternFill><bgColor rgb=\"FFFCE4E6\"/></patternFill></fill></dxf>"))
            { Count = 2 });
        }
        stream.Position = 0;
        return stream;
    }
}
