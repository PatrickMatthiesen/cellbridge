using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed partial class BrowserWorkbookConditionalFormattingTests
{
    [Fact]
    public void ProjectsAtlasRulesInPriorityOrderWithoutChangingBaseFormatting()
    {
        using var workbook = CreateWorkbook(
            Group("J10:J105", Bar("3")),
            Group("K10:K105", TextRule("expression", "2", "1", "$K10=\"Below\""),
                TextRule("expression", "1", "0", "$K10=\"Qualifies\"")),
            Group("L10:M12", TextRule("cellIs", "4", "1", "\"He said \"\"yes\"\"\"", "operator=\"equal\" stopIfTrue=\"1\"")));

        var sheets = BrowserWorkbook.Read(workbook);
        var fieldLog = sheets[0];
        Assert.Collection(fieldLog.Layout.ConditionalFormats!,
            qualifies => Assert.Equal(new(new(10, 11, 105, 11), 1, Text: "Qualifies", Color: "#155346", Fill: "#D9EDE1", Bold: true, Editable: true), qualifies),
            below => Assert.Equal(new(new(10, 11, 105, 11), 2, Text: "Below", Color: "#783D2C", Fill: "#F7E5D8", Bold: false, Editable: true), below),
            bar => Assert.Equal(new(new(10, 10, 105, 10), 3, DataBar: new("#9BD2C1", 10, 90), Editable: true), bar),
            equal => Assert.Equal(new(new(10, 12, 12, 13), 4, true, "He said \"yes\"", "#783D2C", "#F7E5D8", false, Editable: true), equal));
        Assert.Null(Assert.Single(fieldLog.Cells, cell => cell.Address == "K10").Format);
        Assert.Null(sheets[1].Layout.ConditionalFormats);
        Assert.DoesNotContain("conditionalFormats", JsonSerializer.Serialize(sheets[1].Layout, JsonSerializerOptions.Web));

        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, [new("Inputs", "A1", "Changed")]);
        var reopened = BrowserWorkbook.Read(saved);
        Assert.Equal(fieldLog.Layout.ConditionalFormats, reopened[0].Layout.ConditionalFormats);
        workbook.Position = saved.Position = 0;
        using var before = SpreadsheetDocument.Open(workbook, false);
        using var after = SpreadsheetDocument.Open(saved, false);
        Assert.Equal(before.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.OuterXml,
            after.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.OuterXml);
        Assert.Equal(ConditionalXml(before), ConditionalXml(after));
    }

    [Fact]
    public void SkipsUnsupportedRulesAndBoundsTheDataBarSource()
    {
        using var workbook = CreateWorkbook(
            Group("A1:A2", TextRule("expression", "1", "0", "$A$1=\"Fixed row\""),
                TextRule("expression", "2", "0", "$B1=\"Other cell\""),
                TextRule("expression", "3", "0", """EXACT(A1,"Qualifies")"""),
                TextRule("expression", "4", "2", "A1=\"Unknown color\"")),
            Group("A1:B2", TextRule("expression", "5", "0", "$A1=\"Fixed column\"")),
            Group("A1 A3", TextRule("cellIs", "6", "0", "\"Multi-area\"", "operator=\"equal\"")),
            Group("A1:A10001", Bar("7")),
            Group("A1:AZ500", Bar("8")),
            Group("B1:B2", Bar("9", color: "theme=\"99\"")),
            Group("C1:C2", Bar("10", minimum: "num")),
            Group("D1:D3", Bar("11", lengths: "minLength=\"0\" maxLength=\"100\"")));
        var bar = Assert.Single(BrowserWorkbook.Read(workbook)[0].Layout.ConditionalFormats!);
        Assert.Equal(new BrowserConditionalDataBar("#9BD2C1", 0, 100), bar.DataBar);
        Assert.Equal(11u, bar.Priority);
    }

    [Fact]
    public void OmitsConditionalMetadataWhenTheSheetExceedsTheRuleLimit()
    {
        using var workbook = CreateWorkbook(Group("A1:A2",
            Enumerable.Range(1, 65).Select(priority => Bar(priority.ToString())).ToArray()));
        Assert.Null(BrowserWorkbook.Read(workbook)[0].Layout.ConditionalFormats);
    }

    [Theory]
    [InlineData("equal", null)]
    [InlineData("notEqual", null)]
    [InlineData("lessThan", null)]
    [InlineData("lessThanOrEqual", null)]
    [InlineData("greaterThan", null)]
    [InlineData("greaterThanOrEqual", null)]
    [InlineData("between", 50)]
    [InlineData("notBetween", 50)]
    public void ProjectsNumericCellComparisonsWithConstantOperands(string operation, int? second)
    {
        using var workbook = CreateWorkbook(Group("A9999:B10002",
            Comparison("2", operation, second is null ? [" = -2.5e+1 "] : [" = -2.5e+1 ", "+50"])));
        var rule = Assert.Single(BrowserWorkbook.Read(workbook)[0].Layout.ConditionalFormats!);
        Assert.Equal(new(new(9999, 1, 10000, 2), 2, true, Color: "#155346", Fill: "#D9EDE1", Bold: true,
            Comparison: new(operation, -25, second)), rule);
    }

    [Fact]
    public void ReadsSolidDifferentialFillWithOnlyBackgroundColor()
    {
        using var workbook = CreateWorkbook(Group("H2", Comparison("1", "greaterThan", ["10"], style: 3)));
        var rule = Assert.Single(BrowserWorkbook.Read(workbook)[0].Layout.ConditionalFormats!);
        Assert.Equal("#68D391", rule.Fill);
    }

    [Fact]
    public void ProjectsColorScaleStopsAndPreservesWorkbookXmlOnSave()
    {
        using var workbook = CreateWorkbook(
            Group("A1:A30", Scale("3", """<cfvo type="num" val="-10"/><cfvo type="num" val="50"/>""")),
            Group("B1:B30", Scale("1", """<cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/>""", midpoint: true)),
            Group("C1:C30", Scale("2", """<cfvo type="min"/><cfvo type="num" val="10"/><cfvo type="max"/>""", midpoint: true)),
            Group("A1:B30", Comparison("4", "greaterThan", ["5"])));
        var rules = BrowserWorkbook.Read(workbook)[0].Layout.ConditionalFormats!;
        Assert.Collection(rules,
            rule => Assert.Equal(new(new(1, 2, 30, 2), 1,
                ColorScale: new(new("min", "#000000"), new("max", "#FFFFFF"), new("percentile", "#00FF00", 50)), Editable: true), rule),
            rule => Assert.Equal(new(new(1, 3, 30, 3), 2,
                ColorScale: new(new("min", "#000000"), new("max", "#FFFFFF"), new("num", "#00FF00", 10)), Editable: true), rule),
            rule => Assert.Equal(new(new(1, 1, 30, 1), 3,
                ColorScale: new(new("num", "#000000", -10), new("num", "#FFFFFF", 50)), Editable: true), rule),
            rule => Assert.Equal(new BrowserConditionalComparison("greaterThan", 5), rule.Comparison));

        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, [new("Field log", "A1", "25")]);
        var reopened = BrowserWorkbook.Read(saved)[0];
        Assert.Equal(rules, reopened.Layout.ConditionalFormats);
        Assert.Null(Assert.Single(reopened.Cells, cell => cell.Address == "A1").Format);
        workbook.Position = saved.Position = 0;
        using var before = SpreadsheetDocument.Open(workbook, false);
        using var after = SpreadsheetDocument.Open(saved, false);
        Assert.Equal(ConditionalXml(before), ConditionalXml(after));
        Assert.Equal(before.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.OuterXml,
            after.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.OuterXml);
    }

    [Fact]
    public void SkipsUnsupportedThresholdsAndBoundsColorScaleRangesSeparatelyFromBars()
    {
        const string minMax = """<cfvo type="min"/><cfvo type="max"/>""";
        using var workbook = CreateWorkbook(
            Group("A1:A2", Comparison("1", "lessThan", ["A1"]), Comparison("2", "greaterThan", ["1+1"]),
                Comparison("3", "equal", ["1e999"]), Comparison("4", "between", ["1"]),
                Comparison("5", "notBetween", ["1", "2", "3"]), Comparison("6", "lessThan", ["1", "2"])),
            Group("A1:A2",
                Scale("7", """<cfvo type="percentile" val="0"/><cfvo type="max"/>"""),
                Scale("8", """<cfvo type="min"/><cfvo type="percentile" val="101"/><cfvo type="max"/>""", midpoint: true),
                Scale("9", """<cfvo type="min"/><cfvo type="formula" val="10"/><cfvo type="max"/>""", midpoint: true),
                Scale("10", """<cfvo type="min"/><cfvo type="percent" val="50"/><cfvo type="max"/>""", midpoint: true),
                Scale("11", minMax, midpoint: true)),
            Group("A1:A10001", Scale("12", minMax)),
            Group("A1 A3", Scale("13", minMax)),
            Group("A1:A100", Scale("16", minMax)),
            Group("A1:H500", Scale("14", minMax), Bar("15")));

        var rules = BrowserWorkbook.Read(workbook)[0].Layout.ConditionalFormats!;
        Assert.Collection(rules,
            rule => Assert.Equal(14u, rule.Priority),
            rule => Assert.Equal(15u, rule.Priority));
    }

    private static string Comparison(string priority, string operation, string[] operands, int style = 0) =>
        $"""<cfRule xmlns="{Namespace}" type="cellIs" priority="{priority}" dxfId="{style}" stopIfTrue="1" operator="{operation}">{string.Concat(operands.Select(operand => $"<formula>{new XText(operand)}</formula>"))}</cfRule>""";

    private static string Scale(string priority, string stops, bool midpoint = false) =>
        $"""<cfRule xmlns="{Namespace}" type="colorScale" priority="{priority}"><colorScale>{stops}<color rgb="FF000000"/>{(midpoint ? """<color indexed="3"/>""" : "")}<color rgb="FFFFFFFF"/></colorScale></cfRule>""";

    private static string[] ConditionalXml(SpreadsheetDocument document) =>
        document.WorkbookPart!.WorksheetParts.First().Worksheet!.Elements<ConditionalFormatting>()
            .Select(rule => rule.OuterXml).ToArray();

    private static ConditionalFormatting Group(string range, params string[] rules) => new()
    {
        SequenceOfReferences = new ListValue<StringValue> { InnerText = range },
        InnerXml = string.Concat(rules)
    };

    private static string TextRule(string type, string priority, string style, string formula, string attributes = "") =>
        $"""<cfRule xmlns="{Namespace}" type="{type}" priority="{priority}" dxfId="{style}" {attributes}><formula>{new XText(formula)}</formula></cfRule>""";

    private static string Bar(string priority, string minimum = "min", string color = "rgb=\"FF9BD2C1\"", string lengths = "") =>
        $"""<cfRule xmlns="{Namespace}" type="dataBar" priority="{priority}"><dataBar {lengths}><cfvo type="{minimum}" val="0"/><cfvo type="max" val="0"/><color {color}/></dataBar></cfRule>""";

    private const string Namespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private static MemoryStream CreateWorkbook(params ConditionalFormatting[] rules)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            workbook.Workbook = new Workbook(new Sheets());
            var fieldLog = workbook.AddNewPart<WorksheetPart>();
            fieldLog.Worksheet = new Worksheet(new SheetData(new Row(new Cell(new InlineString(new Text("Qualifies")))
            {
                CellReference = "K10", DataType = CellValues.InlineString
            }) { RowIndex = 10 }));
            fieldLog.Worksheet.Append(rules);
            workbook.Workbook.Sheets!.Append(new Sheet { Name = "Field log", SheetId = 1, Id = workbook.GetIdOfPart(fieldLog) });
            var inputs = workbook.AddNewPart<WorksheetPart>();
            inputs.Worksheet = new Worksheet(new SheetData());
            workbook.Workbook.Sheets.Append(new Sheet { Name = "Inputs", SheetId = 2, Id = workbook.GetIdOfPart(inputs) });
            var styles = workbook.AddNewPart<WorkbookStylesPart>();
            styles.Stylesheet = new Stylesheet
            {
                InnerXml = $"""
                    <dxfs xmlns="{Namespace}" count="4">
                      <dxf><font><b/><color rgb="FF155346"/></font><fill><patternFill><bgColor rgb="FFD9EDE1"/></patternFill></fill></dxf>
                      <dxf><font><b val="0"/><color rgb="FF783D2C"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFF7E5D8"/></patternFill></fill></dxf>
                      <dxf><font><color auto="1"/></font><fill><patternFill><bgColor indexed="99"/></patternFill></fill></dxf>
                      <dxf><fill><patternFill patternType="solid"><bgColor rgb="FF68D391"/></patternFill></fill></dxf>
                    </dxfs>
                    """
            };
        }
        stream.Position = 0;
        return stream;
    }
}
