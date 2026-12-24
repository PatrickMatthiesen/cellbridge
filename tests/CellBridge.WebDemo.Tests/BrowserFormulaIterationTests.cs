using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserFormulaIterationTests
{
    private static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    [Theory]
    [InlineData("0", "B1+C1")]
    [InlineData("1", "C1+B1")]
    [InlineData("false", "B1+C1")]
    [InlineData("true", "C1+B1")]
    public void RecalculatesFromEitherEntryAndPreservesFormulaMarkup(string calculateAlways, string dependent)
    {
        using var workbook = CreateWorkbook(
            [Formula("A1", dependent), Formula("B1", "C1/8+D1", calculateAlways),
                Formula("C1", "-(-B1)*2", calculateAlways), Input("D1", "3")],
            Settings(("iterate", "true"), ("calcId", "191029"), ("calcMode", "auto"), ("refMode", "A1"),
                ("fullPrecision", "1"), ("iterateCount", "100"), ("iterateDelta", "0.001")));
        var formulaMarkup = ReadPart(workbook, "xl/worksheets/sheet1.xml").Descendants(S + "f").ToArray();
        var originalSettings = ReadPart(workbook, "xl/workbook.xml").Element(S + "calcPr")!;
        workbook.Position = 0;
        var initial = BrowserWorkbook.Read(workbook).Single();
        AssertResults(initial, "12", "4", "8");
        workbook.Position = 0;
        Assert.Throws<InvalidDataException>(() =>
            BrowserWorkbook.Preview(workbook, [new("Sheet1", "B1", "10")]));

        BrowserChange[] changes = [new("Sheet1", "D1", "6")];
        workbook.Position = 0;
        AssertResults(BrowserWorkbook.Preview(workbook, changes).Single(), "24", "8", "16");
        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        AssertResults(BrowserWorkbook.Read(saved).Single(), "24", "8", "16");
        var savedSheet = ReadPart(saved, "xl/worksheets/sheet1.xml");
        Assert.True(formulaMarkup.SequenceEqual(savedSheet.Descendants(S + "f"), XNode.EqualityComparer));
        Assert.All(savedSheet.Descendants(S + "f"), formula => Assert.Null(formula.Parent!.Element(S + "v")));
        var savedSettings = ReadPart(saved, "xl/workbook.xml").Element(S + "calcPr")!;
        foreach (var attribute in originalSettings.Attributes())
            Assert.Equal(attribute.Value, (string?)savedSettings.Attribute(attribute.Name));
    }

    [Theory]
    [InlineData("iterate", "0")]
    [InlineData("iterate", "yes")]
    [InlineData("calcMode", "manual")]
    [InlineData("calcMode", "autoNoTable")]
    [InlineData("refMode", "R1C1")]
    [InlineData("fullPrecision", "false")]
    [InlineData("iterateCount", "0")]
    [InlineData("iterateCount", "-1")]
    [InlineData("iterateCount", "1")]
    [InlineData("iterateDelta", "0")]
    [InlineData("iterateDelta", "NaN")]
    [InlineData("iterateDelta", "INF")]
    public void RejectsUnsupportedSettingsAndExhaustedIterationCounts(string name, string value)
    {
        var settings = name == "iterate" ? Settings((name, value)) : Settings(("iterate", "1"), (name, value));
        using var workbook = CreateWorkbook([Formula("A1", "B1+1"), Formula("B1", "B1/2+1")], settings);
        AssertUnavailable(BrowserWorkbook.Read(workbook).Single(), "A1", "B1");
    }

    [Fact]
    public void RequiresExactlyOneOptIn()
    {
        foreach (var settings in new CalculationProperties[][]
        {
            [], [Settings(("iterate", "1")), Settings(("iterate", "1"))]
        })
        {
            using var workbook = CreateWorkbook([Formula("A1", "A1/2+1")], settings);
            AssertUnavailable(BrowserWorkbook.Read(workbook).Single(), "A1");
        }
    }

    [Theory]
    [InlineData("B1*1.25", "1", null)]
    [InlineData("B1*0.75+1", "1", null)]
    [InlineData("B1*B1", "1", null)]
    [InlineData("0/(1+B1)", "1", null)]
    [InlineData("AVERAGE(B1:B2)", "1", null)]
    [InlineData("ABS(B1)/2+1", "1", null)]
    [InlineData("B1/2+C1", "1", "boolean")]
    [InlineData("B1/2+C1", "1", "string")]
    [InlineData("B1/2+C1", "#DIV/0!", "error")]
    [InlineData("B1/2+C2", "1", null)]
    public void RejectsUnsupportedCyclesEvenWithLargeConfiguredLimits(string expression, string input, string? type)
    {
        CellValues? inputType = type switch
        {
            "boolean" => CellValues.Boolean,
            "string" => CellValues.String,
            "error" => CellValues.Error,
            _ => null
        };
        using var workbook = CreateWorkbook(
            [Formula("A1", "IFERROR(B1,4)"), Formula("B1", expression), Input("C1", input, inputType)],
            Settings(("iterate", "1"), ("iterateCount", "1000"), ("iterateDelta", "1000")));
        AssertUnavailable(BrowserWorkbook.Read(workbook).Single(), "A1", "B1");
    }

    [Fact]
    public void RejectsCachedCycleResultsAsInputsToAnotherCycle()
    {
        using var workbook = CreateWorkbook(
            [Formula("A1", "A1/2+2"), Formula("B1", "B1/2+A1")], Settings(("iterate", "1")));
        var sheet = BrowserWorkbook.Read(workbook).Single();
        Assert.Equal("4", sheet.Cells.Single(cell => cell.Address == "A1").Value);
        AssertUnavailable(sheet, "B1");
    }

    [Fact]
    public void ChargesIterationsToTheWorkbookBudget()
    {
        var zero = "0";
        for (var depth = 0; depth < 6; depth++)
            zero = $"({zero}+{zero})";
        var cells = Enumerable.Range(1, 400).Select(row => Formula($"A{row}", $"A{row}/2+1+{zero}")).ToArray();
        using var workbook = CreateWorkbook(cells, Settings(("iterate", "1")));
        var sheet = BrowserWorkbook.Read(workbook).Single();
        Assert.Equal("2", sheet.Cells.Single(cell => cell.Address == "A1").Value);
        AssertUnavailable(sheet, "A400");
    }

    [Fact]
    public void InvalidCalculateAlwaysDoesNotEnableCalculation()
    {
        using var workbook = CreateWorkbook([Formula("A1", "B1+1", "yes"), Input("B1", "2")]);
        var preview = BrowserWorkbook.Preview(workbook, [new("Sheet1", "B1", "3")]).Single();
        AssertUnavailable(preview, "A1");
        Assert.True(preview.Cells.Single(cell => cell.Address == "A1").ReadOnly);
    }

    private static void AssertResults(BrowserSheet sheet, string total, string first, string second)
    {
        var cells = sheet.Cells.ToDictionary(cell => cell.Address);
        Assert.Equal(total, cells["A1"].Value);
        Assert.Equal(first, cells["B1"].Value);
        Assert.Equal(second, cells["C1"].Value);
        foreach (var address in new[] { "A1", "B1", "C1" })
        {
            Assert.True(cells[address].Calculated);
            Assert.Equal("number", cells[address].ResultType);
        }
        Assert.True(cells["B1"].ReadOnly);
        Assert.True(cells["C1"].ReadOnly);
    }

    private static void AssertUnavailable(BrowserSheet sheet, params string[] addresses)
    {
        foreach (var address in addresses)
        {
            var cell = Assert.Single(sheet.Cells, cell => cell.Address == address);
            Assert.False(cell.Calculated);
            Assert.Empty(cell.Value);
        }
    }

    private static Cell Input(string address, string value, CellValues? type = null) =>
        new() { CellReference = address, CellValue = new CellValue(value), DataType = type };

    private static Cell Formula(string address, string text, string? calculateAlways = null)
    {
        var cell = Input(address, "999");
        var formula = cell.CellFormula = new CellFormula(text);
        if (calculateAlways is not null)
            formula.SetAttribute(new OpenXmlAttribute("ca", "", calculateAlways));
        return cell;
    }

    private static CalculationProperties Settings(params (string Name, string Value)[] attributes)
    {
        var settings = new CalculationProperties();
        foreach (var (name, value) in attributes)
            settings.SetAttribute(new OpenXmlAttribute(name, "", value));
        return settings;
    }

    private static MemoryStream CreateWorkbook(Cell[] cells, params CalculationProperties[] settings)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            var sheet = workbook.AddNewPart<WorksheetPart>();
            var rows = cells.GroupBy(cell => uint.Parse(cell.CellReference!.Value!.TrimStart('A', 'B', 'C', 'D')))
                .Select(group => new Row(group) { RowIndex = group.Key });
            sheet.Worksheet = new Worksheet(new SheetData(rows));
            workbook.Workbook = new Workbook(new Sheets(new Sheet
                { Id = workbook.GetIdOfPart(sheet), SheetId = 1U, Name = "Sheet1" }));
            workbook.Workbook.Append(settings);
        }
        stream.Position = 0;
        return stream;
    }

    private static XElement ReadPart(Stream workbook, string name)
    {
        using var package = new ZipArchive(workbook, ZipArchiveMode.Read, leaveOpen: true);
        using var part = package.GetEntry(name)!.Open();
        return XElement.Load(part);
    }
}
