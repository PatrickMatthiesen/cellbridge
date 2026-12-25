using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserImportedFormulaTests
{
    private const string NumericFallback = """IFERROR(__xludf.DUMMYFUNCTION("INDIRECT(""Bad!A1"")"&"+1"),1100.0)""";
    private const string TextFallback = """IFERROR(__xludf.DUMMYFUNCTION("A1"),"FALSE")""";
    private const string EmptyFallback = """IFERROR(__xludf.DUMMYFUNCTION("A1"),"")""";
    private static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    [Fact]
    public void UsesFixedResultsInBothCalculationOrdersAndPreservesFormulasOnSave()
    {
        using var workbook = CreateWorkbook(new Row(
            MakeCell("A1", "999", "B1*2+F1"), MakeCell("B1", "999", NumericFallback),
            MakeCell("C1", null, TextFallback), MakeCell("D1", "999", EmptyFallback),
            MakeCell("E1", "999", """IF(D1="","empty","wrong")&C1"""), MakeCell("F1", "2")));

        var original = BrowserWorkbook.Read(workbook).Single();
        AssertResults(original, "2202");
        using var json = JsonDocument.Parse(JsonSerializer.Serialize(
            BrowserWorkbookSheetResponse.Create(original), JsonSerializerOptions.Web));
        var projected = json.RootElement.GetProperty("cells");
        Assert.False(projected[0].TryGetProperty("fixedImportedResult", out _));
        Assert.True(projected[1].GetProperty("fixedImportedResult").GetBoolean());
        Assert.Equal("", projected[3].GetProperty("value").GetString());

        var markup = FormulaMarkup(workbook, out var cachedCount);
        Assert.Equal(4, cachedCount);
        BrowserChange[] changes = [new("Sheet1", "F1", "4")];
        workbook.Position = 0;
        AssertResults(BrowserWorkbook.Preview(workbook, changes).Single(), "2204");
        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        AssertResults(BrowserWorkbook.Read(saved).Single(), "2204");
        Assert.Equal(markup, FormulaMarkup(saved, out cachedCount));
        Assert.Equal(0, cachedCount);

        static void AssertResults(BrowserSheet sheet, string total)
        {
            var cells = sheet.Cells.ToDictionary(cell => cell.Address);
            Assert.Equal(new BrowserCell("A1", total, "=B1*2+F1", false, true, "formula", ResultType: "number"), cells["A1"]);
            Assert.Equal(new BrowserCell("B1", "1100", "=" + NumericFallback, true, true, "formula", ResultType: "number",
                FixedImportedResult: true), cells["B1"]);
            Assert.Equal(new BrowserCell("C1", "FALSE", "=" + TextFallback, true, true, "formula", ResultType: "text",
                FixedImportedResult: true), cells["C1"]);
            Assert.Equal(new BrowserCell("D1", "", "=" + EmptyFallback, true, true, "formula", ResultType: "text",
                FixedImportedResult: true), cells["D1"]);
            Assert.Equal("emptyFALSE", cells["E1"].Value);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void CalculatesFormulasAboveAuthoringLimitsButRejectsOverwritingThem(bool limitLength)
    {
        var (stored, displayed) = FormulaAtAuthoringLimit(limitLength, extra: 1);
        using var workbook = CreateWorkbook(new Row(
            MakeCell("A1", "99", "B1&\"!\""), MakeCell("B1", "99", stored), MakeCell("C1", "2")));

        CheckResults(BrowserWorkbook.Read(workbook).Single(), "2");
        BrowserChange[] changes = [new("Sheet1", "C1", "4")];
        workbook.Position = 0;
        CheckResults(BrowserWorkbook.Preview(workbook, changes).Single(), "4");
        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        CheckResults(BrowserWorkbook.Read(saved).Single(), "4");

        foreach (var change in new BrowserChange[] { new("Sheet1", "B1", "8"), new("Sheet1", "D1", displayed, Formula: true) })
        {
            workbook.Position = 0;
            var preview = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(workbook, [change]));
            workbook.Position = 0;
            var apply = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, [change]));
            Assert.Equal(preview.Message, apply.Message);
        }

        void CheckResults(BrowserSheet sheet, string value)
        {
            var cells = sheet.Cells.ToDictionary(cell => cell.Address);
            Assert.Equal(value + "!", cells["A1"].Value);
            Assert.Equal(displayed, cells["B1"].Formula);
            Assert.Equal(value, cells["B1"].Value);
            Assert.True(cells["B1"].Calculated);
            Assert.True(cells["B1"].ReadOnly);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void CanReplaceAndRestoreAFormulaAtTheAuthoringLimit(bool limitLength)
    {
        var (stored, displayed) = FormulaAtAuthoringLimit(limitLength, extra: 0);
        using var workbook = CreateWorkbook(new Row(MakeCell("B1", "99", stored), MakeCell("C1", "2")));
        var original = BrowserWorkbook.Read(workbook).Single().Cells[0];
        Assert.False(original.ReadOnly);
        Assert.Equal(displayed, original.Formula);
        Assert.Equal("2", original.Value);

        workbook.Position = 0;
        using var overwritten = BrowserWorkbook.Apply(workbook, [new("Sheet1", "B1", "8")]);
        BrowserChange[] restore = [new("Sheet1", "B1", original.Formula!, Formula: true)];
        Assert.Equal(original, BrowserWorkbook.Preview(overwritten, restore).Single().Cells[0]);
        overwritten.Position = 0;
        using var restored = BrowserWorkbook.Apply(overwritten, restore);
        Assert.Equal(original, BrowserWorkbook.Read(restored).Single().Cells[0]);
    }

    private static (string Stored, string Displayed) FormulaAtAuthoringLimit(bool limitLength, int extra)
    {
        if (limitLength)
        {
            const string tail = "C1)";
            var formula = "TEXTJOIN(\"\",TRUE,".PadRight(1_023 + extra - tail.Length) + tail;
            return ("_xlfn." + formula, "=" + formula);
        }

        // The root call and C1 use two of the 128 expressions.
        var sum = "SUM(C1," + string.Join(',', Enumerable.Repeat("0", 126 + extra)) + ")";
        return (sum, "=" + sum);
    }

    [Theory]
    [InlineData("-1.25e2", "-125", "number")]
    [InlineData("\"X\"\"Y\"", "X\"Y", "text")]
    public void ReadsSignedNumbersAndEscapedTextLiterals(string literal, string value, string type)
    {
        using var workbook = CreateWorkbook(new Row(
            MakeCell("A1", null, $"iferror ( __XLUDF.DUMMYFUNCTION ( \"A1\" ) , {literal} ) ")));
        var cell = Assert.Single(BrowserWorkbook.Read(workbook).Single().Cells);
        Assert.True(cell.FixedImportedResult);
        Assert.Equal(value, cell.Value);
        Assert.Equal(type, cell.ResultType);
    }

    [Theory]
    [InlineData("A1", "=" + NumericFallback, true)]
    [InlineData("B1", "=" + NumericFallback, true)]
    [InlineData("B1", "33", false)]
    public void RejectsAuthoringAndOverwritingFixedResults(string address, string value, bool formula)
    {
        using var workbook = CreateWorkbook(new Row(MakeCell("A1", "1"), MakeCell("B1", "9", NumericFallback)));
        BrowserChange[] changes = [new("Sheet1", address, value, Formula: formula)];
        var preview = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(workbook, changes));
        workbook.Position = 0;
        var save = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, changes));
        Assert.Equal(preview.Message, save.Message);
        Assert.Contains(address, save.Message);
    }

    [Theory]
    [InlineData("=" + NumericFallback)]
    [InlineData(NumericFallback + "+1")]
    [InlineData("""IFERROR((__xludf.DUMMYFUNCTION("A1")),1)""")]
    [InlineData("""IFERROR(__xludf.DUMMYFUNCTION("A1"&A1),1)""")]
    [InlineData("""IFERROR(__xludf.DUMMYFUNCTION("A1","B1"),1)""")]
    [InlineData("""IFERROR(__xludf.DUMMYFUNCTION("A1),1)""")]
    [InlineData("""IFERROR(__xludf.DUMMYFUNCTION("A1"),A1)""")]
    [InlineData("""IFERROR(__xludf.DUMMYFUNCTION("A1"),1+2)""")]
    [InlineData("""IFERROR(__xludf.DUMMYFUNCTION("A1"),"X"&"Y")""")]
    [InlineData("""IFERROR(__xludf.DUMMYFUNCTION("A1"),1e999)""")]
    [InlineData("""IFERROR(__xludf.DUMMYFUNCTION("A1"),TRUE)""")]
    [InlineData("""IFERROR(__xludf.OTHER("A1"),1)""")]
    [InlineData("""IFERROR(_xlfn.__xludf.DUMMYFUNCTION("A1"),1)""")]
    public void RejectsUnrecognizedShapes(string formula)
    {
        var cell = MakeCell("B1", "99", formula);
        AssertUnavailable(cell);
    }

    [Fact]
    public void AppliesImportedLengthAndExpressionLimits()
    {
        AssertUnavailable(MakeCell("B1", "99", $"IFERROR(__xludf.DUMMYFUNCTION(\"{new string('x', 1536)}\"),1)"));
        var opaque = string.Join('&', Enumerable.Repeat("\"x\"", 193));
        AssertUnavailable(MakeCell("B1", "99", $"IFERROR(__xludf.DUMMYFUNCTION({opaque}),1)"));
    }

    [Fact]
    public void ExcludesSharedArrayAndCellMetadata()
    {
        var shared = MakeCell("B1", "99", NumericFallback);
        shared.CellFormula!.FormulaType = CellFormulaValues.Shared;
        shared.CellFormula.Reference = "B1:B2";
        shared.CellFormula.SharedIndex = 0U;
        var follower = MakeCell("B2", "99", "");
        follower.CellFormula!.FormulaType = CellFormulaValues.Shared;
        follower.CellFormula.SharedIndex = 0U;
        AssertUnavailable(shared, new Row(follower));

        var array = MakeCell("B1", "99", NumericFallback);
        array.CellFormula!.FormulaType = CellFormulaValues.Array;
        array.CellFormula.Reference = "B1";
        AssertUnavailable(array);

        var metadata = MakeCell("B1", "99", NumericFallback);
        metadata.CellMetaIndex = 1U;
        AssertUnavailable(metadata);
    }

    [Fact]
    public void ExcludesSemanticFormulaMetadataEvenWithWhitespaceMarkup()
    {
        var alwaysRecalculate = MakeCell("B1", "99", NumericFallback);
        alwaysRecalculate.CellFormula!.SetAttribute(new OpenXmlAttribute("xml", "space", XNamespace.Xml.NamespaceName, "preserve"));
        alwaysRecalculate.CellFormula.SetAttribute(new OpenXmlAttribute("ca", "", "1"));
        AssertUnavailable(alwaysRecalculate);
    }

    [Theory]
    [InlineData("preserve")]
    [InlineData("default")]
    public void CalculatesWhitespaceMarkedFormulasAndKeepsThemReadOnly(string space)
    {
        var formula = MakeCell("C1", "99", "  A1+1");
        formula.CellFormula!.SetAttribute(new OpenXmlAttribute("xml", "space", XNamespace.Xml.NamespaceName, space));
        using var workbook = CreateWorkbook(new Row(MakeCell("A1", "1"), MakeCell("B1", "99", "C1*2"), formula));
        var original = BrowserWorkbook.Read(workbook).Single().Cells;
        Assert.Equal("4", original[1].Value);
        Assert.Equal("2", original[2].Value);
        Assert.True(original[2].Calculated);
        Assert.True(original[2].ReadOnly);
        Assert.False(original[2].FixedImportedResult);

        workbook.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(workbook, [new("Sheet1", "C1", "3")]));
        var markup = FormulaMarkup(workbook, out _);
        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, [new("Sheet1", "A1", "5")]);
        Assert.Equal("12", BrowserWorkbook.Read(saved).Single().Cells[1].Value);
        Assert.Equal(markup, FormulaMarkup(saved, out _));
    }

    private static void AssertUnavailable(Cell cell, Row? additionalRow = null)
    {
        var first = new Row(MakeCell("A1", "1"), cell, MakeCell("C1", "98", "IFERROR(B1,4)"));
        using var workbook = additionalRow is null ? CreateWorkbook(first) : CreateWorkbook(first, additionalRow);
        workbook.Position = 0;
        var preview = BrowserWorkbook.Preview(workbook, [new("Sheet1", "A1", "2")]).Single();
        foreach (var address in additionalRow is null ? new[] { "B1", "C1" } : new[] { "B1", "B2", "C1" })
        {
            var result = Assert.Single(preview.Cells, cell => cell.Address == address);
            Assert.False(result.Calculated);
            Assert.False(result.FixedImportedResult);
            Assert.Empty(result.Value);
        }
    }

    private static string[] FormulaMarkup(Stream workbook, out int cachedCount)
    {
        workbook.Position = 0;
        using var document = SpreadsheetDocument.Open(workbook, false);
        using var sheet = document.WorkbookPart!.WorksheetParts.Single().GetStream();
        var formulas = XDocument.Load(sheet, LoadOptions.PreserveWhitespace).Descendants(S + "f").ToArray();
        cachedCount = formulas.Count(formula => formula.Parent!.Element(S + "v") is not null);
        return formulas.Select(formula => formula.ToString(SaveOptions.DisableFormatting)).ToArray();
    }

    private static Cell MakeCell(string address, string? value, string? formula = null) => new()
    {
        CellReference = address,
        CellFormula = formula is null ? null : new CellFormula(formula),
        CellValue = value is null ? null : new CellValue(value)
    };

    private static MemoryStream CreateWorkbook(params Row[] rows)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            var sheet = workbook.AddNewPart<WorksheetPart>();
            for (var index = 0; index < rows.Length; index++)
                rows[index].RowIndex = (uint)index + 1U;
            sheet.Worksheet = new Worksheet(new SheetData(rows));
            workbook.Workbook = new Workbook(new Sheets(new Sheet
                { Id = workbook.GetIdOfPart(sheet), SheetId = 1U, Name = "Sheet1" }));
        }
        stream.Position = 0;
        return stream;
    }
}
