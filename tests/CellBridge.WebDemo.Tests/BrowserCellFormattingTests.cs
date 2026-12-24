using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserCellFormattingTests
{
    [Fact]
    public void WritesBlankAndFormulaFormattingAndReusesStylesAcrossSaves()
    {
        using var source = CreateWorkbook(imported: false);
        const string name = "École d'Art & 明朝_x0001_";
        var format = JsonSerializer.Deserialize<BrowserCellFormat>("""
            {"underline":true,"strike":true,"wrap":true,"horizontal":"justify","vertical":"center",
             "fontName":"École d'Art & 明朝_x0001_","fontSize":18.5}
            """, JsonSerializerOptions.Web)!;
        using var saved = BrowserWorkbook.Apply(source, [Edit("A1", format), Edit("B2", format)]);
        using var extended = BrowserWorkbook.Apply(saved, [Edit("C2", format)]);
        using (var document = Open(extended))
        {
            var formula = CellAt(document, "A1");
            var style = FormatOf(document, formula);
            var font = FontOf(document, style);
            Assert.Equal("1+2", formula.CellFormula!.Text);
            Assert.Equal("3", formula.CellValue!.Text);
            Assert.Null(CellAt(document, "B2").CellValue);
            Assert.Equal(formula.StyleIndex!.Value, CellAt(document, "B2").StyleIndex!.Value);
            Assert.Equal(formula.StyleIndex.Value, CellAt(document, "C2").StyleIndex!.Value);
            Assert.NotNull(font.Underline);
            Assert.NotNull(font.Strike);
            Assert.Equal("École d'Art & 明朝_x005F_x0001_", font.FontName!.Val!.Value);
            Assert.Equal(18.5, font.FontSize!.Val!.Value);
            Assert.Equal(HorizontalAlignmentValues.Justify, style.Alignment!.Horizontal!.Value);
            Assert.Equal(VerticalAlignmentValues.Center, style.Alignment.Vertical!.Value);
            Assert.True(style.Alignment.WrapText!.Value);
            Assert.Equal(2U, Styles(document).Fonts!.Count!.Value);
            Assert.Equal(2U, Styles(document).CellFormats!.Count!.Value);
            AssertValid(document);
        }

        extended.Position = 0;
        var sheet = Assert.Single(BrowserWorkbook.Read(extended));
        var blank = Assert.Single(sheet.Cells, cell => cell.Address == "B2");
        Assert.Null(blank.Format);
        Assert.Equal(new BrowserCellAppearance(name, 18.5, true, true, "justify", "center", true),
            sheet.Layout.Appearances[blank.AppearanceId!.Value]);
        var json = JsonSerializer.SerializeToElement(BrowserWorkbookSheetResponse.Create(sheet), JsonSerializerOptions.Web);
        var appearance = json.GetProperty("layout").GetProperty("appearances").GetProperty(blank.AppearanceId.Value.ToString());
        Assert.Equal(18.5, appearance.GetProperty("fontSize").GetDouble());

        extended.Position = 0;
        using var repeated = BrowserWorkbook.Apply(extended, [Edit("B2", format)]);
        Assert.Equal(extended.ToArray(), repeated.ToArray());
    }

    [Fact]
    public void PatchesEffectiveNamedStyleAndResetsNameAndSizeWithoutChangingOtherProperties()
    {
        using var source = CreateWorkbook(imported: true);
        var before = Assert.Single(BrowserWorkbook.Read(source));
        var original = before.Layout.Appearances[before.Layout.RowAppearances[3]];
        Assert.Equal(new BrowserCellAppearance("Aptos", 13, true, true, "left", "top", true, 2), original);

        source.Position = 0;
        using var saved = BrowserWorkbook.Apply(source,
            [Edit("A1", new(FontName: "Georgia", FontSize: 409, Wrap: false))]);
        using (var document = Open(saved))
        {
            var style = FormatOf(document, CellAt(document, "A1"));
            var font = FontOf(document, style);
            Assert.Equal("Georgia", font.FontName!.Val!.Value);
            Assert.Equal(409d, font.FontSize!.Val!.Value);
            Assert.Null(font.FontScheme);
            Assert.Equal(UnderlineValues.Double, font.Underline!.Val!.Value);
            Assert.NotNull(font.Strike);
            Assert.NotNull(font.Italic);
            Assert.Equal("FF163250", font.Color!.Rgb!.Value);
            Assert.Equal(1U, style.FormatId!.Value);
            Assert.False(style.Protection!.Locked!.Value);
            Assert.Equal(2U, style.Alignment!.Indent!.Value);
            Assert.Equal(15U, style.Alignment.TextRotation!.Value);
            Assert.Equal(HorizontalAlignmentValues.Left, style.Alignment.Horizontal!.Value);
            Assert.Equal(VerticalAlignmentValues.Top, style.Alignment.Vertical!.Value);
            Assert.Null(style.Alignment.WrapText);
            using var originalDocument = Open(source);
            Assert.Equal(Styles(originalDocument).CellStyleFormats!.OuterXml, Styles(document).CellStyleFormats!.OuterXml);
            Assert.Equal(Styles(originalDocument).Fonts!.Elements<Font>().ElementAt(1).OuterXml,
                Styles(document).Fonts!.Elements<Font>().ElementAt(1).OuterXml);
            Assert.Equal(FormatOf(originalDocument, CellAt(originalDocument, "B1")).OuterXml,
                FormatOf(document, CellAt(document, "B1")).OuterXml);
            AssertValid(document);
        }

        saved.Position = 0;
        using var restored = BrowserWorkbook.Apply(saved, [Edit("A1", new(FontName: "", FontSize: 0, Wrap: true))]);
        using (var document = Open(restored))
        {
            var style = FormatOf(document, CellAt(document, "A1"));
            Assert.Equal(1U, style.FontId!.Value);
            Assert.Equal(FontSchemeValues.Minor, FontOf(document, style).FontScheme!.Val!.Value);
            AssertValid(document);
        }
        restored.Position = 0;
        var sheet = Assert.Single(BrowserWorkbook.Read(restored));
        var cell = Assert.Single(sheet.Cells, cell => cell.Address == "A1");
        Assert.Equal(original, sheet.Layout.Appearances[cell.AppearanceId!.Value]);
    }

    [Fact]
    public void ProjectsInheritedAppearancesAndCopiesExplicitOffValues()
    {
        using var source = CreateWorkbook(imported: true);
        var sheet = Assert.Single(BrowserWorkbook.Read(source));
        var normal = sheet.Layout.Appearances[0];
        Assert.Equal("Calibri", normal.FontName);
        Assert.Equal(11d, normal.FontSize);
        Assert.Equal("top", normal.Vertical);
        Assert.True(normal.Strike);
        var row = sheet.Layout.Appearances[sheet.Layout.RowAppearances[3]];
        Assert.Equal(row, sheet.Layout.Appearances[sheet.Layout.ColumnAppearances[1]]);
        var empty = sheet.Layout.Appearances[sheet.Layout.ColumnAppearances[2]];
        Assert.Equal(new BrowserCellAppearance(), empty);
        var explicitCell = Assert.Single(sheet.Cells, cell => cell.Address == "C1");
        Assert.Equal(empty, sheet.Layout.Appearances[explicitCell.AppearanceId!.Value]);

        source.Position = 0;
        using var saved = BrowserWorkbook.Apply(source,
        [
            Edit("A3", new(Underline: empty.Underline, Strike: empty.Strike, Wrap: empty.Wrap,
                Horizontal: empty.Horizontal ?? "general", Vertical: empty.Vertical ?? "bottom",
                FontName: normal.FontName, FontSize: normal.FontSize)),
            Edit("B2", new(Underline: row.Underline, Strike: row.Strike, Wrap: row.Wrap,
                Horizontal: row.Horizontal, Vertical: row.Vertical, FontName: row.FontName, FontSize: row.FontSize))
        ]);
        var projected = Assert.Single(BrowserWorkbook.Read(saved));
        var cleared = Assert.Single(projected.Cells, cell => cell.Address == "A3");
        Assert.Equal(new BrowserCellAppearance("Calibri", 11, Indent: 2), projected.Layout.Appearances[cleared.AppearanceId!.Value]);
        var copied = Assert.Single(projected.Cells, cell => cell.Address == "B2");
        Assert.Equal(row with { Indent = 0 }, projected.Layout.Appearances[copied.AppearanceId!.Value]);
        using var document = Open(saved);
        var clearedAlignment = FormatOf(document, CellAt(document, "A3")).Alignment!;
        Assert.Equal(15U, clearedAlignment.TextRotation!.Value);
        AssertValid(document);
    }

    [Theory]
    [InlineData("""{"underline":"true"}""")]
    [InlineData("""{"strike":1}""")]
    [InlineData("""{"wrap":[]}""")]
    [InlineData("""{"horizontal":true}""")]
    [InlineData("""{"vertical":{}}""")]
    [InlineData("""{"fontName":1}""")]
    [InlineData("""{"fontSize":"12"}""")]
    public void RejectsWrongJsonTypes(string json) =>
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserCellFormat>(json, JsonSerializerOptions.Web));

    [Theory]
    [InlineData("Left", null, null, null)]
    [InlineData(null, "middle", null, null)]
    [InlineData(null, null, "Arial, serif", null)]
    [InlineData(null, null, " Arial", null)]
    [InlineData(null, null, "Bad\u0001Name", null)]
    [InlineData(null, null, "<Arial>", null)]
    [InlineData(null, null, null, -1.0)]
    [InlineData(null, null, null, 0.5)]
    [InlineData(null, null, null, 409.1)]
    [InlineData(null, null, null, double.NaN)]
    [InlineData(null, null, null, double.PositiveInfinity)]
    public void RejectsInvalidValuesBeforeApplyingChanges(string? horizontal, string? vertical, string? font, double? size)
    {
        using var source = CreateWorkbook(imported: false);
        var original = source.ToArray();
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(source,
        [
            Edit("A1", new(Underline: true)),
            Edit("B2", new(Horizontal: horizontal, Vertical: vertical, FontName: font, FontSize: size))
        ]));
        Assert.Equal(original, source.ToArray());
    }

    [Fact]
    public void EnforcesFontNameLength()
    {
        using var source = CreateWorkbook(imported: false);
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(source, [Edit("A1", new(FontName: new string('A', 129)))]));
        source.Position = 0;
        using var saved = BrowserWorkbook.Apply(source, [Edit("A1", new(FontName: new string('A', 128), FontSize: 1))]);
        using var document = Open(saved);
        Assert.Equal(new string('A', 128), FontOf(document, FormatOf(document, CellAt(document, "A1"))).FontName!.Val!.Value);
    }

    private static BrowserChange Edit(string address, BrowserCellFormat format) =>
        new("Sheet", address, "", Format: format, FormatOnly: true);

    private static SpreadsheetDocument Open(MemoryStream stream)
    {
        stream.Position = 0;
        return SpreadsheetDocument.Open(stream, false);
    }

    private static Stylesheet Styles(SpreadsheetDocument document) => document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;

    private static Cell CellAt(SpreadsheetDocument document, string address) =>
        Assert.Single(document.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>(),
            cell => cell.CellReference?.Value == address);

    private static CellFormat FormatOf(SpreadsheetDocument document, Cell cell) =>
        Styles(document).CellFormats!.Elements<CellFormat>().ElementAt((int)cell.StyleIndex!.Value);

    private static Font FontOf(SpreadsheetDocument document, CellFormat style) =>
        Styles(document).Fonts!.Elements<Font>().ElementAt((int)style.FontId!.Value);

    private static void AssertValid(SpreadsheetDocument document)
    {
        var errors = new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document).ToArray();
        Assert.True(errors.Length == 0, string.Join("\n", errors.Select(error => $"{error.Path?.XPath}: {error.Description}")));
    }

    private static MemoryStream CreateWorkbook(bool imported)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            var sheet = workbook.AddNewPart<WorksheetPart>();
            workbook.Workbook = new Workbook(new Sheets(new Sheet { Name = "Sheet", SheetId = 1U, Id = workbook.GetIdOfPart(sheet) }));
            var formula = new Cell(new CellFormula("1+2"), new CellValue("3")) { CellReference = "A1" };
            if (imported)
            {
                var named = Xf(1, null, new Alignment
                {
                    Horizontal = HorizontalAlignmentValues.Left, Vertical = VerticalAlignmentValues.Top, WrapText = true,
                    Indent = 2U, TextRotation = 15U
                });
                var inherited = Xf(2, 1, new Alignment { Horizontal = HorizontalAlignmentValues.Right });
                inherited.ApplyFont = false;
                inherited.ApplyAlignment = false;
                inherited.ApplyProtection = true;
                inherited.AppendChild(new Protection { Locked = false });
                workbook.AddNewPart<WorkbookStylesPart>().Stylesheet = new Stylesheet(
                    new Fonts(new Font(new Strike(), new FontSize { Val = 11 }, new FontName { Val = "Calibri" }),
                        new Font(new Italic(), new Strike(), new Underline { Val = UnderlineValues.Double },
                            new FontSize { Val = 13 }, new Color { Rgb = "FF163250" }, new FontName { Val = "Aptos" },
                            new FontScheme { Val = FontSchemeValues.Minor }),
                        new Font()) { Count = 3U },
                    new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }),
                        new Fill(new PatternFill { PatternType = PatternValues.Gray125 })) { Count = 2U },
                    new Borders(new Border()) { Count = 1U },
                    new CellStyleFormats(Xf(0), named) { Count = 2U },
                    new CellFormats(Xf(0, 0, new Alignment { Vertical = VerticalAlignmentValues.Top }),
                        inherited, Xf(2, 0)) { Count = 3U },
                    new CellStyles(new CellStyle { Name = "Normal", FormatId = 0U, BuiltinId = 0U },
                        new CellStyle { Name = "Named", FormatId = 1U }) { Count = 2U });
                formula.StyleIndex = 1U;
                sheet.Worksheet = new Worksheet(
                    new Columns(new Column { Min = 1, Max = 1, Style = 1U }, new Column { Min = 2, Max = 2, Style = 2U }),
                    new SheetData(new Row(formula, Number("B1", 1), Number("C1", 2)) { RowIndex = 1U },
                        new Row { RowIndex = 3U, StyleIndex = 1U, CustomFormat = true }));
            }
            else
                sheet.Worksheet = new Worksheet(new SheetData(new Row(formula) { RowIndex = 1U }));
        }
        stream.Position = 0;
        return stream;
    }

    private static CellFormat Xf(uint fontId, uint? baseId = null, Alignment? alignment = null)
    {
        var format = new CellFormat
        {
            FontId = fontId, FillId = 0U, NumberFormatId = 0U, BorderId = 0U, FormatId = baseId
        };
        if (alignment is not null)
            format.AppendChild(alignment);
        return format;
    }

    private static Cell Number(string address, uint style) =>
        new(new CellValue("4")) { CellReference = address, StyleIndex = style };
}
