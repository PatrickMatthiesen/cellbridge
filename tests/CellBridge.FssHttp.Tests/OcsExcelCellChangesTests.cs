using System.IO.Compression;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Client.Excel;

namespace CellBridge.FssHttp.Tests;

public sealed class OcsExcelCellChangesTests
{
    private const string SpreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    [Fact]
    public void Compares_worksheet_xml_written_by_the_workbook_client()
    {
        var empty = OfficeDocumentTemplates.CreateExcelWorkbook();
        var sheetId = Assert.Single(ExcelWorkbook.ListSheets(empty)).SheetId;
        var before = Edit(empty,
            new("A1", ExcelCellValue.Number(42)),
            new("Z2", ExcelCellValue.Boolean(true)),
            new("C4", ExcelCellValue.String("keep")));
        var after = Edit(before,
            new("XFD1048576", ExcelCellValue.Number(-1.25e-10)),
            new("Z2", ExcelCellValue.Boolean(false)),
            new("B2", ExcelCellValue.String(" \t&lt;\u0001_x0041_ ")),
            new("A1", ExcelCellValue.Blank));

        Assert.Equal<OcsExcelCellChange>(
            [new("A1", "blank", ""), new("B2", "inlineStr", " \t&lt;_x0001__x005F_x0041_ "),
                new("Z2", "b", "0"), new("XFD1048576", "n", "-1.25E-10")],
            OcsExcelCellChanges.Compare(Worksheet(before), Worksheet(after))!);

        Assert.Equal(new OcsExcelCellChange("C4", "inlineStr", "keep"),
            Assert.Single(OcsExcelCellChanges.Compare(Worksheet(empty), Worksheet(Edit(empty,
                new ExcelCellEdit("C4", ExcelCellValue.String("keep")))))!));

        byte[] Edit(byte[] package, params ExcelCellEdit[] edits)
        {
            var result = ExcelWorkbook.MergeCells(package, package, sheetId, edits);
            Assert.Equal(ExcelWriteStatus.Success, result.Status);
            return Assert.IsType<byte[]>(result.Package);
        }
    }

    [Fact]
    public void Reads_a_plain_shared_string_reference_replaced_with_inline_text()
    {
        var before = Sheet("<row r='2'><c r='B2' s='9' t='s'><v>12</v></c></row>");
        var after = Sheet("<row r='2'><c r='B2' s='9' t='inlineStr'><is><t xml:space='preserve'>  &amp;lt; _x000D_  </t></is></c></row>");

        Assert.Equal(new OcsExcelCellChange("B2", "inlineStr", "  &lt; _x000D_  "),
            Assert.Single(OcsExcelCellChanges.Compare(before, after)!));
    }

    [Theory]
    [InlineData("<c r='B2'><v>152.5</v></c>", "n", "152.5")]
    [InlineData("<c r='B2' t='b'><v>true</v></c>", "b", "1")]
    [InlineData("<c r='B2' t='b'><v>false</v></c>", "b", "0")]
    [InlineData("", "blank", "")]
    public void Replaces_an_old_shared_string_with_a_literal(string cell, string type, string value)
    {
        var before = Sheet("<row r='2'><c r='B2' t='s'><v>12</v></c></row>");
        var after = Sheet($"<row r='2'>{cell}</row>");
        Assert.Equal(new OcsExcelCellChange("B2", type, value),
            Assert.Single(OcsExcelCellChanges.Compare(before, after)!));
    }

    [Fact]
    public void Clears_styled_cells_and_removes_unstyled_cells()
    {
        var before = Sheet("<row r='2' spans='1:3' ht='18'><c r='A2'><v>4</v></c><c r='C2' s='2'><v>5</v></c></row>",
            "<dimension ref='A2:C2'/>");
        var after = Sheet("<row r='2' spans='3:3' ht='18'><c r='C2' s='2'/></row>", "<dimension ref='C2'/>");

        Assert.Equal<OcsExcelCellChange>([new("A2", "blank", ""), new("C2", "blank", "")],
            OcsExcelCellChanges.Compare(before, after)!);
    }

    [Fact]
    public void Clears_the_last_cell_and_resets_the_dimension_to_a1()
    {
        var before = Sheet("<row r='2' spans='3:3'><c r='C2'><v>5</v></c></row>", "<dimension ref='C2'/>");
        var after = Sheet("", "<dimension ref='A1'/>");

        Assert.Equal(new OcsExcelCellChange("C2", "blank", ""), Assert.Single(OcsExcelCellChanges.Compare(before, after)!));
    }

    [Fact]
    public void Preserves_unchanged_formulas_and_row_and_sheet_markup()
    {
        const string prefix = "<sheetPr/><dimension ref='A1:C1'/><sheetViews><sheetView workbookViewId='0'/></sheetViews>";
        const string suffix = "<mergeCells count='1'><mergeCell ref='A1:B1'/></mergeCells>";
        const string cells = "<c r='A1'><f>2+2</f><v>4</v></c><c r='C1' t='inlineStr'><is><r><t>rich</t></r></is></c>";
        var before = Sheet($"\n  <row r='1' spans='1:3'>{cells}<extLst/></row>\n", prefix, suffix);
        var after = Sheet($"<row r='1' spans='1:3'>{cells}<extLst /></row>", prefix, suffix);

        Assert.Empty(OcsExcelCellChanges.Compare(before, after)!);

        var edited = Sheet($"<row r='1' spans='1:4'>{cells}<c r='D1' t='inlineStr'><is><t/></is></c><extLst/></row>",
            prefix.Replace("A1:C1", "A1:D1"), suffix);
        Assert.Equal(new OcsExcelCellChange("D1", "inlineStr", ""),
            Assert.Single(OcsExcelCellChanges.Compare(before, edited)!));
    }

    [Fact]
    public void Returns_no_changes_for_equivalent_numeric_type_and_boolean_representations()
    {
        var before = Sheet("<row r='1'><c r='A1' t='n'><v>1.0</v></c><c r='B1' t='b'><v>true</v></c></row>");
        var after = Sheet("<row r='1'><c r='A1'><v>1</v></c><c r='B1' t='b'><v>1</v></c></row>");

        Assert.Empty(OcsExcelCellChanges.Compare(before, after)!);
    }

    [Fact]
    public void Recalculation_removes_the_cached_result_but_only_the_literal_is_an_edit()
    {
        var before = Sheet("<row r='1'><c r='A1'><v>2</v></c><c r='B1' t='n'><f>A1+1</f><v>3</v></c></row>");
        var after = Sheet("<row r='1'><c r='A1'><v>5</v></c><c r='B1'><f>A1+1</f></c></row>");
        Assert.Equal(new OcsExcelCellChange("A1", "n", "5"), Assert.Single(OcsExcelCellChanges.Compare(before, after)!));
    }

    [Theory]
    [InlineData("<c r='A1'><f>B1</f><v>1</v></c>", "<c r='A1'><f>B2</f></c>")]
    [InlineData("<c r='A1'><f>B1</f><v>1</v></c>", "<c r='A1'><f>B1</f><v>2</v></c>")]
    [InlineData("<c r='A1'><f>B1</f><v>1</v></c>", "<c r='A1'><v>2</v></c>")]
    [InlineData("<c r='A1'><v>1</v></c>", "<c r='A1'><f>2</f></c>")]
    [InlineData("<c r='A1' t='inlineStr'><is><r><t>rich</t></r></is></c>", "<c r='A1'><v>1</v></c>")]
    [InlineData("<c r='A1'><v>1</v></c>", "<c r='A1' t='inlineStr'><is><t>text</t><r><t>more</t></r></is></c>")]
    [InlineData("<c r='A1'><v>1</v></c>", "<c r='A1' t='inlineStr'><is><t><!-- markup -->text</t></is></c>")]
    [InlineData("<c r='A1'><v>1</v></c>", "<c r='A1' t='inlineStr'><is><t>first</t><t>second</t></is></c>")]
    [InlineData("<c r='A1'><v>1</v></c>", "<c r='A1'><v>2</v><v>3</v></c>")]
    [InlineData("<c r='A1'><v>1</v></c>", "<c r='A1'><v>2</v><extLst/></c>")]
    [InlineData("<c r='A1'><v>1</v></c>", "<c r='A1'>bad<v>2</v></c>")]
    [InlineData("<c r='A1' cm='1'><v>1</v></c>", "<c r='A1' cm='1'><v>2</v></c>")]
    [InlineData("<c r='A1' s='2'><v>1</v></c>", "<c r='A1' s='3'><v>2</v></c>")]
    [InlineData("<c r='A1' s='2'><v>1</v></c>", "")]
    [InlineData("", "<c r='A1' s='0'><v>2</v></c>")]
    [InlineData("<c r='A1'><v>1</v></c>", "<c r='A1' t='s'><v>2</v></c>")]
    [InlineData("<c r='A1' t='s'><v>-1</v></c>", "<c r='A1' t='inlineStr'><is><t>plain</t></is></c>")]
    [InlineData("<c r='A1'><v>1</v></c>", "<c r='A1' t='b'><v>2</v></c>")]
    [InlineData("<c r='A1'><v>1</v></c>", "<c r='A1'><v>NaN</v></c>")]
    [InlineData("<c r='A1'><v>1</v></c>", "<c r='A1'><v>1e999</v></c>")]
    [InlineData("<c r='A1'><v>1</v></c>", "<c r='A1' t='e'><v>#REF!</v></c>")]
    public void Rejects_unsupported_cell_changes(string before, string after)
    {
        Assert.Null(OcsExcelCellChanges.Compare(Sheet($"<row r='1'>{before}</row>"), Sheet($"<row r='1'>{after}</row>")));
    }

    [Theory]
    [InlineData("<row><c r='A1'/></row>")]
    [InlineData("<row r='0'/>")]
    [InlineData("<row r='1048577'/>")]
    [InlineData("<row r='01'/>")]
    [InlineData("<row r='1'/><row r='1'/>")]
    [InlineData("<row r='2'/><row r='1'/>")]
    [InlineData("<row r='1'><c/></row>")]
    [InlineData("<row r='1'><c r='A2'/></row>")]
    [InlineData("<row r='1'><c r='XFE1'/></row>")]
    [InlineData("<row r='1'><c r='a1'/></row>")]
    [InlineData("<row r='1'><c r='A01'/></row>")]
    [InlineData("<row r='1'><c r='$A$1'/></row>")]
    [InlineData("<row r='1'><c r='A1'/><c r='A1'/></row>")]
    [InlineData("<row r='1'><c r='AA1'/><c r='B1'/></row>")]
    [InlineData("<row r='1'><c r='A1'><v>1</v><v>2</v></c></row>")]
    [InlineData("<row r='1'><extLst/><c r='A1'/></row>")]
    [InlineData("<row r='1' spans='4:2'><c r='A1'/></row>")]
    [InlineData("<custom/>")]
    public void Rejects_ambiguous_grid_even_when_it_is_identical(string rows)
    {
        Assert.Null(OcsExcelCellChanges.Compare(Sheet(rows), Sheet(rows)));
    }

    [Fact]
    public void Rejects_worksheet_changes_other_than_supported_cell_edits()
    {
        const string beforeRows = "<row r='1' spans='1:1'><c r='A1'><v>1</v></c></row>";
        const string afterRows = "<row r='1' spans='1:1'><c r='A1'><v>2</v></c></row>";
        const string dimension = "<dimension ref='A1'/>";
        var before = Sheet(beforeRows, dimension);

        Assert.Null(OcsExcelCellChanges.Compare(before, Sheet(afterRows, dimension, "<mergeCells><mergeCell ref='A1:B1'/></mergeCells>")));
        Assert.Null(OcsExcelCellChanges.Compare(before, Sheet(afterRows, dimension, "<sheetData/>")));
        Assert.Null(OcsExcelCellChanges.Compare(before, Sheet(afterRows, dimension + dimension)));
        Assert.Null(OcsExcelCellChanges.Compare(before, Sheet(afterRows)));
        Assert.Null(OcsExcelCellChanges.Compare(before, Sheet(afterRows, "<dimension ref='A1:C1'/>")));
        Assert.Null(OcsExcelCellChanges.Compare(before, Sheet(afterRows, "<dimension ref='XFE1'/>")));
        Assert.Null(OcsExcelCellChanges.Compare(before, Sheet(afterRows.Replace("1:1", "1:4"), dimension)));
        Assert.Null(OcsExcelCellChanges.Compare(before, Sheet(afterRows.Replace("r='1'", "r='1' hidden='1'"), dimension)));
        Assert.Null(OcsExcelCellChanges.Compare(before, Sheet(afterRows + "<row r='2' ht='12'><c r='D2'><v>4</v></c></row>", dimension)));
        Assert.Null(OcsExcelCellChanges.Compare(before, Sheet(afterRows, "<cols><col min='1' max='1' width='12'/></cols>")));
        Assert.Null(OcsExcelCellChanges.Compare(before, XElement.Parse("<worksheet><sheetData/></worksheet>")));
        Assert.Null(OcsExcelCellChanges.Compare(Sheet(beforeRows), before));
    }

    [Fact]
    public void Allows_exactly_128_changes_and_returns_them_in_grid_order()
    {
        static string Rows(int count) => string.Concat(Enumerable.Range(1, count)
            .Select(row => $"<row r='{row}'><c r='A{row}'><v>{row}</v></c></row>"));

        var before = Sheet("");
        var result = OcsExcelCellChanges.Compare(before, Sheet(Rows(128)));
        Assert.NotNull(result);
        Assert.Equal(Enumerable.Range(1, 128).Select(row => $"A{row}"), result.Select(change => change.Address));
        Assert.Null(OcsExcelCellChanges.Compare(before, Sheet(Rows(129))));
    }

    private static XElement Sheet(string rows, string prefix = "", string suffix = "") =>
        XElement.Parse($"<worksheet xmlns='{SpreadsheetNamespace}'>{prefix}<sheetData>{rows}</sheetData>{suffix}</worksheet>",
            LoadOptions.PreserveWhitespace);

    private static XElement Worksheet(byte[] package)
    {
        using var archive = new ZipArchive(new MemoryStream(package));
        using var stream = archive.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        return XElement.Load(stream, LoadOptions.PreserveWhitespace);
    }
}
