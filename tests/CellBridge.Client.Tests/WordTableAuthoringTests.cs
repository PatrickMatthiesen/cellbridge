using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.Client.Tests;

public sealed class WordTableAuthoringTests
{
    private static readonly XNamespace Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    [Fact]
    public void InsertsAtBodySourceThenEditsRowsAndColumnsAndDeletesTable()
    {
        using var original = CreatePackage("""
            <w:p><w:r><w:t>Before</w:t></w:r></w:p>
            <w:p><w:r><w:t>After</w:t></w:r></w:p>
            <w:sectPr/>
            """);
        using var added = Edit(original, new("insert", 0, Rows: 2, Columns: 2));
        Assert.Equal(["p", "tbl", "p", "sectPr"], ReadBody(added).Elements().Select(element => element.Name.LocalName));
        using var populated = EditText(added, 1, 3, "keep");
        using var row = Edit(populated, new("insertRow", 1, Row: 0));
        using var column = Edit(row, new("insertColumn", 1, Column: 1));
        using var appendedRow = Edit(column, new("insertRow", 1, Row: 3));
        using var appendedColumn = Edit(appendedRow, new("insertColumn", 1, Column: 3));
        var expanded = ReadTable(appendedColumn, 1);
        Assert.Equal(4, expanded.Rows.Length);
        Assert.All(expanded.Rows, expandedRow => Assert.Equal(4, expandedRow.Cells.Length));
        Assert.Equal("keep", CellText(expanded.Rows[2].Cells[2]));

        using var deletedRow = Edit(appendedColumn, new("deleteRow", 1, Row: 1));
        using var deletedColumn = Edit(deletedRow, new("deleteColumn", 1, Column: 0));
        var reduced = ReadTable(deletedColumn, 1);
        Assert.Equal(3, reduced.Rows.Length);
        Assert.All(reduced.Rows, reducedRow => Assert.Equal(3, reducedRow.Cells.Length));
        Assert.Equal("keep", CellText(reduced.Rows[1].Cells[1]));

        using var deleted = Edit(deletedColumn, new("deleteTable", 1));
        using var last = Edit(deleted, new("insert", -1));
        Assert.Equal(["p", "p", "tbl", "sectPr"], ReadBody(last).Elements().Select(element => element.Name.LocalName));
        Assert.Equal(["Before", "After"], ReadBody(last).Elements(Word + "p").Select(element => element.Value));
        AssertValid(last);
    }

    [Fact]
    public void EditsImportedNestedTextAndStructureWithoutChangingOuterParagraphs()
    {
        using var original = CreatePackage("""
            <w:p><w:r><w:t>Body before</w:t></w:r></w:p>
            <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>
              <w:tcPr><w:shd w:val="clear" w:fill="C0FFEE"/></w:tcPr>
              <w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="000000A1">
                <w:r><w:rPr><w:i/></w:rPr><w:t>Outer before</w:t></w:r>
              </w:p>
              <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1500"/></w:tblGrid><w:tr><w:tc>
                <w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="000000A2">
                  <w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Inner value</w:t></w:r>
                  <w:r><w:rPr><w:i/></w:rPr><w:t>!</w:t></w:r>
                </w:p>
              </w:tc></w:tr></w:tbl>
              <w:p><w:r><w:t>Outer after</w:t></w:r></w:p>
            </w:tc></w:tr></w:tbl>
            <w:p><w:r><w:t>Body after</w:t></w:r></w:p>
            """);
        var originalBody = ReadBody(original);
        var parent = ReadTable(original, 1).Rows[0].Cells[0];
        var nested = Assert.Single(parent.NestedTables!);
        Assert.Equal(1, nested.BeforeParagraph);
        Assert.Equal(1, nested.Table.TableIndex);
        var inner = Assert.Single(nested.Table.Rows[0].Cells[0].Paragraphs);
        Assert.Equal(1, inner.TableParagraph);
        Assert.Equal("Outer before\n".Length, inner.Offset);
        Assert.Equal([0, 2], parent.Paragraphs.Select(p => p.TableParagraph));

        using var text = EditText(original, 1, inner.TableParagraph!.Value, "Inner updated!");
        using var row = Edit(text, new("insertRow", 1, Row: 1, TableIndex: 1));
        using var shade = Edit(row, new("fill", 1, Row: 1, Color: "#ABCDEF", TableIndex: 1));
        var projectedOuter = ReadTable(shade, 1).Rows[0].Cells[0];
        var projectedInner = Assert.Single(projectedOuter.NestedTables!).Table;
        Assert.Equal("#c0ffee", projectedOuter.Fill);
        Assert.Equal("Outer before\nOuter after", CellText(projectedOuter));
        Assert.Equal("Inner updated!", CellText(projectedInner.Rows[0].Cells[0]));
        var runs = projectedInner.Rows[0].Cells[0].Paragraphs[0].Runs;
        Assert.True(runs[0].Bold);
        Assert.True(runs[1].Italic);
        Assert.Equal("#abcdef", projectedInner.Rows[1].Cells[0].Fill);

        var savedBody = ReadBody(shade);
        Assert.Equal(2, savedBody.Elements(Word + "p").Count());
        Assert.All(originalBody.Elements(Word + "p").Zip(savedBody.Elements(Word + "p")), pair =>
            Assert.True(XNode.DeepEquals(pair.First, pair.Second)));
        var savedCell = savedBody.Elements(Word + "tbl").Single().Elements(Word + "tr").Single().Element(Word + "tc")!;
        var originalCell = originalBody.Descendants(Word + "tc").First();
        Assert.Equal(2, savedCell.Elements(Word + "p").Count());
        Assert.All(originalCell.Elements(Word + "p").Zip(savedCell.Elements(Word + "p")), pair =>
            Assert.True(XNode.DeepEquals(pair.First, pair.Second)));
        var paragraphId = XName.Get("paraId", "http://schemas.microsoft.com/office/word/2010/wordml");
        Assert.Equal("000000A2", (string?)savedCell.Descendants(Word + "p").Skip(1).First().Attribute(paragraphId));
        AssertValid(shade);

        using var deleted = Edit(shade, new("deleteTable", 1, TableIndex: 1));
        var remaining = ReadTable(deleted, 1).Rows[0].Cells[0];
        Assert.Null(remaining.NestedTables);
        Assert.Equal("Outer before\nOuter after", CellText(remaining));
        AssertValid(deleted);
    }

    [Fact]
    public void InsertsNestedTableInSelectedCellAndProtectsItFromIndirectRemoval()
    {
        using var original = CreatePackage("<w:p/>");
        using var table = Edit(original, new("insert", 0, Rows: 2, Columns: 2));
        using var populated = EditText(table, 1, 1, "Keep this paragraph");
        using var nested = Edit(populated, new("insertNested", 1, Column: 1, Rows: 2, Columns: 2));
        var root = ReadTable(nested, 1);
        var selected = root.Rows[0].Cells[1];
        var child = Assert.Single(selected.NestedTables!);
        Assert.Equal(1, child.BeforeParagraph);
        Assert.Equal("Keep this paragraph\n", CellText(selected));
        Assert.Equal(2, child.Table.Rows.Length);
        Assert.Empty(root.Rows[0].Cells[0].NestedTables ?? []);
        Assert.All(root.Cells().Concat(child.Table.Cells()),
            cell => Assert.Equal(new WordTablePadding(60, 144, 60, 144), cell.Padding));
        Assert.Equal(["tcPr", "p", "tbl", "p"], ReadBody(nested).Descendants(Word + "tc").Skip(1).First()
            .Elements().Select(element => element.Name.LocalName));
        foreach (var edit in new WordTableEdit[]
        {
            new("deleteRow", 1), new("deleteColumn", 1, Column: 1), new("deleteTable", 1),
            new("merge", 1, Columns: 2), new("fill", 1, Color: "#123456", TableIndex: 3)
        })
            Assert.Throws<InvalidDataException>(() => Edit(nested, edit));
        using var otherRow = Edit(nested, new("deleteRow", 1, Row: 1));
        Assert.Single(ReadTable(otherRow, 1).Rows[0].Cells[1].NestedTables!);
        Assert.Collection(ReadBody(otherRow).Descendants(Word + "tblPr"), CheckNativeMargins, CheckNativeMargins);
        AssertValid(otherRow);

        static void CheckNativeMargins(XElement properties)
        {
            var margins = Assert.IsType<XElement>(properties.Element(Word + "tblCellMar"));
            Assert.Equal(["60", "144", "60", "144"], margins.Elements().Select(side => (string?)side.Attribute(Word + "w")));
            Assert.All(margins.Elements(), side => Assert.Equal("dxa", (string?)side.Attribute(Word + "type")));
        }
    }

    [Fact]
    public void BoundsTableDepthAndKeepsProtectedNestedContentReadOnly()
    {
        static string Nest(string content) => $"<w:tbl><w:tr><w:tc>{content}<w:p/></w:tc></w:tr></w:tbl>";
        var body = "<w:p><w:r><w:t>Deep</w:t></w:r></w:p>";
        for (var depth = 0; depth < 6; depth++)
            body = Nest(body);
        using var supported = CreatePackage(body);
        var deepest = ReadTable(supported).SelfAndDescendants().Last();
        Assert.Equal(5, deepest.TableIndex);
        Assert.False(deepest.CanInsertNestedTable);
        Assert.Throws<InvalidDataException>(() => Edit(supported, new("insertNested", 0, TableIndex: 5)));
        using var tooDeep = CreatePackage(Nest(body));
        var view = WordEditingPackage.ReadView(tooDeep);
        Assert.Null(view.Layout.Blocks[0].Table);
        Assert.Contains("Deep", Assert.Single(view.Paragraphs[0].Runs).Text);
        Assert.Throws<InvalidDataException>(() => EditText(tooDeep, 0, 0, "Change"));

        using var tracked = CreatePackage(body, "<w:trackRevisions/>");
        Assert.False(ReadTable(tracked).SelfAndDescendants().Last().CanEditStructure);
        Assert.Throws<InvalidDataException>(() => Edit(tracked, new("deleteTable", 0, TableIndex: 5)));
        Assert.Throws<InvalidDataException>(() => EditText(tracked, 0, 0, "Change"));

        using var permission = CreatePackage(Nest(Nest("""
            <w:p><w:permStart w:id="7" w:edGrp="everyone"/>
            <w:r><w:t>Protected range</w:t></w:r><w:permEnd w:id="7"/></w:p>
            """)));
        Assert.Null(WordEditingPackage.ReadView(permission).Layout.Blocks[0].Table);
        Assert.Throws<InvalidDataException>(() => Edit(permission, new("deleteTable", 0, TableIndex: 1)));
        Assert.Throws<InvalidDataException>(() => EditText(permission, 0, 0, "Change"));
    }

    [Fact]
    public void MergesAndSplitsLogicalCellsAndPersistsSizesAndColors()
    {
        using var original = CreatePackage("""
            <w:tbl>
              <w:tblPr/>
              <w:tblGrid><w:gridCol w:w="1200"/><w:gridCol w:w="1800"/><w:gridCol w:w="2400"/></w:tblGrid>
              <w:tr>
                <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>
              </w:tr>
              <w:tr>
                <w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:rPr><w:i/></w:rPr><w:t>E</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>F</w:t></w:r></w:p></w:tc>
              </w:tr>
            </w:tbl>
            """);
        using var merged = Edit(original, new("merge", 0, Rows: 2, Columns: 2));
        var table = ReadTable(merged);
        var cell = table.Rows[0].Cells[0];
        Assert.Equal(2, cell.ColSpan);
        Assert.Equal(2, cell.RowSpan);
        Assert.Equal("A\nB\nD\nE", CellText(cell));
        Assert.True(cell.Paragraphs[0].Runs[0].Bold);
        Assert.True(cell.Paragraphs[3].Runs[0].Italic);
        Assert.Equal("F", CellText(Assert.Single(table.Rows[1].Cells)));

        using var height = Edit(merged, new("rowHeight", 0, Row: 1, Size: 22.25));
        using var width = Edit(height, new("columnWidth", 0, Column: 1, Size: 100));
        using var fill = Edit(width, new("fill", 0, Row: 1, Column: 1, Color: "#ABCDEF"));
        using var border = Edit(fill, new("border", 0, Row: 1, Column: 1, Color: "#1200AB"));
        table = ReadTable(border);
        cell = table.Rows[0].Cells[0];
        Assert.Equal(445, table.Rows[1].HeightTwips);
        Assert.Equal([1200, 2000, 2400], table.Columns);
        Assert.Equal(new WordTableWidth(3200, "twips"), cell.Width);
        Assert.Equal("#abcdef", cell.Fill);
        var edges = Assert.IsType<WordTableBorders>(cell.Borders);
        Assert.All(new[] { edges.Left, edges.Right, edges.Top, edges.Bottom }, edge => Assert.Equal("#1200ab", edge!.Color));
        AssertValid(border);

        using var split = Edit(border, new("split", 0, Row: 1, Column: 1));
        table = ReadTable(split);
        Assert.Equal(["A\nB\nD\nE", "", "C", "", "", "F"], table.Rows.SelectMany(row => row.Cells).Select(CellText));
        Assert.All(table.Rows.SelectMany(row => row.Cells), item =>
        {
            Assert.Equal(1, item.ColSpan);
            Assert.Equal(1, item.RowSpan);
        });
        AssertValid(split);
    }

    [Fact]
    public void EditsImportedGridlessTablesAndKeepsTableStyleAndCellProperties()
    {
        using var original = CreatePackage("""
            <w:tbl>
              <w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr>
              <w:tr>
                <w:trPr><w:tblHeader/></w:trPr>
                <w:tc><w:tcPr><w:vAlign w:val="center"/></w:tcPr><w:p/></w:tc>
                <w:tc><w:p/></w:tc>
              </w:tr>
            </w:tbl>
            """, styles: """<w:style w:type="table" w:styleId="TableGrid"/>""");
        using var column = Edit(original, new("insertColumn", 0, Column: 1));
        using var row = Edit(column, new("insertRow", 0, Row: 0));
        using var filled = Edit(row, new("fill", 0, Row: 1, Color: "#010203"));
        var table = ReadTable(filled);
        Assert.Equal(3, table.Columns.Length);
        Assert.All(table.Rows, item => Assert.True(item.Header));
        Assert.Equal("#010203", table.Rows[1].Cells[0].Fill);
        Assert.Equal("middle", table.Rows[1].Cells[0].VerticalAlign);
        Assert.Equal("TableGrid", (string?)ReadBody(filled).Descendants(Word + "tblStyle").Single().Attribute(Word + "val"));
        AssertValid(filled);
    }

    [Fact]
    public void InsertsFormattedRegisterRowsAndColumnsWithoutCopyingContentsOrIdentifiers()
    {
        const string styles = """
            <w:style w:type="paragraph" w:styleId="Cell"><w:name w:val="Register text"/></w:style>
            <w:style w:type="table" w:styleId="Register">
              <w:name w:val="Project register"/>
              <w:tblPr>
                <w:tblBorders>
                  <w:bottom w:val="single" w:sz="5" w:color="CCDAD6"/>
                  <w:insideH w:val="single" w:sz="4" w:color="CCDAD6"/>
                </w:tblBorders>
              </w:tblPr>
            </w:style>
            """;
        using var original = CreatePackage($"""
            <w:tbl>
              <w:tblPr><w:tblStyle w:val="Register"/><w:tblW w:w="9790" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
              <w:tblGrid><w:gridCol w:w="4014"/><w:gridCol w:w="5776"/></w:tblGrid>
              {Row("16313C", 1, "<w:tblHeader/>", "FFFFFF")}
              {Row("FFFFFF", 3)}
              {Row("F2F5F4", 5)}
              {Row("FFFFFF", 7)}
              {Row("DFEFE9", 9)}
            </w:tbl>
            """, styles: styles);
        using var row = Edit(original, new("insertRow", 0, Row: 1));
        using var column = Edit(row, new("insertColumn", 0, Column: 1));
        var table = ReadTable(column);
        Assert.True(table.FixedLayout);
        Assert.Equal([4014, 5776, 5776], table.Columns);
        Assert.Equal([true, false, false, false, false, false], table.Rows.Select(item => item.Header));
        Assert.All(table.Rows, item => Assert.True(item.CantSplit));
        var fills = new[] { "#16313c", "#ffffff", "#f2f5f4", "#ffffff", "#f2f5f4", "#dfefe9" };
        for (var index = 0; index < table.Rows.Length; index++)
        {
            Assert.All(table.Rows[index].Cells, cell => Assert.Equal(fills[index], cell.Fill));
            Assert.Equal("middle", table.Rows[index].Cells[1].VerticalAlign);
            Assert.Equal("center", Assert.Single(table.Rows[index].Cells[1].Paragraphs).Align);
            Assert.Equal(new WordTableWidth(5776, "twips"), table.Rows[index].Cells[1].Width);
            Assert.Equal("#abc123", table.Rows[index].Cells[1].Borders?.Left?.Color);
            Assert.Empty(CellText(table.Rows[index].Cells[1]));
        }
        Assert.All(table.Rows[1].Cells, cell => Assert.Empty(CellText(cell)));

        XNamespace w14 = "http://schemas.microsoft.com/office/word/2010/wordml";
        var body = ReadBody(column);
        Assert.Single(body.Descendants(Word + "tblHeader"));
        Assert.Equal(6, body.Descendants(Word + "cantSplit").Count());
        Assert.All(body.Descendants(Word + "pStyle"), property => Assert.Equal("Cell", (string?)property.Attribute(Word + "val")));
        Assert.Equal(ReadBody(original).Descendants(Word + "p").Attributes(w14 + "paraId").Select(attribute => attribute.Value),
            body.Descendants(Word + "p").Attributes(w14 + "paraId").Select(attribute => attribute.Value));
        Assert.Equal(ReadBody(original).Descendants(Word + "t").Select(element => element.Value),
            body.Descendants(Word + "t").Select(element => element.Value));
        AssertValid(column);

        using var typed = EditText(column, 0, 1, "New heading");
        var heading = Assert.Single(Assert.Single(ReadTable(typed).Rows[0].Cells[1].Paragraphs).Runs);
        Assert.Equal("#ffffff", heading.Color);
        Assert.True(heading.Bold);
        AssertValid(typed);

        static string Row(string fill, int start, string header = "", string? textColor = null) =>
            $"<w:tr><w:trPr><w:cantSplit/>{header}</w:trPr>{Cell(fill, start, 4014, textColor)}" +
            $"{Cell(fill, start + 1, 5776, textColor)}</w:tr>";

        static string Cell(string fill, int id, int width, string? textColor)
        {
            var runProperties = textColor is null ? "" : $"<w:rPr><w:b/><w:color w:val='{textColor}'/></w:rPr>";
            return $"""
                <w:tc>
                  <w:tcPr>
                    <w:tcW w:w="{width}" w:type="dxa"/>
                    <w:tcBorders><w:left w:val="single" w:sz="4" w:color="ABC123"/></w:tcBorders>
                    <w:shd w:val="clear" w:fill="{fill}"/><w:vAlign w:val="center"/>
                  </w:tcPr>
                  <w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="{id:X8}">
                    <w:pPr><w:pStyle w:val="Cell"/><w:jc w:val="center"/></w:pPr>
                    <w:r>{runProperties}<w:t>Value {id}</w:t></w:r>
                  </w:p>
                </w:tc>
                """;
        }
    }

    [Fact]
    public void FormattingInheritanceDoesNotExtendExistingMerges()
    {
        using var original = CreatePackage("""
            <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1200"/></w:tblGrid>
              <w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>Vertical</w:t></w:r></w:p></w:tc>
                <w:tc><w:p/></w:tc></w:tr>
              <w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>
              <w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Horizontal</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
            """);
        Assert.Throws<InvalidDataException>(() => Edit(original, new("insertRow", 0, Row: 1)));
        Assert.Throws<InvalidDataException>(() => Edit(original, new("insertColumn", 0, Column: 1)));
        using var row = Edit(original, new("insertRow", 0, Row: 2));
        using var column = Edit(row, new("insertColumn", 0, Column: 2));
        var table = ReadTable(column);
        Assert.All(table.Rows[2].Cells, cell =>
        {
            Assert.Equal(1, cell.RowSpan);
            Assert.Equal(1, cell.ColSpan);
            Assert.Empty(CellText(cell));
        });
        Assert.Equal(2, table.Rows[0].Cells[0].RowSpan);
        Assert.Equal(2, table.Rows[3].Cells[0].ColSpan);
        Assert.Equal(1, table.Rows[3].Cells[1].ColSpan);
        AssertValid(column);
    }

    [Fact]
    public void EditsHeaderSplitAndAlignmentOnAStyledTable()
    {
        using var original = CreatePackage("""
            <w:tbl>
              <w:tblPr><w:tblStyle w:val="Register"/><w:tblLayout w:type="fixed"/></w:tblPr>
              <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
              <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p><w:r><w:t>Heading</w:t></w:r></w:p></w:tc></w:tr>
              <w:tr><w:tc><w:p><w:r><w:t>Details</w:t></w:r></w:p></w:tc></w:tr>
              <w:tr><w:tc><w:p><w:r><w:t>Last row</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
            """, styles: """
            <w:style w:type="table" w:styleId="Register">
              <w:tblPr>
                <w:tblBorders><w:bottom w:val="single" w:sz="5" w:color="CCDAD6"/><w:insideH w:val="single" w:sz="4" w:color="CCDAD6"/></w:tblBorders>
                <w:tblCellMar><w:top w:w="81" w:type="dxa"/><w:left w:w="132" w:type="dxa"/><w:bottom w:w="81" w:type="dxa"/><w:right w:w="132" w:type="dxa"/></w:tblCellMar>
              </w:tblPr>
              <w:trPr><w:cantSplit/></w:trPr>
            </w:style>
            """);
        Assert.All(ReadTable(original).Rows, row => Assert.True(row.CantSplit));
        Assert.Throws<InvalidDataException>(() => Edit(original, new("rowHeader", 0, Row: 2, Enabled: true)));

        using var repeated = Edit(original, new("rowHeader", 0, Row: 1, Enabled: true));
        Assert.Equal([true, true, false], ReadTable(repeated).Rows.Select(row => row.Header));
        using var cleared = Edit(repeated, new("rowHeader", 0, Enabled: false));
        Assert.All(ReadTable(cleared).Rows, row => Assert.False(row.Header));
        AssertValid(cleared);
        using var restored = Edit(cleared, new("rowHeader", 0, Enabled: true));
        Assert.Equal([true, true, false], ReadTable(restored).Rows.Select(row => row.Header));

        using var canSplit = Edit(restored, new("rowCantSplit", 0, Row: 1, Enabled: false));
        Assert.Equal([true, false, true], ReadTable(canSplit).Rows.Select(row => row.CantSplit));
        using var cantSplit = Edit(canSplit, new("rowCantSplit", 0, Row: 2, Enabled: true));
        using var centered = Edit(cantSplit, new("tableAlign", 0, Align: "center"));
        var table = ReadTable(centered);
        Assert.Equal("center", table.Align);
        Assert.Equal(["Heading", "Details", "Last row"], table.Cells().Select(CellText));
        Assert.All(table.Cells(), cell => Assert.Equal(new WordTablePadding(81, 132, 81, 132), cell.Padding));
        Assert.Equal(new WordTableBorder("solid", 0.5, "#ccdad6"), table.Rows[0].Cells[0].Borders?.Bottom);
        Assert.Equal(new WordTableBorder("solid", 0.625, "#ccdad6"), table.Rows[2].Cells[0].Borders?.Bottom);
        var saved = ReadBody(centered);
        Assert.Equal("Register", (string?)saved.Descendants(Word + "tblStyle").Single().Attribute(Word + "val"));
        Assert.Equal("off", (string?)saved.Descendants(Word + "cantSplit").First().Attribute(Word + "val"));
        Assert.Null(saved.Descendants(Word + "cantSplit").Last().Attribute(Word + "val"));
        AssertValid(centered);
    }

    [Fact]
    public void EditsSelectedMarginSidesAndAlignmentThroughAMergedCell()
    {
        using var original = CreatePackage("""
            <w:tbl>
              <w:tblPr><w:tblCellMar><w:right w:w="144" w:type="dxa"/></w:tblCellMar></w:tblPr>
              <w:tblGrid><w:gridCol w:w="1200"/><w:gridCol w:w="1800"/></w:tblGrid>
              <w:tr><w:tc>
                <w:tcPr><w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>
                  <w:tcBorders><w:top w:val="single" w:sz="8" w:color="1200AB"/></w:tcBorders>
                  <w:shd w:val="clear" w:fill="C0FFEE"/>
                  <w:tcMar><w:start w:w="111" w:type="dxa"/><w:bottom w:w="98" w:type="dxa"/></w:tcMar>
                  <w:vAlign w:val="top"/>
                </w:tcPr>
                <w:p><w:r><w:t>Before</w:t></w:r></w:p>
                <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="600"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                <w:p><w:r><w:t>After</w:t></w:r></w:p>
              </w:tc></w:tr>
              <w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr>
            </w:tbl>
            """);
        var marginEdit = JsonSerializer.Deserialize<WordTableEdit>("""
            {"kind":"cellMargins","source":0,"row":1,"column":1,"margins":{"top":0,"left":3.125}}
            """, JsonSerializerOptions.Web)!;
        using var margins = Edit(original, marginEdit);
        using var aligned = Edit(margins, new("cellVerticalAlign", 0, Row: 1, Column: 1, Align: "middle"));
        var cell = Assert.Single(ReadTable(aligned).Cells());
        Assert.Equal(2, cell.ColSpan);
        Assert.Equal(2, cell.RowSpan);
        Assert.Equal("middle", cell.VerticalAlign);
        Assert.Equal(new WordTablePadding(0, 144, 98, 63), cell.Padding);
        Assert.Equal("Before\nAfter", CellText(cell));
        Assert.Equal("Nested", CellText(Assert.Single(Assert.Single(cell.NestedTables!).Table.Cells())));
        Assert.Equal("#c0ffee", cell.Fill);
        Assert.Equal(new WordTableBorder("solid", 1, "#1200ab"), cell.Borders?.Top);
        var saved = ReadBody(aligned);
        var nativeProperties = saved.Element(Word + "tbl")!.Elements(Word + "tr").Elements(Word + "tc").Elements(Word + "tcPr");
        Assert.All(nativeProperties, properties =>
            Assert.Equal("center", (string?)properties.Element(Word + "vAlign")?.Attribute(Word + "val")));
        Assert.Equal("63", (string?)nativeProperties.First().Element(Word + "tcMar")?.Element(Word + "start")?.Attribute(Word + "w"));
        Assert.Equal("63", (string?)nativeProperties.Last().Element(Word + "tcMar")?.Element(Word + "left")?.Attribute(Word + "w"));
        Assert.True(XNode.DeepEquals(ReadBody(original).Descendants(Word + "tbl").Last(), saved.Descendants(Word + "tbl").Last()));
        AssertValid(aligned);
    }

    [Fact]
    public void DeletingTheOnlyTableLeavesAnEditableParagraph()
    {
        using var original = CreatePackage("<w:sectPr/>");
        using var table = Edit(original, new("insert", -1));
        Assert.Throws<InvalidDataException>(() => Edit(table, new("deleteRow", 0)));
        Assert.Throws<InvalidDataException>(() => Edit(table, new("deleteColumn", 0)));
        using var deleted = Edit(table, new("deleteTable", 0));
        Assert.Equal(["p", "sectPr"], ReadBody(deleted).Elements().Select(element => element.Name.LocalName));
        deleted.Position = 0;
        Assert.False(Assert.Single(WordEditingPackage.ReadView(deleted).Paragraphs).ReadOnly);
    }

    [Fact]
    public void RejectsInvalidAndUnsafeEditsWithoutChangingTheInput()
    {
        using var original = CreatePackage("");
        Assert.Throws<InvalidDataException>(() => Edit(original, new("insert", -1, Rows: int.MaxValue)));
        using var table = Edit(original, new("insert", -1, Rows: 2, Columns: 2));
        using var merged = Edit(table, new("merge", 0, Rows: 2, Columns: 2));
        var bytes = merged.ToArray();
        WordTableEdit[] invalid =
        [
            new("deleteTable", -1), new("insertRow", 0, Row: 1), new("insertColumn", 0, Column: 1),
            new("deleteRow", 0), new("deleteColumn", 0), new("fill", 0, Color: "nope"),
            new("merge", 0, Column: 1, Rows: 2), new("merge", 0, Rows: int.MaxValue),
            new("rowHeight", 0, Size: double.NaN), new("columnWidth", 0, Size: double.PositiveInfinity),
            new("rowHeader", 0), new("rowCantSplit", 0, Row: 2, Enabled: true), new("tableAlign", 0, Align: "justify"),
            new("cellVerticalAlign", 0, Align: "center"), new("cellVerticalAlign", 0, Column: -1, Align: "top"),
            new("cellMargins", 0), new("cellMargins", 0, Margins: new()), new("cellMargins", 0, Margins: new(Left: -1)),
            new("cellMargins", 0, Margins: new(Right: double.PositiveInfinity))
        ];
        foreach (var edit in invalid)
        {
            Assert.Throws<InvalidDataException>(() => Edit(merged, edit));
            Assert.Equal(bytes, merged.ToArray());
        }
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<WordTableEdit>("""{"kind":"deleteTable"}""", JsonSerializerOptions.Web));
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<WordTableEdit>("""
            {"kind":"cellMargins","source":0,"margins":{"top":1,"start":2}}
            """, JsonSerializerOptions.Web));
    }

    [Fact]
    public void RejectsInsertionThatWouldPushAnotherTablePastTheDocumentLimit()
    {
        var text = new string('x', 32_768);
        var table = $"<w:tbl><w:tr><w:tc><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        using var package = CreatePackage("<w:p/>" + string.Concat(Enumerable.Repeat(table, 8)));
        Assert.All(WordEditingPackage.ReadView(package).Layout.Blocks.Skip(1), block => Assert.NotNull(block.Table));
        Assert.Throws<InvalidDataException>(() => Edit(package, new("insert", 0, Rows: 2, Columns: 2)));
        using var appended = Edit(package, new("insert", -1));
        Assert.NotNull(ReadTable(appended, 9));
    }

    [Theory]
    [InlineData("<w:writeProtection/>")]
    [InlineData("<w:documentProtection w:enforcement='1'/>")]
    [InlineData("<w:trackRevisions/>")]
    public void RejectsEditsWhenWordRestrictsEditing(string settings)
    {
        using var package = CreatePackage("<w:p/>", settings);
        Assert.Throws<InvalidDataException>(() => Edit(package, new("insert", -1)));
    }

    [Fact]
    public void RejectsSplitMarkupAndEditsAcrossPermissionRanges()
    {
        using var package = CreatePackage("""
            <w:p><w:permStart w:id="1" w:edGrp="everyone"/></w:p>
            <w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
            <w:p><w:permEnd w:id="1"/></w:p>
            <w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:tbl/><w:p/></w:tc></w:tr></w:tbl>
            """);
        Assert.Null(WordEditingPackage.ReadView(package).Layout.Blocks[1].Table);
        Assert.Throws<InvalidDataException>(() => Edit(package, new("deleteTable", 1)));
        Assert.Throws<InvalidDataException>(() => Edit(package, new("insert", 1)));
        Assert.Throws<InvalidDataException>(() => Edit(package, new("deleteTable", 3)));
    }

    private static MemoryStream CreatePackage(string body, string? settings = null, string? styles = null)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            using var xml = new MemoryStream(Encoding.UTF8.GetBytes(
                $"<w:document xmlns:w='{Word}'><w:body>{body}</w:body></w:document>"));
            main.FeedData(xml);
            if (settings is not null)
            {
                using var settingsXml = new MemoryStream(Encoding.UTF8.GetBytes($"<w:settings xmlns:w='{Word}'>{settings}</w:settings>"));
                main.AddNewPart<DocumentSettingsPart>().FeedData(settingsXml);
            }
            if (styles is not null)
            {
                using var styleXml = new MemoryStream(Encoding.UTF8.GetBytes($"<w:styles xmlns:w='{Word}'>{styles}</w:styles>"));
                main.AddNewPart<StyleDefinitionsPart>().FeedData(styleXml);
            }
        }
        stream.Position = 0;
        return stream;
    }

    private static WordTableLayout ReadTable(MemoryStream stream, int source = 0)
    {
        stream.Position = 0;
        return Assert.IsType<WordTableLayout>(WordEditingPackage.ReadView(stream).Layout.Blocks[source].Table);
    }

    private static XElement ReadBody(MemoryStream stream)
    {
        stream.Position = 0;
        using var document = WordprocessingDocument.Open(stream, false);
        using var xml = document.MainDocumentPart!.GetStream();
        return XDocument.Load(xml).Root!.Element(Word + "body")!;
    }

    private static void AssertValid(MemoryStream stream)
    {
        stream.Position = 0;
        using var document = WordprocessingDocument.Open(stream, false);
        var errors = new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document)
            .Select(error => $"{error.Path?.XPath}: {error.Description}").ToArray();
        Assert.True(errors.Length == 0, string.Join(Environment.NewLine, errors));
    }

    private static string CellText(WordTableCell cell) =>
        string.Join('\n', cell.Paragraphs.Select(paragraph => string.Concat(paragraph.Runs.Select(run => run.Text))));

    private static MemoryStream Edit(MemoryStream stream, WordTableEdit edit)
    {
        stream.Position = 0;
        return WordEditingPackage.EditTable(stream, edit);
    }

    private static MemoryStream EditText(MemoryStream stream, int source, int paragraph, string text)
    {
        stream.Position = 0;
        return WordEditingPackage.EditObject(stream, new(source, paragraph, text));
    }
}
