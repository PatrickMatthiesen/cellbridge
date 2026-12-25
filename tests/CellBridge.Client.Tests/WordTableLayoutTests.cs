using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Tests;

public sealed class WordTableLayoutTests
{
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    [Fact]
    public void ReadsCellFormattingAndKeepsOffsetsThroughMergesAndParagraphs()
    {
        using var package = CreatePackage("""
            <w:tbl>
              <w:tblPr>
                <w:tblW w:type="pct" w:w="4000"/><w:jc w:val="center"/>
                <w:tblBorders><w:top w:val="single" w:sz="8" w:color="AB12CD"/><w:insideV w:val="dotted"/></w:tblBorders>
                <w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:type="dxa" w:w="80"/></w:tblCellMar>
              </w:tblPr>
              <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="1000"/><w:gridCol w:w="800"/></w:tblGrid>
              <w:tr>
                <w:trPr><w:tblHeader/></w:trPr>
                <w:tc><w:tcPr>
                  <w:tcW w:w="3000" w:type="dxa"/><w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>
                  <w:tcBorders><w:left w:val="nil"/></w:tcBorders><w:shd w:val="clear" w:fill="FEDCBA"/>
                  <w:tcMar><w:top w:type="dxa" w:w="60"/></w:tcMar><w:vAlign w:val="center"/>
                </w:tcPr>
                  <w:p><w:pPr><w:pStyle w:val="CellText"/><w:jc w:val="right"/></w:pPr>
                    <w:r><w:rPr><w:b/><w:color w:val="123456"/></w:rPr><w:t>A🐈</w:t></w:r>
                  </w:p>
                  <w:p><w:r><w:t>next</w:t></w:r></w:p>
                </w:tc>
                <w:tc><w:p><w:r><w:t>header</w:t></w:r></w:p></w:tc>
              </w:tr>
              <w:tr>
                <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:vMerge/>
                  <w:tcBorders><w:bottom w:val="double" w:sz="16"/></w:tcBorders>
                </w:tcPr><w:p/></w:tc>
                <w:tc><w:p><w:r><w:t>end</w:t></w:r></w:p></w:tc>
              </w:tr>
            </w:tbl>
            """, """<w:style w:type="paragraph" w:styleId="CellText"><w:rPr><w:i/></w:rPr></w:style>""");
        var original = package.ToArray();
        var view = WordEditingPackage.ReadView(package);
        var text = Assert.Single(view.Paragraphs);
        Assert.True(text.ReadOnly);
        Assert.Equal("A🐈\nnext\theader\n\tend", Assert.Single(text.Runs).Text);

        var table = Assert.IsType<WordTableLayout>(view.Layout.Blocks[0].Table);
        Assert.Equal(new WordTableWidth(80, "percent"), table.Width);
        Assert.Equal("center", table.Align);
        Assert.True(table.FixedLayout);
        Assert.Equal([2000, 1000, 800], table.Columns);
        Assert.True(table.Rows[0].Header);
        var merged = table.Rows[0].Cells[0];
        Assert.Equal(2, merged.ColSpan);
        Assert.Equal(2, merged.RowSpan);
        Assert.Equal(new WordTableWidth(3000, "twips"), merged.Width);
        Assert.Equal("#fedcba", merged.Fill);
        Assert.Equal("middle", merged.VerticalAlign);
        Assert.Equal(new WordTablePadding(60, null, null, 80), merged.Padding);
        Assert.Equal(new WordTableBorders(new("solid", 1, "#ab12cd"), new("dotted", 0.5, null),
            new("double", 2, null), new("none", 0, null)), merged.Borders);
        Assert.Equal([0, 4], merged.Paragraphs.Select(p => p.Offset));
        Assert.Equal("right", merged.Paragraphs[0].Align);
        Assert.True(merged.Paragraphs[0].Layout!.Italic);
        Assert.Equal(new WordRunProjection("A🐈", Bold: true, Color: "#123456", SourceRun: 0), Assert.Single(merged.Paragraphs[0].Runs));
        Assert.Equal(9, Assert.Single(table.Rows[0].Cells[1].Paragraphs).Offset);
        Assert.Equal(17, Assert.Single(Assert.Single(table.Rows[1].Cells).Paragraphs).Offset);

        package.Position = 0;
        using var unchanged = WordEditingPackage.Apply(package, view.Paragraphs);
        Assert.Equal(original, unchanged.ToArray());
    }

    [Fact]
    public void FillsMissingNestedMarginsWithoutWritingThemToImportedTables()
    {
        using var package = CreatePackage("""
            <w:tbl><w:tr><w:tc>
              <w:tbl>
                <w:tblPr>
                  <w:tblW w:type="dxa" w:w="4000"/>
                  <w:tblCellMar><w:left w:type="dxa" w:w="90"/><w:right w:type="dxa" w:w="0"/></w:tblCellMar>
                </w:tblPr>
                <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
                <w:tr>
                  <w:tblPrEx><w:tblCellMar><w:bottom w:type="dxa" w:w="40"/></w:tblCellMar></w:tblPrEx>
                  <w:tc>
                    <w:tcPr><w:tcMar><w:start w:type="nil"/></w:tcMar></w:tcPr>
                    <w:p><w:r><w:t xml:space="preserve">Before edit</w:t></w:r></w:p>
                  </w:tc>
                  <w:tc><w:p/></w:tc>
                </w:tr>
              </w:tbl>
              <w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
              <w:p/>
            </w:tc></w:tr></w:tbl>
            """);

        var view = WordEditingPackage.ReadView(package);
        var outer = Assert.Single(view.Layout.Blocks[0].Table!.Cells());
        Assert.Null(outer.Padding);
        var inner = outer.NestedTables![0].Table;
        Assert.Equal(new WordTablePadding(60, 0, 40, 0), inner.Rows[0].Cells[0].Padding);
        Assert.Equal(new WordTablePadding(60, 0, 40, 90), inner.Rows[0].Cells[1].Padding);
        Assert.Equal(new WordTablePadding(60, 144, 60, 144), Assert.Single(outer.NestedTables[1].Table.Cells()).Padding);
        Assert.Equal(new WordTableWidth(4000, "twips"), inner.Width);
        Assert.Equal([2000, 2000], inner.Columns);

        package.Position = 0;
        using var saved = WordEditingPackage.EditObject(package, new(0, inner.Rows[0].Cells[0].Paragraphs[0].TableParagraph, "After edit"));
        var originalXml = ReadMainXml(package);
        var savedXml = ReadMainXml(saved);
        var savedText = Assert.Single(savedXml.Descendants(XName.Get("t", WordNamespace)));
        Assert.Equal("After edit", savedText.Value);
        savedText.Value = "Before edit";
        Assert.True(XNode.DeepEquals(originalXml, savedXml));

        saved.Position = 0;
        using var padded = WordEditingPackage.EditTable(saved, new("cellPadding", 0, Size: 8.25, TableIndex: 1));
        var paddedOuter = Assert.Single(WordEditingPackage.ReadView(padded).Layout.Blocks[0].Table!.Cells());
        var paddedInner = paddedOuter.NestedTables![0].Table;
        Assert.Equal(new WordTablePadding(165, 165, 40, 0), paddedInner.Rows[0].Cells[0].Padding);
        Assert.Equal(new WordTablePadding(165, 165, 40, 165), paddedInner.Rows[0].Cells[1].Padding);
        Assert.Null(paddedOuter.Padding);
        Assert.Equal(inner.Columns, paddedInner.Columns);
        Assert.Equal(inner.Width, paddedInner.Width);

        static XDocument ReadMainXml(Stream stream)
        {
            stream.Position = 0;
            using var document = WordprocessingDocument.Open(stream, false);
            using var xml = document.MainDocumentPart!.GetStream();
            return XDocument.Load(xml);
        }
    }

    [Fact]
    public void ResolvesNestedMarginsThroughTheTableStyleChain()
    {
        using var package = CreatePackage("""
            <w:tbl><w:tr><w:tc>
              <w:tbl><w:tblPr><w:tblStyle w:val="Derived"/><w:tblCellMar><w:bottom w:type="nil"/></w:tblCellMar></w:tblPr>
                <w:tr><w:tc><w:p/></w:tc></w:tr>
              </w:tbl><w:p/>
            </w:tc></w:tr></w:tbl>
            """, """
            <w:style w:type="table" w:styleId="Base">
              <w:tblPr><w:tblCellMar><w:left w:type="dxa" w:w="180"/><w:bottom w:type="dxa" w:w="90"/></w:tblCellMar></w:tblPr>
            </w:style>
            <w:style w:type="table" w:styleId="Derived" w:default="1">
              <w:basedOn w:val="Base"/>
              <w:tblPr><w:tblCellMar><w:top w:type="dxa" w:w="0"/></w:tblCellMar></w:tblPr>
              <w:tcPr><w:tcMar><w:end w:type="dxa" w:w="40"/></w:tcMar></w:tcPr>
            </w:style>
            """);
        var outer = Assert.Single(WordEditingPackage.ReadView(package).Layout.Blocks[0].Table!.Cells());
        Assert.Equal(new WordTablePadding(0, 40, 90, 180), outer.Padding);
        var inner = Assert.Single(Assert.Single(outer.NestedTables!).Table.Cells());
        Assert.Equal(new WordTablePadding(0, 40, 0, 180), inner.Padding);
    }

    [Theory]
    [InlineData("<w:tblPr><w:tblCellMar><w:top w:type='dxa' w:w='120'/></w:tblCellMar></w:tblPr>", null, 144)]
    [InlineData("<w:tcPr><w:tcMar><w:start w:type='nil'/></w:tcMar></w:tcPr>", 60, null)]
    public void FillsNestedMarginsOnSidesWithoutConditionalDeclarations(string condition, int? top, int? left)
    {
        using var package = CreatePackage("""
            <w:tbl><w:tr><w:tc>
              <w:tbl>
                <w:tblPr><w:tblStyle w:val="Derived"/><w:tblLook w:val="0020"/></w:tblPr>
                <w:tr><w:tc><w:p/></w:tc></w:tr>
                <w:tr><w:tc><w:p/></w:tc></w:tr>
              </w:tbl><w:p/>
            </w:tc></w:tr></w:tbl>
            """, $"""
            <w:style w:type="table" w:styleId="Base">
              <w:tblStylePr w:type="firstRow">{condition}</w:tblStylePr>
            </w:style>
            <w:style w:type="table" w:styleId="Derived"><w:basedOn w:val="Base"/></w:style>
            """);

        var outer = Assert.Single(WordEditingPackage.ReadView(package).Layout.Blocks[0].Table!.Cells());
        var inner = Assert.Single(outer.NestedTables!).Table;
        Assert.Equal(2, inner.Rows.Length);
        Assert.All(inner.Rows, row => Assert.Equal(new WordTablePadding(top, 144, 60, left),
            Assert.Single(row.Cells).Padding));
    }

    [Theory]
    [InlineData("", false)]
    [InlineData("<w:cantSplit/>", true)]
    [InlineData("<w:cantSplit w:val='1'/>", true)]
    [InlineData("<w:cantSplit w:val='true'/>", true)]
    [InlineData("<w:cantSplit w:val='on'/>", true)]
    [InlineData("<w:cantSplit w:val='0'/>", false)]
    [InlineData("<w:cantSplit w:val='false'/>", false)]
    [InlineData("<w:cantSplit w:val='off'/>", false)]
    [InlineData("<w:cantSplit w:val='unknown'/>", true)]
    public void ProjectsAndSerializesDirectCantSplit(string property, bool expected)
    {
        using var package = CreatePackage($"""
            <w:tbl><w:tr><w:trPr>{property}</w:trPr><w:tc><w:p><w:r><w:t>row</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            """);

        var table = Assert.IsType<WordTableLayout>(WordEditingPackage.ReadView(package).Layout.Blocks[0].Table);
        Assert.Equal(expected, Assert.Single(table.Rows).CantSplit);
        var serialized = JsonSerializer.SerializeToElement(table, JsonSerializerOptions.Web);
        Assert.Equal(expected, serialized.GetProperty("rows")[0].GetProperty("cantSplit").GetBoolean());
    }

    [Fact]
    public void InheritsCantSplitAndPreservesRowPropertiesWhenEditingTableText()
    {
        using var package = CreatePackage("""
            <w:tbl>
              <w:tr><w:tc><w:p><w:r><w:t>original</w:t></w:r></w:p></w:tc></w:tr>
              <w:tr><w:trPr><w:cantSplit w:val="off"/></w:trPr><w:tc><w:p/></w:tc></w:tr>
            </w:tbl>
            <w:tbl>
              <w:tblPr><w:tblStyle w:val="Splittable"/></w:tblPr>
              <w:tr><w:tc><w:p/></w:tc></w:tr>
              <w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:p/></w:tc></w:tr>
            </w:tbl>
            """, """
            <w:style w:type="table" w:styleId="KeepRow"><w:trPr><w:cantSplit/></w:trPr></w:style>
            <w:style w:type="table" w:styleId="DefaultTable" w:default="1"><w:basedOn w:val="KeepRow"/></w:style>
            <w:style w:type="table" w:styleId="Splittable">
              <w:basedOn w:val="KeepRow"/><w:trPr><w:cantSplit w:val="0"/></w:trPr>
            </w:style>
            """);

        var before = WordEditingPackage.ReadView(package);
        Assert.Equal([true, false], before.Layout.Blocks[0].Table!.Rows.Select(row => row.CantSplit));
        Assert.Equal([false, true], before.Layout.Blocks[1].Table!.Rows.Select(row => row.CantSplit));
        package.Position = 0;
        using var saved = WordEditingPackage.EditObject(package, new(0, 0, "edited"));
        var after = WordEditingPackage.ReadView(saved);
        var editedTable = Assert.IsType<WordTableLayout>(after.Layout.Blocks[0].Table);
        Assert.Equal([true, false], editedTable.Rows.Select(row => row.CantSplit));
        Assert.Equal([false, true], after.Layout.Blocks[1].Table!.Rows.Select(row => row.CantSplit));
        Assert.Equal("edited", Assert.Single(editedTable.Rows[0].Cells[0].Paragraphs[0].Runs).Text);

        saved.Position = 0;
        using var reopened = WordprocessingDocument.Open(saved, false);
        using var documentXml = reopened.MainDocumentPart!.GetStream();
        XNamespace word = WordNamespace;
        var properties = XDocument.Load(documentXml).Descendants(word + "tr")
            .Select(row => row.Element(word + "trPr")?.Element(word + "cantSplit")).ToArray();
        Assert.Null(properties[0]);
        Assert.Equal("off", (string?)properties[1]?.Attribute(word + "val"));
        Assert.Null(properties[2]);
        Assert.NotNull(properties[3]);
        Assert.Null(properties[3]!.Attribute(word + "val"));
    }

    [Fact]
    public void PreservesLayoutAndEditingWhenCantSplitDependsOnConditionalFormatting()
    {
        const string styles = """
            <w:style w:type="table" w:styleId="BaseTable">
              <w:tblStylePr w:type="firstRow"><w:trPr><w:cantSplit/></w:trPr></w:tblStylePr>
            </w:style>
            <w:style w:type="table" w:styleId="DerivedTable"><w:basedOn w:val="BaseTable"/></w:style>
            """;
        const string tableProperties = """
            <w:tblPr><w:tblStyle w:val="DerivedTable"/><w:tblW w:type="dxa" w:w="2000"/><w:tblLook w:firstRow="1"/></w:tblPr>
            <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
            """;
        const string cell = "<w:tc><w:p><w:r><w:t>row</w:t></w:r></w:p></w:tc>";
        using var package = CreatePackage($"""
            <w:tbl>{tableProperties}
              <w:tr>{cell}</w:tr>
              <w:tr>{cell}</w:tr>
              <w:tr><w:trPr><w:cantSplit w:val="on"/></w:trPr>{cell}</w:tr>
            </w:tbl>
            <w:tbl>{tableProperties}<w:tr><w:trPr><w:cantSplit w:val="off"/></w:trPr>{cell}</w:tr></w:tbl>
            """, styles);
        var view = WordEditingPackage.ReadView(package);

        Assert.Equal("row\nrow\nrow", Assert.Single(view.Paragraphs[0].Runs).Text);
        var table = Assert.IsType<WordTableLayout>(view.Layout.Blocks[0].Table);
        Assert.Equal(new WordTableWidth(2000, "twips"), table.Width);
        Assert.Equal([2000], table.Columns);
        Assert.Equal([true, false, true], table.Rows.Select(row => row.CantSplit));
        var paragraph = Assert.Single(Assert.Single(table.Rows[0].Cells).Paragraphs);
        Assert.True(paragraph.CanEditText);
        Assert.Equal(0, paragraph.TableParagraph);
        var directTable = Assert.IsType<WordTableLayout>(view.Layout.Blocks[1].Table);
        Assert.False(Assert.Single(directTable.Rows).CantSplit);

        package.Position = 0;
        using var saved = WordEditingPackage.EditObject(package, new(0, 0, "edited"));
        var editedTable = Assert.IsType<WordTableLayout>(WordEditingPackage.ReadView(saved).Layout.Blocks[0].Table);
        Assert.Equal([true, false, true], editedTable.Rows.Select(row => row.CantSplit));
        Assert.Equal("edited", Assert.Single(editedTable.Rows[0].Cells[0].Paragraphs[0].Runs).Text);
    }

    [Theory]
    [InlineData("", true, false)]
    [InlineData("<w:tblLook w:val='0020'/>", true, false)]
    [InlineData("<w:tblLook w:val='0040'/>", false, true)]
    [InlineData("<w:tblLook w:val='0000'/>", false, false)]
    [InlineData("<w:tblLook w:val='0060' w:firstRow='off' w:lastRow='false'/>", false, false)]
    [InlineData("<w:tblLook w:val='0000' w:firstRow='false'/>", false, true)]
    public void ResolvesFirstAndLastRowCantSplitFromTableLook(string look, bool first, bool last)
    {
        using var package = CreatePackage($"""
            <w:tbl>
              <w:tblPr><w:tblStyle w:val="EndRows"/>{look}</w:tblPr>
              <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p/></w:tc></w:tr>
              <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p/></w:tc></w:tr>
              <w:tr><w:tc><w:p/></w:tc></w:tr>
              <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p/></w:tc></w:tr>
            </w:tbl>
            """, """
            <w:style w:type="table" w:styleId="EndRows">
              <w:tblStylePr w:type="firstRow"><w:trPr><w:cantSplit/></w:trPr></w:tblStylePr>
              <w:tblStylePr w:type="lastRow"><w:trPr><w:cantSplit/></w:trPr></w:tblStylePr>
            </w:style>
            """);

        var table = Assert.IsType<WordTableLayout>(WordEditingPackage.ReadView(package).Layout.Blocks[0].Table);
        Assert.Equal([first, first, false, last], table.Rows.Select(row => row.CantSplit));
    }

    [Fact]
    public void AppliesInheritedLookAndLetsLastRowOverrideFirstRow()
    {
        const string cell = "<w:tc><w:p/></w:tc>";
        using var package = CreatePackage($"""
            <w:tbl>
              <w:tr>{cell}</w:tr>
              <w:tr>{cell}</w:tr>
            </w:tbl>
            <w:tbl><w:tr>{cell}</w:tr></w:tbl>
            <w:tbl><w:tblPr><w:tblLook w:val="0020"/></w:tblPr><w:tr>{cell}</w:tr></w:tbl>
            <w:tbl><w:tr><w:tblPrEx><w:tblLook w:val="0000"/></w:tblPrEx>{cell}</w:tr></w:tbl>
            """, """
            <w:style w:type="table" w:styleId="Base">
              <w:tblPr><w:tblLook w:val="0060"/></w:tblPr>
              <w:trPr><w:cantSplit/></w:trPr>
              <w:tblStylePr w:type="firstRow"><w:trPr><w:cantSplit/></w:trPr></w:tblStylePr>
              <w:tblStylePr w:type="lastRow"><w:trPr><w:cantSplit/></w:trPr></w:tblStylePr>
            </w:style>
            <w:style w:type="table" w:styleId="Derived" w:default="1">
              <w:basedOn w:val="Base"/>
              <w:tblStylePr w:type="lastRow"><w:trPr><w:cantSplit w:val="0"/></w:trPr></w:tblStylePr>
            </w:style>
            """);

        var tables = WordEditingPackage.ReadView(package).Layout.Blocks.Select(block =>
            Assert.IsType<WordTableLayout>(block.Table)).ToArray();
        Assert.Equal([true, false], tables[0].Rows.Select(row => row.CantSplit));
        Assert.False(Assert.Single(tables[1].Rows).CantSplit);
        Assert.True(Assert.Single(tables[2].Rows).CantSplit);
        Assert.True(Assert.Single(tables[3].Rows).CantSplit);
    }

    [Theory]
    [InlineData("band1Horz", "<w:tblLook w:noHBand='0'/>", true)]
    [InlineData("band1Horz", "<w:tblLook w:noHBand='1'/>", false)]
    [InlineData("futureCondition", "<w:tblLook w:val='0000'/>", true)]
    [InlineData("wholeTable", "", false)]
    public void KeepsLayoutForOtherSplitConditions(string condition, string look, bool expected)
    {
        const string cell = "<w:tc><w:p><w:r><w:t>row</w:t></w:r></w:p></w:tc>";
        using var package = CreatePackage($"""
            <w:tbl>
              <w:tblPr><w:tblStyle w:val="Conditional"/>{look}</w:tblPr>
              <w:tr>{cell}</w:tr>
              <w:tr><w:trPr><w:cantSplit w:val="off"/></w:trPr>{cell}</w:tr>
            </w:tbl>
            """, $"""
            <w:style w:type="table" w:styleId="Conditional">
              <w:tblStylePr w:type="{condition}"><w:trPr><w:cantSplit/></w:trPr></w:tblStylePr>
            </w:style>
            """);

        var table = Assert.IsType<WordTableLayout>(WordEditingPackage.ReadView(package).Layout.Blocks[0].Table);
        Assert.Equal([expected, false], table.Rows.Select(row => row.CantSplit));
        Assert.All(table.Rows, row => Assert.True(row.Cells[0].Paragraphs[0].CanEditText));
    }

    [Fact]
    public void ConditionalCantSplitDoesNotExposeContentWithHiddenStyleFormatting()
    {
        using var package = CreatePackage("""
            <w:tbl>
              <w:tblPr><w:tblStyle w:val="HiddenHeader"/><w:tblLook w:firstRow="1"/></w:tblPr>
              <w:tr><w:tc><w:p><w:r><w:t>protected</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
            """, """
            <w:style w:type="table" w:styleId="HiddenHeader">
              <w:tblStylePr w:type="firstRow"><w:rPr><w:vanish/></w:rPr><w:trPr><w:cantSplit/></w:trPr></w:tblStylePr>
            </w:style>
            """);

        var view = WordEditingPackage.ReadView(package);
        Assert.Equal("Table", Assert.Single(view.Paragraphs[0].Runs).Text);
        Assert.Null(view.Layout.Blocks[0].Table);
    }

    [Theory]
    [InlineData("<w:r><w:rPr><w:vanish/></w:rPr><w:t>protected</w:t></w:r>", "visible")]
    [InlineData("<w:del w:id='2'><w:r><w:delText>protected</w:delText></w:r></w:del>", "visible")]
    [InlineData("<w:fldSimple w:instr='TEST'><w:r><w:t>result</w:t></w:r></w:fldSimple>", "visibleresult")]
    [InlineData("<w:bookmarkStart w:id='1' w:name='anchor'/><w:bookmarkEnd w:id='1'/>", "visible")]
    [InlineData("<w:r><w:ptab w:alignment='left' w:relativeTo='margin' w:leader='none'/></w:r>", "visible\t")]
    public void RetainsOriginalTextWhenAParagraphCannotBeProjected(string extra, string visible)
    {
        using var package = CreatePackage($"""
            <w:tbl><w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:p><w:r><w:t>visible</w:t></w:r>{extra}</w:p></w:tc></w:tr></w:tbl>
            """);
        var view = WordEditingPackage.ReadView(package);

        Assert.Equal(visible, Assert.Single(view.Paragraphs[0].Runs).Text);
        Assert.Null(view.Layout.Blocks[0].Table);
    }

    [Fact]
    public void DoesNotProjectWithinAnExternalAnnotationRange()
    {
        using var package = CreatePackage("""
            <w:p><w:bookmarkStart w:id="1" w:name="anchor"/></w:p>
            <w:tbl><w:tr><w:tc><w:p><w:r><w:t>visible</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            <w:p><w:bookmarkEnd w:id="1"/></w:p>
            """);
        var view = WordEditingPackage.ReadView(package);
        Assert.Equal("visible", Assert.Single(view.Paragraphs[1].Runs).Text);
        Assert.Null(view.Layout.Blocks[1].Table);
    }

    [Fact]
    public void LimitsProjectedTableTextAcrossTheDocument()
    {
        var tableText = new string('x', 32_768);
        var table = $"<w:tbl><w:tr><w:tc><w:p><w:r><w:t>{tableText}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        using var package = CreatePackage(string.Concat(Enumerable.Repeat(table, 9)));
        var view = WordEditingPackage.ReadView(package);

        Assert.NotNull(view.Layout.Blocks[0].Table);
        Assert.Equal(tableText, Assert.Single(view.Paragraphs[8].Runs).Text);
        Assert.Null(view.Layout.Blocks[8].Table);
    }

    private static MemoryStream CreatePackage(string body, string? styles = null)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            using var documentXml = new MemoryStream(Encoding.UTF8.GetBytes(
                $"<w:document xmlns:w=\"{WordNamespace}\"><w:body>{body}</w:body></w:document>"));
            main.FeedData(documentXml);
            if (styles is not null)
            {
                using var styleXml = new MemoryStream(Encoding.UTF8.GetBytes(
                    $"<w:styles xmlns:w=\"{WordNamespace}\">{styles}</w:styles>"));
                main.AddNewPart<StyleDefinitionsPart>().FeedData(styleXml);
            }
        }
        stream.Position = 0;
        return stream;
    }
}
