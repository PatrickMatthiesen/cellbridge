using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserTableInputTests
{
    private const string TablePath = "xl/tables/table1.xml";
    private const string SheetPath = "xl/worksheets/sheet1.xml";
    private const string RelationshipsPath = "xl/worksheets/_rels/sheet1.xml.rels";
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Revision = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";

    [Fact]
    public void SavesPlainTableAndWorksheetInputsAndRecalculates()
    {
        using var workbook = CreateWorkbook();
        var sheet = BrowserWorkbook.Read(workbook)[0];
        Assert.False(sheet.ReadOnly);
        Assert.False(Cell(sheet, "A2").ReadOnly);
        Assert.True(Cell(sheet, "C2").ReadOnly);
        Assert.Contains(new BrowserReadOnlyRange(1, 1, 1, 4), sheet.ReadOnlyRanges);
        Assert.Contains(new BrowserReadOnlyRange(5, 1, 5, 4), sheet.ReadOnlyRanges);
        Assert.Contains(new BrowserReadOnlyRange(2, 2, 4, 2), sheet.ReadOnlyRanges);
        Assert.Contains(new BrowserReadOnlyRange(3, 4, 4, 4), sheet.ReadOnlyRanges);
        Assert.Contains(new BrowserReadOnlyRange(3, 6, 3, 6), sheet.ReadOnlyRanges);
        Assert.DoesNotContain(sheet.Cells, cell => cell.Address is "A3" or "B3" or "D3" or "F3");
        BrowserChange[] changes = [new("Inputs", "A2", "7"), new("Inputs", "A3", "8"), new("Inputs", "F1", "3")];

        workbook.Position = 0;
        var preview = BrowserWorkbook.Preview(workbook, changes)[0];
        Assert.Equal("14", Cell(preview, "B2").Value);
        Assert.Equal("18", Cell(preview, "F2").Value);

        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        var reopened = BrowserWorkbook.Read(saved)[0];
        Assert.Equal("7", Cell(reopened, "A2").Value);
        Assert.Equal("8", Cell(reopened, "A3").Value);
        Assert.Equal("3", Cell(reopened, "F1").Value);
        Assert.Equal("14", Cell(reopened, "B2").Value);
        Assert.Equal("18", Cell(reopened, "F2").Value);
        Assert.Equal("99", Cell(reopened, "B4").Value);
        Assert.Equal("A2+1", Cell(reopened, "C2").Formula?.TrimStart('='));
        Assert.Equal(Part(workbook, TablePath), Part(saved, TablePath));
        Assert.Equal(Part(workbook, RelationshipsPath), Part(saved, RelationshipsPath));
        Assert.True(XNode.DeepEquals(ConditionalFormat(workbook), ConditionalFormat(saved)));
        var calculation = XDocument.Parse(Part(saved, "xl/workbook.xml")).Root!.Element(Main + "calcPr")!;
        Assert.Equal("true", (string?)calculation.Attribute("fullCalcOnLoad"));
        Assert.Equal("false", (string?)calculation.Attribute("calcCompleted"));
    }

    [Fact]
    public void SavesPlainCellBesideDesktopTableWithoutLosingFormulasOrDesktopData()
    {
        const string stringsPath = "xl/sharedStrings.xml";
        const string uid = "{00000000-0009-0000-0100-000001000000}";
        using var workbook = CreateWorkbook();
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            var book = document.WorkbookPart!;
            book.AddNewPart<SharedStringTablePart>().SharedStringTable =
                new SharedStringTable(new SharedStringItem(new Text("Desktop edit"))) { Count = 1U, UniqueCount = 1U };
            book.WorksheetParts.Single().Worksheet!.GetFirstChild<SheetData>()!.Append(
                new Row(new Cell(new CellValue("0")) { CellReference = "J6", DataType = CellValues.SharedString })
                { RowIndex = 6U });
        }
        RewritePart(workbook, TablePath, table =>
        {
            XNamespace compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            XNamespace columnRevision = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3";
            table.SetAttributeValue(XNamespace.Xmlns + "mc", compatibility.NamespaceName);
            table.SetAttributeValue(XNamespace.Xmlns + "xr", Revision.NamespaceName);
            table.SetAttributeValue(XNamespace.Xmlns + "xr3", columnRevision.NamespaceName);
            table.SetAttributeValue(compatibility + "Ignorable", "xr xr3");
            table.SetAttributeValue(Revision + "uid", "{00000000-000C-0000-FFFF-FFFF00000000}");
            table.Element(Main + "autoFilter")!.SetAttributeValue(Revision + "uid", uid);
            table.Descendants(Main + "tableColumn").First().SetAttributeValue(columnRevision + "uid",
                "{00000000-0010-0000-0000-000001000000}");
        });
        RewritePart(workbook, SheetPath, sheet => sheet.SetAttributeValue(Revision + "uid", uid));

        var sheet = BrowserWorkbook.Read(workbook)[0];
        Assert.False(sheet.ReadOnly);
        Assert.False(Cell(sheet, "A2").ReadOnly);
        AssertRejected(workbook, new("Inputs", "B2", "8"));

        using var saved = BrowserWorkbook.Apply(workbook, [new("Inputs", "J7", "Browser edit")]);
        var reopened = BrowserWorkbook.Read(saved)[0];
        Assert.Equal("Browser edit", Cell(reopened, "J7").Value);
        Assert.Equal("Desktop edit", Cell(reopened, "J6").Value);
        Assert.Equal(Part(workbook, TablePath), Part(saved, TablePath));
        var expectedStrings = XDocument.Parse(Part(workbook, stringsPath)).Root!;
        expectedStrings.SetAttributeValue("count", 2);
        Assert.True(XNode.DeepEquals(expectedStrings, XDocument.Parse(Part(saved, stringsPath)).Root));
        var originalSheet = XDocument.Parse(Part(workbook, SheetPath)).Root!;
        var savedSheet = XDocument.Parse(Part(saved, SheetPath)).Root!;
        Assert.Equal(uid, (string?)savedSheet.Attribute(Revision + "uid"));
        Assert.Equal(originalSheet.Descendants(Main + "f").Select(formula => formula.Value),
            savedSheet.Descendants(Main + "f").Select(formula => formula.Value));
    }

    [Theory]
    [InlineData("D1", "8", false)]
    [InlineData("D5", "8", false)]
    [InlineData("B3", "8", false)]
    [InlineData("B4", "8", false)]
    [InlineData("C2", "8", false)]
    [InlineData("D3", "8", false)]
    [InlineData("F3", "8", false)]
    [InlineData("A3", "=1+2", true)]
    public void SaveAndPreviewRejectEditsToProtectedAndCalculatedCells(string address, string value, bool formula)
    {
        using var workbook = CreateWorkbook();
        AssertRejected(workbook, new("Inputs", address, value, formula));
    }

    [Theory]
    [InlineData("A3", false, "Enter a value in the table cell. Use Excel to add a table formula.")]
    [InlineData("C2", false, "Cell C2 requires Excel. Choose an editable cell.")]
    [InlineData("A3", true, "Cell A3: Enter a value that satisfies the cell's validation.")]
    public void IsolatedPreviewStillRejectsFormulasInRestrictedCells(string address, bool validate, string message)
    {
        using var workbook = CreateWorkbook(validate);
        var error = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(workbook,
            [new("Inputs", address, "=SUM(A2", Formula: true)], isolateInvalidFormulas: true));
        Assert.Equal(message, error.Message);
    }

    [Fact]
    public void ValidationLimitsItsInputsAndKeepsCalculatedTableCellsReadOnly()
    {
        using var workbook = CreateWorkbook(validate: true);
        var sheet = BrowserWorkbook.Read(workbook)[0];
        Assert.NotEmpty(sheet.Layout.Validations!);
        Assert.False(Cell(sheet, "A2").ReadOnly);
        Assert.False(Cell(sheet, "F1").ReadOnly);
        AssertRejected(workbook, new("Inputs", "A3", "11"));
        AssertRejected(workbook, new("Inputs", "B2", "8"));
        AssertRejected(workbook, new("Inputs", "B3", "8", Format: new(Bold: true), FormatOnly: true));

        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook,
            [new("Inputs", "A3", "8"), new("Inputs", "F1", "3"), new("Inputs", "D2", "8")]);
        var reopened = BrowserWorkbook.Read(saved)[0];
        Assert.Equal("8", Cell(reopened, "D2").Value);
        Assert.Equal("8", Cell(reopened, "A3").Value);
        Assert.Equal("3", Cell(reopened, "F1").Value);
    }

    [Theory]
    [InlineData("""type="cellIs" dxfId="0" operator="between"><formula>1</formula><formula>9</formula>""")]
    [InlineData("""type="cellIs" dxfId="0" operator="equal"><formula>"A ""quoted"" value"</formula>""")]
    [InlineData("""type="dataBar"><dataBar><cfvo type="min" val="0"/><cfvo type="max" val="0"/><color rgb="FF9BD2C1"/></dataBar>""")]
    [InlineData("""type="colorScale"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FFFFFF00"/><color rgb="FF00FF00"/></colorScale>""")]
    public void ValueBasedFormattingAllowsPlainInputsAndPreservesOtherRestrictions(string rule)
    {
        const string stylesPath = "xl/styles.xml";
        using var workbook = CreateWorkbook(validate: true);
        using (var document = SpreadsheetDocument.Open(workbook, true))
        {
            document.WorkbookPart!.AddNewPart<WorkbookStylesPart>().Stylesheet = new Stylesheet
            {
                InnerXml = $"""<dxfs xmlns="{Main}" count="1"><dxf><font><b/></font></dxf></dxfs>"""
            };
        }
        RewritePart(workbook, SheetPath, root => AddConditionalRule(root, "A2:D3", rule));

        var sheet = BrowserWorkbook.Read(workbook)[0];
        Assert.False(sheet.ReadOnly);
        Assert.False(Cell(sheet, "A2").ReadOnly);
        Assert.DoesNotContain(sheet.Cells, cell => cell.Address == "A3");
        Assert.DoesNotContain(sheet.ReadOnlyRanges, range => range.StartRow <= 3 && range.EndRow >= 3 && range.StartColumn == 1);
        Assert.True(Cell(sheet, "B2").ReadOnly);
        Assert.True(Cell(sheet, "C2").ReadOnly);
        Assert.Contains(new BrowserReadOnlyRange(3, 4, 4, 4), sheet.ReadOnlyRanges);
        AssertRejected(workbook, new("Inputs", "B3", "7"));
        AssertRejected(workbook, new("Inputs", "D3", "7"));
        AssertRejected(workbook, new("Inputs", "A3", "11"));

        BrowserChange[] changes = [new("Inputs", "A2", "7"), new("Inputs", "A3", "8")];
        var preview = BrowserWorkbook.Preview(workbook, changes)[0];
        Assert.Equal("7", Cell(preview, "A2").Value);
        Assert.Equal("8", Cell(preview, "A3").Value);

        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changes);
        var reopened = BrowserWorkbook.Read(saved)[0];
        Assert.Equal("7", Cell(reopened, "A2").Value);
        Assert.Equal("8", Cell(reopened, "A3").Value);
        Assert.False(Cell(reopened, "A3").ReadOnly);
        Assert.Equal(Part(workbook, stylesPath), Part(saved, stylesPath));
        Assert.Equal(ConditionalXml(workbook), ConditionalXml(saved));
    }

    [Theory]
    [InlineData("A2:A3 A4", """type="cellIs" operator="greaterThan"><formula>1</formula>""")]
    [InlineData("A2:A3", """type="expression"><formula>A2=1</formula>""")]
    [InlineData("A2:A3", """type="cellIs" operator="greaterThan"><formula>B2</formula>""")]
    [InlineData("A2:A3", """type="cellIs" operator="between"><formula>1</formula>""")]
    [InlineData("A2:A3", """type="cellIs" operator="equal" xmlns:x="urn:extra" x:flag="1"><formula>1</formula>""")]
    [InlineData("A2:A3", """type="dataBar"><dataBar><cfvo type="formula" val="B2"/><cfvo type="max"/><color rgb="FF9BD2C1"/></dataBar>""")]
    [InlineData("A2:A3", """type="colorScale"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="invalid"/><color rgb="FF00FF00"/></colorScale>""")]
    public void OtherConditionalRulesKeepTheirRangesReadOnly(string range, string rule)
    {
        using var workbook = CreateWorkbook();
        RewritePart(workbook, SheetPath, root => AddConditionalRule(root, range, rule));

        var sheet = BrowserWorkbook.Read(workbook)[0];
        Assert.False(sheet.ReadOnly);
        Assert.True(Cell(sheet, "A2").ReadOnly);
        Assert.False(Cell(sheet, "F1").ReadOnly);
        Assert.Contains(new BrowserReadOnlyRange(2, 1, 3, 1), sheet.ReadOnlyRanges);
        AssertRejected(workbook, new("Inputs", "A3", "8"));
    }

    [Theory]
    [InlineData(507, false)]
    [InlineData(508, true)]
    public void UnlockedConditionalAreasStillCountTowardTheTableAndWorksheetRangeBudget(int areas, bool readOnly)
    {
        using var workbook = CreateWorkbook();
        RewritePart(workbook, SheetPath, root =>
        {
            for (var index = 0; index < areas; index++)
                AddConditionalRule(root, "A2:A3", """type="cellIs" operator="greaterThan"><formula>1</formula>""", index + 2);
        });

        Assert.Equal(readOnly, BrowserWorkbook.Read(workbook)[0].ReadOnly);
        if (readOnly)
            AssertRejected(workbook, new("Inputs", "A3", "8"));
    }

    [Theory]
    [InlineData("column count")]
    [InlineData("table extension")]
    [InlineData("table filter")]
    [InlineData("query table")]
    [InlineData("worksheet filter")]
    [InlineData("conditional ref")]
    [InlineData("protected range")]
    [InlineData("pivot relationship")]
    [InlineData("query relationship")]
    [InlineData("wrong relationship type")]
    [InlineData("external relationship")]
    [InlineData("duplicate relationship")]
    [InlineData("missing target")]
    [InlineData("orphan table")]
    [InlineData("wrong content type")]
    public void UnsupportedOrMalformedMetadataLeavesWorksheetReadOnly(string metadata)
    {
        using var workbook = CreateWorkbook();
        var path = metadata switch
        {
            "column count" or "table extension" or "table filter" or "query table" => TablePath,
            "worksheet filter" or "conditional ref" or "protected range" or "orphan table" => SheetPath,
            "wrong content type" => "[Content_Types].xml",
            _ => RelationshipsPath
        };
        RewritePart(workbook, path, root =>
        {
            switch (metadata)
            {
                case "column count":
                    root.Element(Main + "tableColumns")!.SetAttributeValue("count", 3);
                    break;
                case "table extension":
                    root.Add(new XElement(Main + "extLst"));
                    break;
                case "table filter":
                    var filter = root.Element(Main + "autoFilter")!;
                    filter.SetAttributeValue(Revision + "uid", "{00000000-0009-0000-0100-000001000000}");
                    filter.Add(new XElement(Main + "filterColumn", new XAttribute("colId", 0)));
                    break;
                case "query table":
                    root.SetAttributeValue("tableType", "queryTable");
                    break;
                case "worksheet filter":
                    root.Element(Main + "sheetData")!.AddAfterSelf(new XElement(Main + "autoFilter", new XAttribute("ref", "A1:D4"),
                        new XElement(Main + "filterColumn", new XAttribute("colId", 0))));
                    break;
                case "conditional ref":
                    root.Element(Main + "conditionalFormatting")!.SetAttributeValue("sqref", "D3:D4 broken");
                    break;
                case "protected range":
                    root.Element(Main + "sheetData")!.AddAfterSelf(new XElement(Main + "protectedRanges",
                        new XElement(Main + "protectedRange", new XAttribute("sqref", "A2"), new XAttribute("name", "Inputs"))));
                    break;
                case "pivot relationship":
                case "query relationship":
                    var type = metadata == "pivot relationship" ? "pivotTable" : "queryTable";
                    root.Add(new XElement(root.Name.Namespace + "Relationship", new XAttribute("Id", "customData"),
                        new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + type),
                        new XAttribute("Target", "../" + type + "s/" + type + "1.xml")));
                    break;
                case "wrong relationship type":
                    root.Elements().Single().SetAttributeValue("Type",
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing");
                    break;
                case "external relationship":
                    root.Elements().Single().SetAttributeValue("TargetMode", "External");
                    break;
                case "duplicate relationship":
                    root.Add(new XElement(root.Elements().Single()));
                    break;
                case "missing target":
                    root.Elements().Single().SetAttributeValue("Target", "../tables/missing.xml");
                    break;
                case "orphan table":
                    root.Element(Main + "tableParts")!.Remove();
                    break;
                case "wrong content type":
                    root.Elements().Single(entry => (string?)entry.Attribute("PartName") == "/" + TablePath)
                        .SetAttributeValue("ContentType", "application/xml");
                    break;
            }
        });
        Assert.True(BrowserWorkbook.Read(workbook)[0].ReadOnly);
        AssertRejected(workbook, new("Inputs", "A3", "8"));
    }

    private static MemoryStream CreateWorkbook(bool validate = false)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            var worksheet = book.AddNewPart<WorksheetPart>();
            var table = worksheet.AddNewPart<TableDefinitionPart>();
            book.Workbook = new Workbook(new Sheets(new Sheet { Id = book.GetIdOfPart(worksheet), SheetId = 1U, Name = "Inputs" }));
            worksheet.Worksheet = new Worksheet(new SheetData(
                new Row(TextCell("A1", "Input"), TextCell("B1", "Computed"), TextCell("C1", "Another"),
                    TextCell("D1", "Flag"), new Cell(new CellValue("2")) { CellReference = "F1" }) { RowIndex = 1U },
                new Row(new Cell(new CellValue("2")) { CellReference = "A2" }, FormulaCell("B2", "A2*2", "4"),
                    FormulaCell("C2", "A2+1", "3"), FormulaCell("F2", "SUM(A2:A3)+F1", "4")) { RowIndex = 2U },
                new Row(new Cell(new CellValue("99")) { CellReference = "B4" }) { RowIndex = 4U }),
                new ConditionalFormatting(new ConditionalFormattingRule(new Formula("D3>1"))
                {
                    Type = ConditionalFormatValues.Expression, Priority = 1
                })
                {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "D3:D4 F3" }
                });
            if (validate)
                worksheet.Worksheet.Append(new DataValidations(new DataValidation(new Formula1("0"), new Formula2("10"))
                {
                    Type = DataValidationValues.Whole,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2:A4" }
                }) { Count = 1 });
            worksheet.Worksheet.Append(new TableParts(new TablePart { Id = worksheet.GetIdOfPart(table) }) { Count = 1 });
            table.Table = new Table(new AutoFilter { Reference = "A1:D4" }, new TableColumns(
                new TableColumn { Id = 1U, Name = "Input" },
                new TableColumn(new CalculatedColumnFormula("A2*2")) { Id = 2U, Name = "Computed" },
                new TableColumn { Id = 3U, Name = "Another" },
                new TableColumn { Id = 4U, Name = "Flag" }) { Count = 4 })
            {
                Id = 1U, Name = "Observations", DisplayName = "Observations", Reference = "A1:D5", TotalsRowCount = 1U
            };
        }
        stream.Position = 0;
        return stream;
    }

    private static void AssertRejected(Stream source, BrowserChange change)
    {
        source.Position = 0;
        var save = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(source, [change]));
        source.Position = 0;
        var preview = Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Preview(source, [change]));
        Assert.Equal(save.Message, preview.Message);
        source.Position = 0;
    }

    private static BrowserCell Cell(BrowserSheet sheet, string address) => Assert.Single(sheet.Cells, cell => cell.Address == address);

    private static Cell TextCell(string address, string text) =>
        new(new InlineString(new Text(text))) { CellReference = address, DataType = CellValues.InlineString };

    private static Cell FormulaCell(string address, string formula, string cache) =>
        new(new CellFormula(formula), new CellValue(cache)) { CellReference = address };

    private static XElement ConditionalFormat(Stream workbook) =>
        XDocument.Parse(Part(workbook, SheetPath)).Root!.Element(Main + "conditionalFormatting")!;

    private static string[] ConditionalXml(Stream workbook) =>
        XDocument.Parse(Part(workbook, SheetPath)).Root!.Elements(Main + "conditionalFormatting")
            .Select(format => format.ToString()).ToArray();

    private static void AddConditionalRule(XElement sheet, string range, string rule, int priority = 2) =>
        sheet.Element(Main + "conditionalFormatting")!.AddAfterSelf(new XElement(Main + "conditionalFormatting",
            new XAttribute("sqref", range), XElement.Parse($"""<cfRule xmlns="{Main}" priority="{priority}" {rule}</cfRule>""")));

    private static string Part(Stream workbook, string path)
    {
        workbook.Position = 0;
        using var zip = new ZipArchive(workbook, ZipArchiveMode.Read, leaveOpen: true);
        using var reader = new StreamReader(zip.GetEntry(path)!.Open());
        return reader.ReadToEnd();
    }

    private static void RewritePart(Stream workbook, string path, Action<XElement> rewrite)
    {
        workbook.Position = 0;
        using (var zip = new ZipArchive(workbook, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = zip.GetEntry(path)!;
            XDocument document;
            using (var input = entry.Open())
                document = XDocument.Load(input);
            rewrite(document.Root!);
            entry.Delete();
            using var output = zip.CreateEntry(path).Open();
            document.Save(output);
        }
        workbook.Position = 0;
    }
}
